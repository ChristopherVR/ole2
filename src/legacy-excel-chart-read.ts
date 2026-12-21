/**
 * Decodes the charts of a workbook, embedded ones and chart sheets, into a
 * model. What a chart holds beyond the model is named in its `unsupported`.
 *
 * @module legacy-excel-chart-read
 */
import type { XlsAnchor } from './legacy-excel-anchor.js';
import {
	CH,
	chartBody,
	field,
	find,
	findAll,
	nodeData,
	parseChart,
	readSeriesText,
	textTarget,
	type ChartNode,
} from './legacy-excel-chart-records.js';
import { readLineXml } from './legacy-excel-chart-line-xml.js';
import { viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { decodeFormulaBounded, type PtgContext } from './legacy-excel-workbook-ptg.js';
import { XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';

export type XlsChartType =
	| 'column'
	| 'bar'
	| 'line'
	| 'area'
	| 'pie'
	| 'doughnut'
	| 'scatter'
	| 'bubble'
	| 'radar'
	| 'filledRadar'
	| 'surface'
	| 'pieOfPie'
	| 'barOfPie';
/** `stacked` adds the series up; `percent` also scales every category to 100%. */
export type XlsChartGrouping = 'standard' | 'stacked' | 'percent';

/** Text of a title or series name. `formula` is the cell it comes from. */
export interface XlsChartText {
	text: string;
	formula?: string;
}

/** Data of a series: a reference such as `Data!$B$2:$B$9`, and the values stored with the chart. */
export interface XlsChartData {
	/** Missing for values typed into the chart. */
	formula?: string;
	/** Values Excel last plotted. They change when Excel opens the file, not when a cell is edited here. */
	cache: XlsCellValue[];
}

export interface XlsChartFill {
	type: 'none' | 'solid' | 'gradient' | 'pattern' | 'picture';
	/** `RRGGBB` */
	rgb?: string;
}
export type XlsChartLineStyle =
	| 'solid'
	| 'dash'
	| 'dot'
	| 'dashDot'
	| 'dashDotDot'
	| 'none'
	| 'darkGray'
	| 'mediumGray'
	| 'lightGray';
export type XlsChartLineWeight = 'hairline' | 'thin' | 'medium' | 'thick';
export interface XlsChartLine {
	style: XlsChartLineStyle;
	weight: XlsChartLineWeight;
	rgb?: string;
}
export type XlsChartMarkerType =
	| 'none'
	| 'square'
	| 'diamond'
	| 'triangle'
	| 'x'
	| 'star'
	| 'shortBar'
	| 'longBar'
	| 'circle'
	| 'plus';
export interface XlsChartMarker {
	type: XlsChartMarkerType;
	/** In points. */
	size: number;
	/** Interior; missing when it is not filled. */
	rgb?: string;
	borderRgb?: string;
}

export interface XlsChartPoint {
	/** Position in the series, from 0. */
	index: number;
	fill?: XlsChartFill;
	line?: XlsChartLine;
	marker?: XlsChartMarker;
	explosion?: number;
}

export interface XlsChartSeries {
	/** Missing for a series Excel names itself (`Series1`). */
	name?: XlsChartText;
	/** Position of its chart group in `groups`. */
	group: number;
	/** Plot order, from 0. */
	order: number;
	/** Values; the vertical values of a scatter or bubble chart. */
	values: XlsChartData;
	/** Category labels; the horizontal values of a scatter or bubble chart. */
	categories?: XlsChartData;
	bubbleSizes?: XlsChartData;
	/** Formatting is missing where it is automatic. */
	fill?: XlsChartFill;
	line?: XlsChartLine;
	marker?: XlsChartMarker;
	smooth: boolean;
	/** Distance of pie slices from the centre, as a percentage. */
	explosion?: number;
	/** Points with formatting of their own, such as the slices of a pie. */
	points?: XlsChartPoint[];
}

/** Series drawn the same way against the same axes. A plain chart has one group. */
export interface XlsChartGroup {
	type: XlsChartType;
	grouping: XlsChartGrouping;
	/** Whether the group uses the secondary axes. */
	secondary: boolean;
	/** Bars and columns: overlap (-100 to 100) and gap (0 to 500), as a percentage of their width. */
	overlap?: number;
	gap?: number;
	/** Pie and doughnut: angle of the first slice, clockwise from the top. */
	firstSliceAngle?: number;
	/** Doughnut: size of the hole as a percentage. */
	holeSize?: number;
	/** Whether the points of a single series get different colours. */
	varyColors: boolean;
}

export type XlsAxisLabels = 'none' | 'low' | 'high' | 'nextToAxis';
export type XlsAxisTicks = 'none' | 'inside' | 'outside' | 'cross';
export interface XlsChartAxis {
	kind: 'category' | 'value' | 'series';
	title?: XlsChartText;
	/** Scale of a value axis. Missing values are automatic. */
	min?: number;
	max?: number;
	majorUnit?: number;
	minorUnit?: number;
	/** Where the other axis crosses: a value, a category number, or the end of the axis. */
	crossesAt?: number | 'max';
	logarithmic?: boolean;
	/** Category axis: whether the value axis crosses between categories rather than on one. */
	betweenCategories?: boolean;
	/** Category axis: every how many categories a label and a tick mark appear. */
	labelInterval?: number;
	tickInterval?: number;
	reversed: boolean;
	/** Missing when the format follows the cells. */
	numFmt?: string;
	labels: XlsAxisLabels;
	majorTicks: XlsAxisTicks;
	minorTicks: XlsAxisTicks;
	majorGridlines: boolean;
	minorGridlines: boolean;
	/** Whether the axis line is drawn. */
	line: boolean;
}
export type XlsChartAxisName = 'category' | 'value' | 'series' | 'secondaryCategory' | 'secondaryValue';

export type XlsLegendPosition = 'bottom' | 'corner' | 'top' | 'right' | 'left' | 'manual';

export interface XlsChartAreaFormat {
	fill?: XlsChartFill;
	line?: XlsChartLine;
}

export interface XlsChart {
	/** Object id, unique on its sheet; 0 for the chart of a chart sheet. */
	id: number;
	name?: string;
	/** Alternative text. */
	description?: string;
	/** Missing for a chart sheet and for a chart in a group. */
	anchor?: XlsAnchor;
	hidden: boolean;
	grouped: boolean;
	/** Type of the first chart group. */
	type: XlsChartType;
	groups: XlsChartGroup[];
	title?: XlsChartText;
	axes: { [K in XlsChartAxisName]?: XlsChartAxis };
	legend?: { position: XlsLegendPosition };
	series: XlsChartSeries[];
	chartArea: XlsChartAreaFormat;
	plotArea: XlsChartAreaFormat;
	/** How empty cells are plotted. */
	emptyCells: 'gap' | 'zero' | 'interpolated';
	/** Whether hidden rows and columns are left out. */
	visibleOnly: boolean;
	/** Parts this model does not describe. They are kept when the chart is edited. */
	unsupported: string[];
}

export const LINE_STYLES: readonly XlsChartLineStyle[] = [
	'solid',
	'dash',
	'dot',
	'dashDot',
	'dashDotDot',
	'none',
	'darkGray',
	'mediumGray',
	'lightGray',
];
/** By `we + 1`. */
export const LINE_WEIGHTS: readonly XlsChartLineWeight[] = ['hairline', 'thin', 'medium', 'thick'];
export const MARKERS: readonly XlsChartMarkerType[] = [
	'none',
	'square',
	'diamond',
	'triangle',
	'x',
	'star',
	'shortBar',
	'longBar',
	'circle',
	'plus',
];
export const AXIS_LABELS: readonly XlsAxisLabels[] = ['none', 'low', 'high', 'nextToAxis'];
export const AXIS_TICKS: readonly XlsAxisTicks[] = ['none', 'inside', 'outside', 'cross'];
export const LEGEND_POSITIONS: readonly XlsLegendPosition[] = [
	'bottom',
	'corner',
	'top',
	'right',
	'left',
];
export const EMPTY_CELLS: readonly XlsChart['emptyCells'][] = ['gap', 'zero', 'interpolated'];

const FULL_LABELS: Readonly<Record<number, string>> = {
	[CH.dataTable]: 'data table',
	[CH.pivotReference]: 'pivot chart',
	[CH.pivotLink]: 'pivot chart',
};
const GROUP_TYPES = new Set<number>([
	CH.bar,
	CH.line,
	CH.pie,
	CH.area,
	CH.scatter,
	CH.radar,
	CH.radarArea,
	CH.surface,
	CH.barOfPie,
]);

export interface ChartContext {
	formulas: PtgContext;
	numberFormats: ReadonlyMap<number, string>;
	palette: readonly string[];
	/** Cached points that may still be read from the file; a tiny file can claim very many. */
	budget: { points: number; work: number };
}

const rgbAt = (data: Uint8Array, at: number): string =>
	[0, 1, 2].map((i) => (data[at + i] ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase();

/** The record that holds the type of a chart group. */
export const groupRecord = (group: ChartNode): ChartNode | undefined =>
	group.children?.find((item) => GROUP_TYPES.has(item.rec.op));

export interface ChartGroupNode {
	node: ChartNode;
	parent: ChartNode;
	secondary: boolean;
}
export function chartGroups(body: readonly ChartNode[]): ChartGroupNode[] {
	return findAll(body, CH.axisParent).flatMap((parent) =>
		findAll(parent.children, CH.chartFormat).map((item) => ({
			node: item,
			parent,
			secondary: field(parent, 0) === 1,
		})),
	);
}

/** Series that hold data; trend lines and error bars are stored as series of their own. */
export const dataSeries = (body: readonly ChartNode[]): ChartNode[] =>
	findAll(body, CH.series).filter((item) => !find(item.children, CH.seriesParent));

export function groupType(group: ChartNode): { type: XlsChartType; grouping: XlsChartGrouping } | undefined {
	const kind = groupRecord(group);
	if (!kind) return undefined;
	const { op } = kind.rec;
	const stack = (flags: number): XlsChartGrouping =>
		flags & 2 ? 'percent' : flags & 1 ? 'stacked' : 'standard';
	switch (op) {
		case CH.bar: {
			const flags = field(kind, 4);
			return { type: flags & 1 ? 'bar' : 'column', grouping: stack(flags >> 1) };
		}
		case CH.line:
			return { type: 'line', grouping: stack(field(kind, 0)) };
		case CH.area:
			return { type: 'area', grouping: stack(field(kind, 0)) };
		case CH.pie:
			return { type: field(kind, 2) ? 'doughnut' : 'pie', grouping: 'standard' };
		case CH.scatter:
			return { type: field(kind, 4) & 1 ? 'bubble' : 'scatter', grouping: 'standard' };
		case CH.barOfPie:
			return { type: kind.rec.data[0] === 2 ? 'barOfPie' : 'pieOfPie', grouping: 'standard' };
		case CH.radar:
			return { type: 'radar', grouping: 'standard' };
		case CH.radarArea:
			return { type: 'filledRadar', grouping: 'standard' };
		default:
			return { type: 'surface', grouping: 'standard' };
	}
}

function readFill(list: readonly ChartNode[] | undefined): XlsChartFill | undefined {
	const area = find(list, CH.areaFormat);
	if (!area || area.rec.data.length < 16 || field(area, 10) & 1) return undefined;
	const pattern = field(area, 8);
	if (pattern === 0) return { type: 'none' };
	const gel = find(list, CH.gelFrame);
	const properties = gel && fillProperties(nodeData(gel));
	if (properties) {
		const { type: kind, color } = properties;
		// msofillSolid, msofillPattern, msofillTexture, msofillPicture, then the shaded kinds.
		if (kind === 1) return { type: 'pattern', rgb: rgbAt(area.rec.data, 0) };
		if (kind === 2 || kind === 3) return { type: 'picture' };
		if (kind >= 4) return { type: 'gradient', rgb: rgbAt(area.rec.data, 0) };
		if (color !== undefined) return { type: 'solid', rgb: color };
	}
	return { type: pattern === 1 ? 'solid' : 'pattern', rgb: rgbAt(area.rec.data, 0) };
}

/** Fill type and plain colour of the property table in a `GelFrame`. */
function fillProperties(data: Uint8Array): { type: number; color?: string } | undefined {
	if (data.length < 8) return undefined;
	const view = viewOf(data);
	const count = view.getUint16(0, true) >> 4;
	const out: { type: number; color?: string } = { type: 0 };
	for (let i = 0, at = 8; i < count && at + 6 <= data.length; i++, at += 6) {
		const id = view.getUint16(at, true) & 0x3fff;
		if (id === 0x0180) out.type = view.getUint32(at + 2, true);
		// The top byte marks palette indexes, scheme and system colours; 2 is a plain colour too.
		if (id === 0x0181 && (data[at + 5]! & ~0x02) === 0) out.color = rgbAt(data, at + 2);
	}
	return out;
}

function readLine(list: readonly ChartNode[] | undefined): XlsChartLine | undefined {
	const item = find(list, CH.lineFormat);
	const data = item?.rec.data;
	if (!item || !data || data.length < 12 || field(item, 8) & 1) return undefined;
	const style = LINE_STYLES[field(item, 4)] ?? 'solid';
	const weight = LINE_WEIGHTS[(field(item, 6) + 1) & 0xffff] ?? 'thin';
	return { style, weight, ...(style === 'none' ? {} : { rgb: readLineXml(list) ?? rgbAt(data, 0) }) };
}

function readMarker(item: ChartNode | undefined): XlsChartMarker | undefined {
	const data = item?.rec.data;
	if (!item || !data || data.length < 20) return undefined;
	const flags = field(item, 10);
	if (flags & 1) return undefined;
	const type = MARKERS[field(item, 8)] ?? 'none';
	return {
		type,
		size: viewOf(data).getUint32(16, true) / 20,
		...(type === 'none' || flags & 0x10 ? {} : { rgb: rgbAt(data, 4) }),
		...(type === 'none' || flags & 0x20 ? {} : { borderRgb: rgbAt(data, 0) }),
	};
}

const areaFormat = (frame: ChartNode | undefined): XlsChartAreaFormat => {
	const fill = readFill(frame?.children);
	const line = readLine(frame?.children);
	return { ...(fill ? { fill } : {}), ...(line ? { line } : {}) };
};

/** `BRAI` of one part of a series or label: 0 name, 1 values, 2 categories, 3 bubble sizes. */
export const referenceNode = (item: ChartNode, id: number): ChartNode | undefined =>
	findAll(item.children, CH.reference).find((entry) => entry.rec.data[0] === id);

function formulaOf(item: ChartNode | undefined, context: ChartContext): string | undefined {
	const data = item?.rec.data;
	if (!item || !data || data[1] !== 2 || data.length <= 8) return undefined;
	const { budget, formulas } = context;
	const result = decodeFormulaBounded(
		data.subarray(8, 8 + field(item, 6)),
		new Uint8Array(),
		formulas,
		{ row: 0, col: 0 },
		{ maxChars: 8192, work: Math.min(budget.work, 32768) },
	);
	budget.work = Math.max(0, budget.work - result.work);
	return result.text;
}

function readText(item: ChartNode, context: ChartContext): XlsChartText | undefined {
	const list = item.children ?? [];
	const reference = referenceNode(item, 0);
	const at = reference ? list.indexOf(reference) : -1;
	const next = at < 0 ? undefined : list[at + 1];
	const text = readSeriesText(next?.rec.op === CH.seriesText ? next : undefined);
	const formula = formulaOf(reference, context);
	if (text === undefined && formula === undefined) return undefined;
	return { text: text ?? '', ...(formula === undefined ? {} : { formula }) };
}

/** Title for a target; a label the user deleted leaves a marked record behind. */
export function titleNode(list: readonly ChartNode[] | undefined, target: number): ChartNode | undefined {
	return findAll(list, CH.text).find((item) => textTarget(item) === target);
}
export const isDeletedText = (item: ChartNode): boolean => (field(item, 24) & 0x40) !== 0;

function readTitle(
	list: readonly ChartNode[] | undefined,
	target: number,
	context: ChartContext,
): XlsChartText | undefined {
	const item = titleNode(list, target);
	return item && !isDeletedText(item) ? readText(item, context) : undefined;
}

function readAxis(item: ChartNode, context: ChartContext): XlsChartAxis {
	const list = item.children;
	const range = find(list, CH.valueRange);
	const categories = find(list, CH.catSerRange);
	const tick = find(list, CH.tick)?.rec.data;
	let line = true;
	let majorGridlines = false;
	let minorGridlines = false;
	list?.forEach((entry, at) => {
		if (entry.rec.op !== CH.axisLine) return;
		const part = field(entry, 0);
		const format = list[at + 1];
		const lineNone = format?.rec.op === CH.lineFormat && field(format, 4) === 5 && !(field(format, 8) & 1);
		if (part === 0) line = !(lineNone && !(field(format, 8) & 4));
		if (part === 1) majorGridlines = !lineNone;
		if (part === 2) minorGridlines = !lineNone;
	});
	const axis: XlsChartAxis = {
		kind: field(item, 0) === 2 ? 'series' : range || !categories ? 'value' : 'category',
		reversed: false,
		// Without a record Excel draws labels next to the axis and outside marks.
		labels: AXIS_LABELS[tick?.[2] ?? 3] ?? 'nextToAxis',
		majorTicks: AXIS_TICKS[tick?.[0] ?? 2] ?? 'none',
		minorTicks: AXIS_TICKS[tick?.[1] ?? 0] ?? 'none',
		majorGridlines,
		minorGridlines,
		line,
	};
	if (range && range.rec.data.length >= 42) {
		const view = viewOf(range.rec.data);
		const flags = view.getUint16(40, true);
		(['min', 'max', 'majorUnit', 'minorUnit', 'crossesAt'] as const).forEach((key, i) => {
			if (!(flags & (1 << i))) axis[key] = view.getFloat64(i * 8, true);
		});
		if (flags & 0x80) axis.crossesAt = 'max';
		axis.reversed = (flags & 0x40) !== 0;
		axis.logarithmic = (flags & 0x20) !== 0;
	} else if (categories) {
		const flags = field(categories, 6);
		if (flags & 2) axis.crossesAt = 'max';
		else if (axis.kind === 'category' && field(categories, 0) !== 1) axis.crossesAt = field(categories, 0);
		axis.betweenCategories = (flags & 1) !== 0;
		axis.reversed = (flags & 4) !== 0;
		axis.labelInterval = field(categories, 2);
		axis.tickInterval = field(categories, 4);
	}
	const format = find(list, CH.numberFormat);
	const id = field(format, 0);
	const numFmt = format && (context.numberFormats.get(id) ?? XLS_BUILTIN_FORMATS[id]);
	if (numFmt !== undefined) axis.numFmt = numFmt;
	return axis;
}

const AXIS_NAMES: readonly (readonly (XlsChartAxisName | undefined)[])[] = [
	['category', 'value', 'series'],
	['secondaryCategory', 'secondaryValue'],
];
/** Title targets of the axes, by axis type. */
export const AXIS_TARGETS: readonly number[] = [3, 2, 7];

export function axisNodes(
	body: readonly ChartNode[],
): { name: XlsChartAxisName; node: ChartNode; parent: ChartNode; type: number }[] {
	return findAll(body, CH.axisParent).flatMap((parent) =>
		findAll(parent.children, CH.axis).flatMap((item) => {
			const type = field(item, 0);
			const name = AXIS_NAMES[field(parent, 0) === 1 ? 1 : 0]![type];
			return name ? [{ name, node: item, parent, type }] : [];
		}),
	);
}

export function legendNode(body: readonly ChartNode[]): { node: ChartNode; group: ChartNode } | undefined {
	for (const { node: group } of chartGroups(body)) {
		const item = find(group.children, CH.legend);
		if (item) return { node: item, group };
	}
	return undefined;
}

function legendPosition(item: ChartNode): XlsLegendPosition {
	const layout = find(item.children, CH.layout)?.rec.data;
	// Excel 2007 and later keep the side here, with offsets when the legend was dragged.
	if (layout && layout.length >= 26) {
		const moved = viewOf(layout).getUint32(18, true) !== 0;
		return (!moved && LEGEND_POSITIONS[(layout[16]! >> 1) & 0x0f]) || 'manual';
	}
	return LEGEND_POSITIONS[item.rec.data[16] ?? 7] ?? 'manual';
}

export type CacheTable = Map<number, Map<number, XlsCellValue>>;

/** Cached points after `End`, by `SIIndex` type (1 values, 2 categories, 3 sizes), series and point. */
export function readCache(root: readonly ChartNode[]): CacheTable[] {
	const out: CacheTable[] = [new Map(), new Map(), new Map(), new Map()];
	let table: CacheTable | undefined;
	for (const { rec: record } of root) {
		const { op, data } = record;
		if (op === CH.cacheIndex) {
			table = out[viewOf(data).getUint16(0, true)];
			continue;
		}
		if (!table || data.length < 6) continue;
		const view = viewOf(data);
		let value: XlsCellValue;
		if (op === 0x0203 && data.length >= 14) value = view.getFloat64(6, true);
		else if (op === 0x0205 && data.length >= 8)
			value = data[7] ? { error: BIFF_ERRORS[data[6]!] ?? '#VALUE!' } : data[6] !== 0;
		else if (op === 0x0204 && data.length >= 9) value = labelText(data);
		else if (op === 0x0201) value = null;
		else continue;
		const series = view.getUint16(2, true);
		let points = table.get(series);
		if (!points) table.set(series, (points = new Map()));
		points.set(view.getUint16(0, true), value);
	}
	return out;
}

function labelText(data: Uint8Array): string {
	const view = viewOf(data);
	const wide = (data[8]! & 1) !== 0;
	const count = Math.min(view.getUint16(6, true), Math.floor((data.length - 9) / (wide ? 2 : 1)));
	let text = '';
	for (let i = 0; i < count; i++)
		text += String.fromCharCode(wide ? view.getUint16(9 + i * 2, true) : data[9 + i]!);
	return text;
}

/** Decode the records of one chart substream. Undefined when it holds no chart this module knows. */
export function readChart(
	records: readonly XlsRec[],
	context: ChartContext,
): Omit<XlsChart, 'id' | 'hidden' | 'grouped'> | undefined {
	const root = parseChart(records);
	const body = chartBody(root);
	const unsupported = new Set<string>();
	const groupNodes = chartGroups(body);
	const groups: XlsChartGroup[] = [];
	for (const { node: item, secondary } of groupNodes) {
		const kind = groupType(item);
		if (!kind) return undefined;
		const data = groupRecord(item)!;
		const group: XlsChartGroup = { ...kind, secondary, varyColors: (field(item, 16) & 1) !== 0 };
		if (kind.type === 'column' || kind.type === 'bar') {
			// Files of Excel store the overlap with the opposite sign of the specification's text.
			group.overlap = -(((field(data, 0) << 16) >> 16) || 0) || 0;
			group.gap = field(data, 2);
		}
		if (kind.type === 'pie' || kind.type === 'doughnut') group.firstSliceAngle = field(data, 0);
		if (kind.type === 'doughnut') group.holeSize = field(data, 2);
		groups.push(group);
		if (find(item.children, CH.chart3d)) unsupported.add('3-D view');
		if (find(item.children, CH.dropBar)) unsupported.add('up and down bars');
		if (find(item.children, CH.chartLine)) unsupported.add('drop, high-low and series lines');
		if (find(item.children, CH.dataFormat)) unsupported.add('chart group formatting');
	}
	if (!groups.length) return undefined;

	const cache = readCache(root);
	const all = findAll(body, CH.series);
	const series: XlsChartSeries[] = [];
	all.forEach((item, index) => {
		if (find(item.children, CH.trendLine)) unsupported.add('trend lines');
		if (find(item.children, CH.errorBars)) unsupported.add('error bars');
		if (find(item.children, CH.seriesParent)) return;
		const formats = findAll(item.children, CH.dataFormat);
		const own = formats.find((entry) => field(entry, 0) === 0xffff);
		if (formats.some((entry) => field(find(entry.children, CH.attachedLabel), 0)))
			unsupported.add('data labels');
		const data = (id: number, table: number): XlsChartData | undefined => {
			const formula = formulaOf(referenceNode(item, id), context);
			const points = cache[table]!.get(index);
			const values = points ? pointList(points, context) : [];
			if (formula === undefined && !values.length) return undefined;
			return { ...(formula === undefined ? {} : { formula }), cache: values };
		};
		const name = readText(item, context);
		const link = find(item.children, CH.seriesToGroup);
		const group = Math.min(field(link, 0), groups.length - 1);
		const { type } = groups[group]!;
		const points = formats.flatMap((entry) => {
			const point = field(entry, 0);
			const format = point === 0xffff ? {} : readFormat(entry, type);
			return Object.keys(format).length ? [{ index: point, ...format }] : [];
		});
		const categories = data(2, 2);
		const bubbleSizes = type === 'bubble' ? data(3, 3) : undefined;
		series.push({
			...(name ? { name } : {}),
			group,
			order: own ? field(own, 4) : index,
			values: data(1, 1) ?? { cache: [] },
			...(categories ? { categories } : {}),
			...(bubbleSizes ? { bubbleSizes } : {}),
			...readFormat(own, type),
			smooth: (field(find(own?.children, CH.seriesFormat), 0) & 1) !== 0,
			...(points.length ? { points } : {}),
		});
	});

	const axes: XlsChart['axes'] = {};
	for (const { name, node: item, parent, type } of axisNodes(body)) {
		const axis = readAxis(item, context);
		const title = readTitle(parent.children, AXIS_TARGETS[type]!, context);
		if (title) axis.title = title;
		axes[name] = axis;
	}
	for (const item of [...root, ...body]) {
		const label = FULL_LABELS[item.rec.op];
		if (label) unsupported.add(label);
	}
	if (
		findAll(body, CH.text).some((item) => textTarget(item) === 4 && !isDeletedText(item)) ||
		groupNodes.some(({ node: item }) => find(item.children, CH.defaultText))
	)
		unsupported.add('data labels');
	// The drawing layer of a chart without shapes has one record with only its root group.
	if (root.some((item) => item.rec.op === 0x005d)) unsupported.add('drawings');

	const title = readTitle(body, 1, context);
	const legend = legendNode(body);
	const properties = find(body, CH.sheetProperties)?.rec.data;
	const primary = findAll(body, CH.axisParent)[0]?.children ?? [];
	const plotAt = primary.findIndex((item) => item.rec.op === CH.plotArea);
	const plot = plotAt < 0 ? undefined : primary[plotAt + 1];
	return {
		type: groups[0]!.type,
		groups,
		...(title ? { title } : {}),
		axes,
		...(legend ? { legend: { position: legendPosition(legend.node) } } : {}),
		series,
		chartArea: areaFormat(find(body, CH.frame)),
		plotArea: areaFormat(plot?.rec.op === CH.frame ? plot : undefined),
		emptyCells: EMPTY_CELLS[properties?.[2] ?? 0] ?? 'gap',
		visibleOnly: ((properties?.[0] ?? 2) & 2) !== 0,
		unsupported: [...unsupported],
	};
}

/** Formatting of a series or point that its chart type uses and that is not automatic. */
function readFormat(item: ChartNode | undefined, type: XlsChartType): Omit<XlsChartPoint, 'index'> {
	const list = item?.children;
	const lines = type === 'line' || type === 'scatter' || type === 'radar';
	const fill = lines ? undefined : readFill(list);
	const line = readLine(list);
	const marker = lines ? readMarker(find(list, CH.markerFormat)) : undefined;
	// Here the fill properties are those of the markers.
	const gel = marker?.rgb && find(list, CH.gelFrame);
	if (gel) marker.rgb = fillProperties(nodeData(gel))?.color ?? marker.rgb;
	const explosion = field(find(list, CH.pieFormat), 0);
	return {
		...(fill ? { fill } : {}),
		...(line ? { line } : {}),
		...(marker ? { marker } : {}),
		...(explosion && (type === 'pie' || type === 'doughnut') ? { explosion } : {}),
	};
}

function pointList(points: ReadonlyMap<number, XlsCellValue>, { budget }: ChartContext): XlsCellValue[] {
	let length = 0;
	for (const index of points.keys()) length = Math.max(length, index + 1);
	if (length > budget.points) return [];
	budget.points -= length;
	return Array.from({ length }, (_, i) => points.get(i) ?? null);
}
