/**
 * Decodes the charts of a workbook, embedded ones and chart sheets, into a
 * model. What a chart holds beyond the model is named in its `unsupported`.
 *
 * @module legacy-excel-chart-read
 */
import { exactLine, isAutomaticLook, isAutomaticMarker, nearColor, readEffects } from './legacy-excel-chart-effects.js';
import type { XlsControl } from './legacy-excel-control-read.js';
import type { XlsPicture } from './legacy-excel-object-read.js';
import type { XlsAnchor } from './legacy-excel-anchor.js';
import {
	areaFormat,
	BAR_SHAPES,
	AUTOMATIC_WIDTH,
	fillProperties,
	formulaOf,
	pointList,
	readFill,
	readLine,
	readMarker,
	themeColor,
	readText,
	referenceNode,
	type ChartContext,
	type XlsBarShape,
	type XlsChartAreaFormat,
	type XlsChartData,
	type XlsChartLine,
	type XlsChartPoint,
	type XlsChartSeries,
	type XlsChartText,
} from './legacy-excel-chart-format-read.js';
import {
	errorDirection,
	readDataTable,
	readErrorBars,
	readFont,
	readGroupLine,
	readLabels,
	readSplit,
	readTrendline,
	readUpDownBars,
	readView3d,
	textFont,
	type XlsChartDataTable,
	type XlsChartFont,
	type XlsChartGroupLine,
	type XlsChartSplit,
	type XlsChartUpDownBars,
	type XlsChartView3d,
} from './legacy-excel-chart-parts-read.js';
import {
	CH,
	chartBody,
	field,
	find,
	findAll,
	nodeData,
	parseChart,
	textTarget,
	type ChartNode,
} from './legacy-excel-chart-records.js';
import { isOverlay } from './legacy-excel-chart-overlay.js';
import { legendPlace, plotAreaPlace, textPlace, type XlsChartPlace, type XlsPlotAreaPlace } from './legacy-excel-chart-place.js';
import type { XlsShape } from './legacy-excel-shape-read.js';
import { viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';

export * from './legacy-excel-chart-format-read.js';
export * from './legacy-excel-chart-parts-read.js';
export type { XlsChartFillDetails, XlsChartFillPicture, XlsChartGradient } from './legacy-excel-chart-fill.js';
export type { XlsChartPlace, XlsPlotAreaPlace } from './legacy-excel-chart-place.js';

/** Charts whose labels move around a centre. */
const ROUND: ReadonlySet<string> = new Set(['pie', 'doughnut', 'pieOfPie', 'barOfPie']);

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
	/** Lines from the points down to the axis: line and area charts. */
	dropLines?: XlsChartGroupLine;
	/** Lines between the highest and lowest series: line and stock charts. */
	highLowLines?: XlsChartGroupLine;
	/** Lines between the parts of stacked bars, or between the two plots of a pie of pie. */
	seriesLines?: XlsChartGroupLine;
	/** Bars between the first and last series of a line chart, as in an open-high-low-close chart. */
	upDownBars?: XlsChartUpDownBars;
	/** Missing for a flat chart. */
	view3d?: XlsChartView3d;
	/** Bubble charts: size as a percentage of the default, and what the sizes stand for. */
	bubbleScale?: number;
	bubbleSizeIs?: 'area' | 'width';
	negativeBubbles?: boolean;
	/** Surface charts drawn as lines only. */
	wireframe?: boolean;
	/** Radar charts. */
	categoryLabels?: boolean;
	/** Pie of pie and bar of pie: which points are in the second plot, and its size. */
	split?: XlsChartSplit;
	secondSize?: number;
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
	/** The axis is not shown at all, as one deleted in Excel: no line, labels or marks, whatever is said of them. */
	hidden?: true;
	/** Formats of the lines, where they are not automatic. */
	lineFormat?: XlsChartLine;
	majorGridlineFormat?: XlsChartLine;
	minorGridlineFormat?: XlsChartLine;
	titleFont?: XlsChartFont;
	titlePlace?: XlsChartPlace;
	/** Fill, border and effects of the frame around the title. */
	titleFormat?: XlsChartAreaFormat;
	/** Degrees the title is turned upwards; from 91 it is `value - 90` degrees downwards, and 255 stacks its letters. */
	titleRotation?: number;
	labelFont?: XlsChartFont;
}
export type XlsChartAxisName = 'category' | 'value' | 'series' | 'secondaryCategory' | 'secondaryValue';

export type XlsLegendPosition = 'bottom' | 'corner' | 'top' | 'right' | 'left' | 'manual';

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
	titleFont?: XlsChartFont;
	titlePlace?: XlsChartPlace;
	/** Fill, border and effects of the frame around the title. */
	titleFormat?: XlsChartAreaFormat;
	/** The title lies over the plot area, which keeps its size. */
	titleOverlay?: true;
	/** Set when the title is the name of the only series, which the file does not repeat. */
	automaticTitle?: true;
	/** Set when the chart has a title without a text. Excel shows "Chart Title" there, in its own language. */
	placeholderTitle?: true;
	/** No Excel from 2007 on saved the chart. Excel 16 gives such a chart another layout, with more room around the plot area. */
	earlierLayout?: true;
	/** Font of texts that name none. */
	font?: XlsChartFont;
	axes: { [K in XlsChartAxisName]?: XlsChartAxis };
	legend?: {
		position: XlsLegendPosition;
		font?: XlsChartFont;
		/** Where it was dragged to, and the side for which the plot area still leaves room. */
		place?: XlsChartPlace;
		side?: Exclude<XlsLegendPosition, 'manual'>;
		/** It lies over the plot area, which keeps its size. */
		overlay?: true;
	} & XlsChartAreaFormat;
	dataTable?: XlsChartDataTable;
	series: XlsChartSeries[];
	chartArea: XlsChartAreaFormat;
	plotArea: XlsChartAreaFormat & { place?: XlsPlotAreaPlace };
	/** Size in points when the chart was last saved. */
	size?: { width: number; height: number };
	/** Of a 3-D chart. */
	walls?: XlsChartAreaFormat;
	floor?: XlsChartAreaFormat;
	/** How empty cells are plotted. */
	emptyCells: 'gap' | 'zero' | 'interpolated';
	/** Whether hidden rows and columns are left out. */
	visibleOnly: boolean;
	/** Shapes and text boxes drawn inside the chart, in drawing order. Their object ids are unique in the chart. */
	shapes: XlsShape[];
	/** Pictures inside the chart. */
	pictures: XlsPicture[];
	/** Form controls, which only the chart of a chart sheet can have. */
	controls: XlsControl[];
	/** Parts this model does not describe. They are kept when the chart is edited. */
	unsupported: string[];
}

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

/** Look of the frame around a title, if it has one. */
function titleFormat(item: ChartNode | undefined, context: ChartContext): XlsChartAreaFormat | undefined {
	const frame = item && !isDeletedText(item) ? find(item.children, CH.frame) : undefined;
	const format = frame && areaFormat(frame, context.theme);
	return format && ((format.fill && format.fill.type !== 'none') || (format.line && format.line.style !== 'none')) ? format : undefined;
}

function readAxis(item: ChartNode, context: ChartContext): XlsChartAxis {
	const list = item.children;
	const range = find(list, CH.valueRange);
	const categories = find(list, CH.catSerRange);
	const tick = find(list, CH.tick)?.rec.data;
	let line = true;
	let hidden = false;
	let majorGridlines = false;
	let minorGridlines = false;
	list?.forEach((entry, at) => {
		if (entry.rec.op !== CH.axisLine) return;
		const part = field(entry, 0);
		const format = list[at + 1];
		const lineNone = format?.rec.op === CH.lineFormat && field(format, 4) === 5 && !(field(format, 8) & 1);
		if (part === 0) {
			line = !lineNone;
			hidden = lineNone && !(field(format, 8) & 4);
		}
		if (part === 1) majorGridlines = !lineNone;
		if (part === 2) minorGridlines = !lineNone;
	});
	const streams = findAll(list, CH.shapeProperties);
	const lineOf = (part: number): XlsChartLine | undefined => {
		const at = list?.findIndex((entry) => entry.rec.op === CH.axisLine && field(entry, 0) === part) ?? -1;
		const next = at < 0 ? undefined : list![at + 1];
		const found = next?.rec.op === CH.lineFormat ? readLine([next, ...streams], context.theme, part) : undefined;
		return found?.style === 'none' ? undefined : found;
	};
	const [lineFormat, majorGridlineFormat, minorGridlineFormat] = [lineOf(0), lineOf(1), lineOf(2)];
	const colored = tick && tick.length >= 26 && !(tick[24]! & 1);
	const rgb = colored ? [4, 5, 6].map((at) => tick[at]!.toString(16).padStart(2, '0')).join('').toUpperCase() : undefined;
	const labelFont = readFont(list, context, rgb);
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
		...(hidden ? { hidden } : {}),
		...(lineFormat ? { lineFormat } : {}),
		...(majorGridlineFormat ? { majorGridlineFormat } : {}),
		...(minorGridlineFormat ? { minorGridlineFormat } : {}),
		...(labelFont ? { labelFont } : {}),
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
		if (kind.type === 'bubble') {
			group.bubbleScale = field(data, 0);
			group.bubbleSizeIs = field(data, 2) === 2 ? 'width' : 'area';
			group.negativeBubbles = (field(data, 4) & 2) !== 0;
		}
		if (kind.type === 'surface') group.wireframe = !(field(data, 0) & 1);
		if (kind.type === 'radar' || kind.type === 'filledRadar')
			group.categoryLabels = (field(data, 0) & 1) !== 0;
		if (kind.type === 'pieOfPie' || kind.type === 'barOfPie') {
			group.gap = field(data, 10);
			group.secondSize = field(data, 8);
			const split = readSplit(item);
			if (split) group.split = split;
		}
		const lines = [0, 1, 2].map((id) => readGroupLine(item, id, context.theme));
		(['dropLines', 'highLowLines', 'seriesLines'] as const).forEach((key, i) => {
			if (lines[i]) group[key] = lines[i];
		});
		const bars = readUpDownBars(item, context.theme);
		if (bars) group.upDownBars = bars;
		const view = readView3d(item, kind.type === 'column' || kind.type === 'bar', find(body, CH.plotLayout) !== undefined);
		if (view) group.view3d = view;
		groups.push(group);
	}
	if (!groups.length) return undefined;

	const cache = readCache(root);
	const all = findAll(body, CH.series);
	const series: XlsChartSeries[] = [];
	const added = new Map<number, { item: ChartNode; index: number }[]>();
	all.forEach((item, index) => {
		const parent = field(find(item.children, CH.seriesParent), 0);
		if (parent) push(added, parent - 1, { item, index });
	});
	const texts = new Map<string, ChartNode>();
	for (const item of findAll(body, CH.text)) {
		const link = find(item.children, CH.objectLink);
		if (link && field(link, 0) === 4) texts.set(`${field(link, 2)},${field(link, 4)}`, item);
	}
	const labelled = new Map<number, number[]>();
	for (const key of texts.keys()) {
		const [index, point] = key.split(',').map(Number) as [number, number];
		push(labelled, index, point);
	}
	all.forEach((item, index) => {
		if (find(item.children, CH.seriesParent)) return;
		const formats = findAll(item.children, CH.dataFormat);
		const own = formats.find((entry) => field(entry, 0) === 0xffff);
		const data = (id: number, table: number): XlsChartData | undefined => {
			const formula = formulaOf(referenceNode(item, id), context);
			const points = cache[table]!.get(index);
			const values = points ? pointList(points, context) : [];
			if (formula === undefined && !values.length) return undefined;
			// Without cells to look at, blanks at the end show in the number of points only.
			const count = formula === undefined ? Math.min(field(item, [6, 4, 10][table - 1]!), 4000) : 0;
			while (values.length < count) values.push(null);
			return { ...(formula === undefined ? {} : { formula }), cache: values };
		};
		const name = readText(item, context);
		const link = find(item.children, CH.seriesToGroup);
		const group = Math.min(field(link, 0), groups.length - 1);
		const { type, view3d } = groups[group]!;
		const solid = view3d !== undefined || type === 'surface';
		const pointFormats = new Map<number, ChartNode | undefined>();
		for (const entry of formats) if (entry !== own) pointFormats.set(field(entry, 0), entry);
		for (const key of labelled.get(index) ?? [])
			if (key !== 0xffff && !pointFormats.has(key)) pointFormats.set(key, undefined);
		const points = [...pointFormats].sort(([a], [b]) => a - b).flatMap(([point, entry]) => {
			const attached = find(entry?.children, CH.attachedLabel);
			const labels = readLabels(texts.get(`${index},${point}`), attached, context, true, ROUND.has(type));
			const format = { ...readFormat(entry, type, solid, context.theme), ...(labels ? { labels } : {}) };
			return Object.keys(format).length ? [{ index: point, ...format }] : [];
		});
		const groupFormat = find(groupNodes[group]!.node.children, CH.dataFormat);
		const attached =
			find(own?.children, CH.attachedLabel) ?? find(groupFormat?.children, CH.attachedLabel);
		const labels = readLabels(texts.get(`${index},65535`), attached, context, false);
		const parts = added.get(index) ?? [];
		const trendlines = parts.flatMap((part) => readTrendline(part.item, context) ?? []);
		const errors = (plus: number, minus: number) => {
			const [up, down] = [plus, minus].map((way) => parts.find((part) => errorDirection(part.item) === way));
			return readErrorBars(up?.item, down?.item, context, (entry) => {
				const own = parts.find((part) => part.item === entry)!;
				const points = cache[plus === 1 ? 2 : 1]!.get(own.index);
				return points ? pointList(points, context) : [];
			});
		};
		const [errorY, errorX] = parts.length ? [errors(3, 4), errors(1, 2)] : [];
		const shape = groups[group]!.view3d && find(own?.children, CH.barShape)?.rec.data;
		const categories = data(2, 2);
		const bubbleSizes = type === 'bubble' ? data(3, 3) : undefined;
		series.push({
			...(name ? { name } : {}),
			group,
			order: own ? field(own, 4) : index,
			values: data(1, 1) ?? { cache: [] },
			...(categories ? { categories } : {}),
			...(bubbleSizes ? { bubbleSizes } : {}),
			...readFormat(groupFormat, type, solid, context.theme),
			...readFormat(own, type, solid, context.theme, own && field(own, 4) < 6 ? context.theme?.[4 + field(own, 4)] : undefined),
			smooth: (field(find(own?.children, CH.seriesFormat), 0) & 1) !== 0,
			...(type === 'bubble'
				? { bubble3d: (field(find(own?.children, CH.seriesFormat), 0) & 2) !== 0 }
				: {}),
			...(shape && (type === 'column' || type === 'bar')
				? { shape: BAR_SHAPES[(shape[0]! & 1) + shape[1]! * 2] ?? ('box' satisfies XlsBarShape) }
				: {}),
			...(labels ? { labels } : {}),
			...(trendlines.length ? { trendlines } : {}),
			...(errorY || errorX
				? { errorBars: { ...(errorY ? { y: errorY } : {}), ...(errorX ? { x: errorX } : {}) } }
				: {}),
			...(points.length ? { points } : {}),
		});
	});

	const axes: XlsChart['axes'] = {};
	for (const { name, node: item, parent, type } of axisNodes(body)) {
		const axis = readAxis(item, context);
		const title = readTitle(parent.children, AXIS_TARGETS[type]!, context);
		if (title) axis.title = title;
		const titleFont = title && textFont(titleNode(parent.children, AXIS_TARGETS[type]!), context);
		if (titleFont) axis.titleFont = titleFont;
		const place = title && textPlace(titleNode(parent.children, AXIS_TARGETS[type]!), 'plotArea');
		if (place) axis.titlePlace = place;
		const format = title && titleFormat(titleNode(parent.children, AXIS_TARGETS[type]!), context);
		if (format) axis.titleFormat = format;
		const look = title && titleNode(parent.children, AXIS_TARGETS[type]!)?.rec.data;
		if (look && look.length >= 32) axis.titleRotation = viewOf(look).getUint16(30, true);
		axes[name] = axis;
	}
	for (const item of [...root, ...body]) {
		const label = FULL_LABELS[item.rec.op];
		if (label) unsupported.add(label);
	}
	// The drawing layer of a chart without shapes has one record with only its root group.
	if (root.some((item) => item.rec.op === 0x005d)) unsupported.add('drawings');

	const title = readTitle(body, 1, context);
	const titleItem = titleNode(body, 1);
	const titleFont = titleItem && !isDeletedText(titleItem) ? textFont(titleItem, context) : undefined;
	const defaults = findAll(body, CH.defaultText).map((item) => body[body.indexOf(item) + 1]);
	const font = textFont(defaults.at(-1), context);
	const legend = legendNode(body);
	const titlePlace = title && textPlace(titleNode(body, 1), 'chart');
	const titleLook = titleFormat(titleItem, context);
	const untitled = !title && titleItem !== undefined && !isDeletedText(titleItem);
	const automaticTitle = untitled && series.length === 1;
	const area = find(root, CH.chart)?.rec.data;
	const size = area && area.length >= 16 ? { width: viewOf(area).getInt32(8, true) / 65536, height: viewOf(area).getInt32(12, true) / 65536 } : undefined;
	const plotPlace = plotAreaPlace(body);
	const moved = legend && legendPlace(legend.node);
	const legendLayout = moved && find(legend.node.children, CH.layout)?.rec.data;
	const side = legendLayout && LEGEND_POSITIONS[(legendLayout[16]! >> 1) & 0x0f];
	const legendFont = legend && textFont(find(legend.node.children, CH.text), context);
	const dataTable = readDataTable(body);
	const surfaces = groups.some((group) => group.view3d) ? axisNodes(body) : [];
	const walls = surfaces.find((item) => item.name === 'category');
	const floor = surfaces.find((item) => item.name === 'value');
	const properties = find(body, CH.sheetProperties)?.rec.data;
	const primary = findAll(body, CH.axisParent)[0]?.children ?? [];
	const plotAt = primary.findIndex((item) => item.rec.op === CH.plotArea);
	const plot = plotAt < 0 ? undefined : primary[plotAt + 1];
	return {
		type: groups[0]!.type,
		groups,
		...(title ? { title } : {}),
		...(titleFont ? { titleFont } : {}),
		...(titlePlace ? { titlePlace } : {}),
		...(titleLook ? { titleFormat: titleLook } : {}),
		...(titleItem && !isDeletedText(titleItem) && isOverlay(titleItem.children) ? { titleOverlay: true } : {}),
		...(automaticTitle ? { automaticTitle } : {}),
		...(untitled && !automaticTitle ? { placeholderTitle: true } : {}),
		...(records.some(({ op }) => op === CH.plotLayout) ? {} : { earlierLayout: true }),
		...(font ? { font } : {}),
		axes,
		...(legend
			? { legend: { position: legendPosition(legend.node), ...(legendFont ? { font: legendFont } : {}), ...(moved ? { place: moved } : {}), ...(isOverlay(legend.node.children) ? { overlay: true as const } : {}), ...(side && side !== 'manual' ? { side } : {}), ...areaFormat(find(legend.node.children, CH.frame), context.theme) } }
			: {}),
		...(dataTable ? { dataTable } : {}),
		series,
		chartArea: areaFormat(find(body, CH.frame), context.theme),
		plotArea: { ...areaFormat(plot?.rec.op === CH.frame ? plot : undefined, context.theme), ...(plotPlace ? { place: plotPlace } : {}) },
		...(size && size.width > 0 && size.height > 0 ? { size } : {}),
		...(walls ? { walls: surfaceFormat(walls.node, context.theme) } : {}),
		...(floor ? { floor: surfaceFormat(floor.node, context.theme) } : {}),
		emptyCells: EMPTY_CELLS[properties?.[2] ?? 0] ?? 'gap',
		visibleOnly: ((properties?.[0] ?? 2) & 2) !== 0,
		// Added by the caller, which knows the picture store.
		shapes: [],
		pictures: [],
		controls: [],
		unsupported: [...unsupported],
	};
}

function push<T>(map: Map<number, T[]>, key: number, item: T): void {
	const list = map.get(key);
	if (list) list.push(item);
	else map.set(key, [item]);
}

/** Formatting of a series or point that its chart type uses and that is not automatic. */
function readFormat(item: ChartNode | undefined, type: XlsChartType, solid: boolean, theme?: readonly string[], accent?: string): Omit<XlsChartPoint, 'index'> {
	const list = item?.children;
	const lines = !solid && (type === 'line' || type === 'scatter' || type === 'radar');
	const fill = lines ? undefined : readFill(list);
	const line = readLine(list, theme);
	const marker = lines ? readMarker(find(list, CH.markerFormat)) : undefined;
	// Here the fill properties are those of the markers.
	const gel = marker?.rgb && find(list, CH.gelFrame);
	if (gel) marker.rgb = fillProperties(nodeData(gel))?.color ?? marker.rgb;
	// At times Excel writes only the palette colour nearest to that of an automatic line or marker.
	const legacy = line?.rgb ?? marker?.borderRgb;
	if (gel && marker.rgb && marker.borderRgb && isAutomaticMarker(list) && nearColor(marker.rgb, marker.borderRgb)) marker.borderRgb = marker.rgb;
	const edge = marker?.borderRgb && exactLine(list, marker.borderRgb, theme, 1).rgb;
	if (edge) marker.borderRgb = edge;
	const exact = lines ? themeColor(list) : undefined;
	const own = lines ? (exact ?? (accent && legacy && isAutomaticLook(list) && nearColor(accent, legacy) ? accent : undefined)) : undefined;
	if (own) {
		// The records hold palette colours close to those of the theme, which the fill has exactly.
		if (line && line.style !== 'none') Object.assign(line, { rgb: own, ...(exact && line.weight === 'thick' ? { width: AUTOMATIC_WIDTH } : {}) });
		if (marker?.borderRgb) marker.borderRgb = own;
	}
	const explosion = field(find(list, CH.pieFormat), 0);
	const effects = readEffects(list, theme);
	const markerEffects = lines ? readEffects(list, theme, 1) : undefined;
	return {
		...(fill ? { fill } : {}),
		...(line ? { line } : {}),
		...(marker ? { marker } : {}),
		...(effects ? { effects } : {}),
		...(markerEffects ? { markerEffects } : {}),
		...(explosion && (type === 'pie' || type === 'doughnut') ? { explosion } : {}),
	};
}


/** Walls and floor of a 3-D chart: the formats after the axis line of type 3. */
export function surfaceNodes(axis: ChartNode): ChartNode[] {
	const list = axis.children ?? [];
	const at = list.findIndex((item) => item.rec.op === CH.axisLine && field(item, 0) === 3);
	if (at < 0) return [];
	const known: readonly number[] = [CH.lineFormat, CH.areaFormat, CH.gelFrame];
	let end = at + 1;
	while (list[end] && known.includes(list[end]!.rec.op)) end++;
	return list.slice(at + 1, end);
}
function surfaceFormat(axis: ChartNode, theme?: readonly string[]): XlsChartAreaFormat {
	const list = surfaceNodes(axis);
	const fill = readFill(list);
	const line = readLine([...list, ...findAll(axis.children, CH.shapeProperties)], theme, 3);
	return { ...(fill ? { fill } : {}), ...(line ? { line } : {}) };
}
