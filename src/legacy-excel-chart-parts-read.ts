/**
 * Reads what a chart adds to its series and groups: trend lines, error bars,
 * data labels, the data table, lines and bars between series, and the 3-D view.
 *
 * @module legacy-excel-chart-parts-read
 */
import { exactTextColor, readTextEffects, type XlsChartTextEffects } from './legacy-excel-chart-effects.js';
import { readViewExtension } from './legacy-excel-chart-view-extension.js';
import {
	areaFormat,
	formulaOf,
	readLine,
	readText,
	referenceNode,
	type ChartContext,
	type XlsChartAreaFormat,
	type XlsChartData,
	type XlsChartLine,
	type XlsChartText,
} from './legacy-excel-chart-format-read.js';
import { textPlace, type XlsChartPlace } from './legacy-excel-chart-place.js';
import { CH, field, find, findAll, type ChartNode } from './legacy-excel-chart-records.js';
import { viewOf } from './legacy-excel-stream-model.js';
import { XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';

export interface XlsChartFont {
	name: string;
	/** In points. */
	size: number;
	bold: boolean;
	italic: boolean;
	/** `RRGGBB`; missing when automatic. */
	rgb?: string;
	/** Shadows and the like of Excel 2007 and later. */
	effects?: XlsChartTextEffects;
}

export type XlsTrendlineType =
	| 'linear'
	| 'polynomial'
	| 'exponential'
	| 'logarithmic'
	| 'power'
	| 'movingAverage';
export interface XlsChartTrendline {
	type: XlsTrendlineType;
	/** Of a polynomial, 2 to 6. */
	order?: number;
	/** Of a moving average. */
	period?: number;
	/** Where the line has to cross the value axis. */
	intercept?: number;
	/** Periods the line goes on before and after the data. */
	forward: number;
	backward: number;
	showEquation: boolean;
	showRSquared: boolean;
	/** Missing when Excel names it after its series. */
	name?: string;
	line?: XlsChartLine;
}

export type XlsErrorBarType = 'fixed' | 'percent' | 'standardDeviation' | 'standardError' | 'custom';
export interface XlsChartErrorBars {
	type: XlsErrorBarType;
	include: 'both' | 'plus' | 'minus';
	/** Value, percentage or number of standard deviations. */
	amount?: number;
	/** Lengths of custom error bars. */
	plus?: XlsChartData;
	minus?: XlsChartData;
	/** Whether the bars end in a cross line. */
	cap: boolean;
	line?: XlsChartLine;
}

export type XlsLabelPosition =
	| 'auto'
	| 'outsideEnd'
	| 'insideEnd'
	| 'center'
	| 'insideBase'
	| 'above'
	| 'below'
	| 'left'
	| 'right'
	| 'bestFit'
	| 'custom';
export interface XlsChartLabels {
	value: boolean;
	/** Category name, or the horizontal value of a scatter or bubble chart. */
	category: boolean;
	seriesName: boolean;
	/** Pie and doughnut charts. */
	percentage: boolean;
	bubbleSize: boolean;
	legendKey: boolean;
	/** Between the parts above; missing when it is Excel's default. */
	separator?: string;
	position: XlsLabelPosition;
	/** Where the label of a point was moved to by hand. */
	place?: XlsChartPlace;
	/** Missing when the format follows the cells. */
	numFmt?: string;
	/** Text typed into the label of a point, instead of the parts above. */
	text?: XlsChartText;
	font?: XlsChartFont;
	/** The label of a point that was removed while its series has labels. */
	hidden?: boolean;
}

export interface XlsChartDataTable {
	horizontalBorders: boolean;
	verticalBorders: boolean;
	outline: boolean;
	legendKeys: boolean;
}

/** Lines between series, with the format they have if it is not automatic. */
export interface XlsChartGroupLine {
	line?: XlsChartLine;
}
export interface XlsChartUpDownBars {
	/** Space between the bars as a percentage of their width. */
	gap: number;
	up: XlsChartAreaFormat;
	down: XlsChartAreaFormat;
}

export interface XlsChartView3d {
	/** Degrees around the vertical axis. */
	rotation: number;
	/** Degrees above the horizontal, -90 to 90. */
	elevation: number;
	/** Strength of the perspective, 0 to 100; missing for right-angled axes. */
	perspective?: number;
	/** Height as a percentage of the width, thickness of a pie; missing when automatic. */
	height?: number;
	/** Depth as a percentage of the width. */
	depth: number;
	/** Space in front of and behind the series, as a percentage of their depth. */
	gapDepth: number;
	/** Columns and bars: series side by side rather than behind each other. */
	clustered?: boolean;
}

export interface XlsChartSplit {
	by: 'auto' | 'position' | 'value' | 'percent' | 'custom';
	/** Number of last points, or the value or percentage below which points go to the second plot. */
	amount?: number;
	/** Points in the second plot when chosen one by one. */
	points?: number[];
}

export const TRENDLINES: readonly XlsTrendlineType[] = [
	'polynomial',
	'exponential',
	'logarithmic',
	'power',
	'movingAverage',
];
export const ERROR_TYPES: readonly (XlsErrorBarType | undefined)[] = [
	undefined,
	'percent',
	'fixed',
	'standardDeviation',
	'custom',
	'standardError',
];
export const LABEL_POSITIONS: readonly XlsLabelPosition[] = [
	'auto',
	'outsideEnd',
	'insideEnd',
	'center',
	'insideBase',
	'above',
	'below',
	'left',
	'right',
	'bestFit',
	'custom',
];
export const SPLITS: readonly XlsChartSplit['by'][] = ['position', 'value', 'percent', 'custom'];

/** Font of a `Text` or axis, whose record counts fonts from 1. */
export function readFont(list: readonly ChartNode[] | undefined, context: ChartContext, rgb?: string): XlsChartFont | undefined {
	const font = context.fonts[field(find(list, CH.fontX), 0) - 1];
	if (!font) return undefined;
	const { name, size, bold, italic, color } = font;
	const nearest = rgb ?? (color.auto ? undefined : color.rgb);
	const own = nearest && (exactTextColor(list, nearest, context.theme) ?? nearest);
	return { name, size, bold, italic, ...(own ? { rgb: own } : {}) };
}
export function textFont(item: ChartNode | undefined, context: ChartContext): XlsChartFont | undefined {
	const data = item?.rec.data;
	if (!item || !data || data.length < 26) return undefined;
	const rgb = data[24]! & 1 ? undefined : hexAt(data, 4);
	const font = readFont(item.children, context, rgb);
	const effects = readTextEffects(item.children, context.theme);
	return font && effects ? { ...font, effects } : font;
}
const hexAt = (data: Uint8Array, at: number): string =>
	[0, 1, 2].map((i) => (data[at + i] ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase();

export function readTrendline(item: ChartNode, context: ChartContext): XlsChartTrendline | undefined {
	const data = find(item.children, CH.trendLine)?.rec.data;
	if (!data || data.length < 28) return undefined;
	const view = viewOf(data);
	const order = data[1]!;
	const type = data[0] === 0 && order < 2 ? 'linear' : TRENDLINES[data[0]!];
	if (!type) return undefined;
	const name = readText(item, context)?.text;
	const line = readLine(find(item.children, CH.dataFormat)?.children, context.theme);
	return {
		type,
		...(type === 'polynomial' ? { order } : {}),
		...(type === 'movingAverage' ? { period: order } : {}),
		// The upper bytes FFFF mark a missing number.
		...(view.getUint16(8, true) === 0xffff ? {} : { intercept: view.getFloat64(2, true) }),
		forward: view.getFloat64(12, true),
		backward: view.getFloat64(20, true),
		showEquation: data[10] !== 0,
		showRSquared: data[11] !== 0,
		...(name === undefined ? {} : { name }),
		...(line ? { line } : {}),
	};
}

export const errorDirection = (item: ChartNode): number =>
	find(item.children, CH.errorBars)?.rec.data[0] ?? 0;

/** Error bars along one axis; the bars in the plus and minus direction are stored apart. */
export function readErrorBars(
	plus: ChartNode | undefined,
	minus: ChartNode | undefined,
	context: ChartContext,
	points: (item: ChartNode) => XlsChartData['cache'],
): XlsChartErrorBars | undefined {
	const item = plus ?? minus;
	const data = find(item?.children, CH.errorBars)?.rec.data;
	const type = data && data.length >= 14 ? ERROR_TYPES[data[1]!] : undefined;
	if (!item || !data || !type) return undefined;
	const custom = (entry: ChartNode | undefined): XlsChartData | undefined => {
		if (!entry || type !== 'custom') return undefined;
		// Lengths along the horizontal axis are stored where a series has its categories.
		const formula = formulaOf(referenceNode(entry, errorDirection(entry)! < 3 ? 2 : 1), context);
		return { ...(formula === undefined ? {} : { formula }), cache: points(entry) };
	};
	const line = readLine(find(item.children, CH.dataFormat)?.children, context.theme);
	const [up, down] = [custom(plus), custom(minus)];
	return {
		type,
		include: plus && minus ? 'both' : plus ? 'plus' : 'minus',
		...(type === 'custom' || type === 'standardError'
			? {}
			: { amount: viewOf(data).getFloat64(4, true) }),
		...(up ? { plus: up } : {}),
		...(down ? { minus: down } : {}),
		cap: data[2] !== 0,
		...(line ? { line } : {}),
	};
}

export type LabelContents = Pick<
	XlsChartLabels,
	'value' | 'category' | 'seriesName' | 'percentage' | 'bubbleSize'
>;

/** What a label shows, from its `Text` or the `AttachedLabel` of its series. */
export function labelContents(
	text: ChartNode | undefined,
	attached: ChartNode | undefined,
): LabelContents | undefined {
	if (!text) {
		const flags = field(attached, 0);
		if (!flags) return undefined;
		return {
			value: (flags & 0x01) !== 0,
			category: (flags & 0x14) !== 0,
			seriesName: (flags & 0x40) !== 0,
			percentage: (flags & 0x06) !== 0,
			bubbleSize: (flags & 0x20) !== 0,
		};
	}
	const contents = find(text.children, CH.dataLabelContents)?.rec.data;
	const flags = field(text, 24);
	if (contents && contents.length >= 16) {
		const bits = contents[12]!;
		return {
			value: (bits & 4) !== 0,
			category: (bits & 2) !== 0,
			seriesName: (bits & 1) !== 0,
			percentage: (bits & 8) !== 0,
			bubbleSize: (bits & 16) !== 0,
		};
	}
	return {
		value: (flags & 0x04) !== 0,
		category: (flags & 0x4800) !== 0,
		seriesName: false,
		percentage: (flags & 0x1800) !== 0,
		bubbleSize: (flags & 0x2000) !== 0,
	};
}

/** Labels of a series or point, from its `Text` or, without one, the flags at its formatting. */
export function readLabels(
	text: ChartNode | undefined,
	attached: ChartNode | undefined,
	context: ChartContext,
	point: boolean,
	pie = false,
): XlsChartLabels | undefined {
	const parts = labelContents(text, attached);
	if (!text) return parts && { ...parts, legendKey: false, position: 'auto' };
	const flags = field(text, 24);
	const hidden = (flags & 0x40) !== 0;
	if (hidden && !point) return undefined;
	const contents = find(text.children, CH.dataLabelContents)?.rec.data;
	const separator = contents && contents.length >= 16 ? shortText(contents, 14) : undefined;
	const label: XlsChartLabels = {
		...parts!,
		legendKey: (flags & 0x02) !== 0,
		...(separator ? { separator } : {}),
		position: LABEL_POSITIONS[field(text, 28) & 0x0f] ?? 'auto',
	};
	const source = referenceNode(text, 0);
	if (field(source, 2) & 1) {
		const id = field(source, 4);
		const numFmt = context.numberFormats.get(id) ?? XLS_BUILTIN_FORMATS[id];
		if (numFmt !== undefined) label.numFmt = numFmt;
	}
	const typed = flags & 0x10 ? undefined : readText(text, context);
	if (typed) label.text = typed;
	const font = textFont(text, context);
	if (font) label.font = font;
	if (hidden) label.hidden = true;
	const place = point ? textPlace(text, pie ? 'pie' : 'plotArea') : undefined;
	if (place) label.place = place;
	const shown = Object.values(parts!).includes(true);
	return shown || typed || hidden ? label : undefined;
}

/** `XLUnicodeStringMin2`: nothing follows a length of 0. */
function shortText(data: Uint8Array, at: number): string {
	const view = viewOf(data);
	const wide = (data[at + 2] ?? 0) & 1;
	const count = Math.min(view.getUint16(at, true), Math.max(0, data.length - at - 3) >> wide);
	let text = '';
	for (let i = 0; i < count; i++)
		text += String.fromCharCode(wide ? view.getUint16(at + 3 + i * 2, true) : data[at + 3 + i]!);
	return text;
}

export function readDataTable(body: readonly ChartNode[]): XlsChartDataTable | undefined {
	const item = find(body, CH.dataTable);
	if (!item) return undefined;
	const flags = field(item, 0);
	return {
		horizontalBorders: (flags & 1) !== 0,
		verticalBorders: (flags & 2) !== 0,
		outline: (flags & 4) !== 0,
		legendKeys: (flags & 8) !== 0,
	};
}

/** The `CrtLine` with its `LineFormat`: 0 drop, 1 high-low, 2 series, 3 leader lines. */
export function groupLine(group: ChartNode, id: number): { line: ChartNode | undefined } | undefined {
	const list = group.children ?? [];
	const at = list.findIndex((item) => item.rec.op === CH.chartLine && field(item, 0) === id);
	if (at < 0) return undefined;
	const next = list[at + 1];
	return { line: next?.rec.op === CH.lineFormat ? next : undefined };
}
export function readGroupLine(group: ChartNode, id: number, theme?: readonly string[]): XlsChartGroupLine | undefined {
	const found = groupLine(group, id);
	if (!found || (found.line && field(found.line, 4) === 5 && !(field(found.line, 8) & 1))) return undefined;
	const streams = findAll(group.children, CH.shapeProperties);
	const line = readLine(found.line ? [found.line, ...streams] : [], theme, id);
	return line ? { line } : {};
}

export function readUpDownBars(group: ChartNode, theme?: readonly string[]): XlsChartUpDownBars | undefined {
	const [up, down] = findAll(group.children, CH.dropBar);
	if (!up || !down) return undefined;
	return { gap: field(up, 0), up: areaFormat(up, theme), down: areaFormat(down, theme) };
}

/** `modern`: whether Excel 2007 or later wrote the chart. */
export function readView3d(group: ChartNode, bars: boolean, modern: boolean): XlsChartView3d | undefined {
	const item = find(group.children, CH.chart3d);
	const data = item?.rec.data;
	if (!item || !data || data.length < 14) return undefined;
	const flags = field(item, 12);
	const pie = !(flags & 0x10);
	const { automaticHeight, rightAnglesOff } = readViewExtension(group.children);
	const free = rightAnglesOff ?? (flags & 1) !== 0;
	const automatic = automaticHeight !== undefined || (!modern && (flags & 4) !== 0);
	return {
		rotation: field(item, 0),
		elevation: viewOf(data).getInt16(2, true),
		...(free ? { perspective: field(item, 4) } : {}),
		...(automatic && !pie ? {} : { height: field(item, 6) }),
		depth: field(item, 8),
		gapDepth: field(item, 10),
		...(bars ? { clustered: (flags & 2) !== 0 } : {}),
	};
}

export function readSplit(group: ChartNode): XlsChartSplit | undefined {
	const item = find(group.children, CH.barOfPie);
	const data = item?.rec.data;
	if (!item || !data || data.length < 20) return undefined;
	if (data[1]) return { by: 'auto' };
	const by = SPLITS[field(item, 2)];
	if (by === 'position') return { by, amount: field(item, 4) };
	if (by === 'percent') return { by, amount: field(item, 6) };
	if (by === 'value') return { by, amount: viewOf(data).getFloat64(12, true) };
	const custom = find(group.children, CH.barOfPieCustom)?.rec.data;
	return { by: 'custom', points: custom ? splitPoints(custom) : [] };
}

/** One bit per point, first point first after the padding; the last bit stands for "none". */
function splitPoints(data: Uint8Array): number[] {
	const bits = Math.min(data.length < 2 ? 0 : viewOf(data).getUint16(0, true), (data.length - 2) * 8);
	const size = 1 + Math.floor(bits / 8);
	const padding = size * 8 - bits;
	const out: number[] = [];
	for (let point = 0; point < bits - 1; point++) {
		const bit = padding + point;
		if ((data[2 + (bit >> 3)] ?? 0) & (0x80 >> (bit & 7))) out.push(point);
	}
	return out;
}
