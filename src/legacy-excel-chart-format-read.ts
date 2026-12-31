/**
 * Formatting, texts and data references of chart elements, and their types.
 *
 * @module legacy-excel-chart-format-read
 */
import { fillDetails, type XlsChartFillDetails } from './legacy-excel-chart-fill.js';
import { exactLine, hasEffectsOnly, fillTransparency, lineTransparency, readEffects, type XlsChartEffects } from './legacy-excel-chart-effects.js';
import { readLineXml } from './legacy-excel-chart-line-xml.js';
import type { XlsChartErrorBars, XlsChartLabels, XlsChartTrendline } from './legacy-excel-chart-parts-read.js';
import { CH, field, find, findAll, nodeData, readSeriesText, type ChartNode } from './legacy-excel-chart-records.js';
import { viewOf } from './legacy-excel-stream-model.js';
import { decodeFormulaBounded, type PtgContext } from './legacy-excel-workbook-ptg.js';
import type { XlsCellValue, XlsFont } from './legacy-excel-workbook-types.js';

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

/** Details are missing where the file keeps them in a form that is not read. */
export interface XlsChartFill extends XlsChartFillDetails {
	type: 'none' | 'solid' | 'gradient' | 'pattern' | 'picture';
	/** `RRGGBB` */
	rgb?: string;
	/** 0 (solid) to 1, for plain colours; missing when 0. */
	transparency?: number;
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
	/** Points, where Excel draws another width than the weight stands for. */
	width?: number;
	/** Name of a dash in DrawingML, such as `sysDash`, where Excel 2007 or later wrote one. `style` is the nearest older one. */
	dash?: string;
	/** 0 (solid) to 1; missing when 0. */
	transparency?: number;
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

/** `ToMax`: cut off where the shape of the largest value would be as thin. */
export type XlsBarShape = 'box' | 'cylinder' | 'cone' | 'pyramid' | 'coneToMax' | 'pyramidToMax';
export const BAR_SHAPES: readonly XlsBarShape[] = ['box', 'cylinder', 'pyramid', 'cone', 'pyramidToMax', 'coneToMax'];

export interface XlsChartPoint {
	/** Position in the series, from 0. */
	index: number;
	fill?: XlsChartFill;
	line?: XlsChartLine;
	marker?: XlsChartMarker;
	explosion?: number;
	labels?: XlsChartLabels;
	/** Shadows and the like of Excel 2007 and later. */
	effects?: XlsChartEffects;
	/** Those of markers. */
	markerEffects?: XlsChartEffects;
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
	/** Shadows and the like of Excel 2007 and later. */
	effects?: XlsChartEffects;
	/** Those of markers. */
	markerEffects?: XlsChartEffects;
	smooth: boolean;
	/** Distance of pie slices from the centre, as a percentage. */
	explosion?: number;
	/** Shape of 3-D columns and bars. */
	shape?: XlsBarShape;
	/** Whether bubbles look like balls. */
	bubble3d?: boolean;
	labels?: XlsChartLabels;
	trendlines?: XlsChartTrendline[];
	/** Error bars along the value axis, and along the horizontal axis of a scatter or bubble chart. */
	errorBars?: { y?: XlsChartErrorBars; x?: XlsChartErrorBars };
	/** Points with formatting or labels of their own, such as the slices of a pie. */
	points?: XlsChartPoint[];
}

export interface XlsChartAreaFormat {
	fill?: XlsChartFill;
	line?: XlsChartLine;
	/** There is a border of automatic look, which Excel draws thin and black. */
	automaticLine?: true;
	/** Shadows and the like of Excel 2007 and later. */
	effects?: XlsChartEffects;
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
export interface ChartContext {
	formulas: PtgContext;
	numberFormats: ReadonlyMap<number, string>;
	palette: readonly string[];
	/** Colours of the workbook's theme, in the order of its scheme. */
	theme?: readonly string[];
	fonts: readonly XlsFont[];
	/** Cached points that may still be read from the file; a tiny file can claim very many. */
	budget: { points: number; work: number };
}

const rgbAt = (data: Uint8Array, at: number): string =>
	[0, 1, 2].map((i) => (data[at + i] ?? 0).toString(16).padStart(2, '0')).join('').toUpperCase();

/** The fill of an element, with the transparency that newer files keep apart from it. */
export function readFill(list: readonly ChartNode[] | undefined, context = 0): XlsChartFill | undefined {
	const fill = readPlainFill(list);
	if (fill?.type !== 'solid' && fill?.type !== 'gradient') return fill;
	const { all, stops } = fillTransparency(list, fill.rgb, context);
	const { gradient } = fill;
	if (gradient && stops?.length === gradient.stops.length)
		return { ...fill, gradient: { ...gradient, stops: gradient.stops.map((stop, i) => ({ ...stop, ...(stops[i] ? { transparency: stops[i]! } : {}) })) } };
	return all && fill.type === 'solid' ? { ...fill, transparency: all } : fill;
}
function readPlainFill(list: readonly ChartNode[] | undefined): XlsChartFill | undefined {
	const area = find(list, CH.areaFormat);
	if (!area || area.rec.data.length < 16 || field(area, 10) & 1) return undefined;
	const pattern = field(area, 8);
	if (pattern === 0) return { type: 'none' };
	const gel = find(list, CH.gelFrame);
	const bytes = gel && nodeData(gel);
	const properties = bytes && fillProperties(bytes);
	if (properties) {
		const { type: kind, color } = properties;
		const more = kind ? fillDetails(bytes, kind) : {};
		const rgb = color ?? rgbAt(area.rec.data, 0);
		// msofillSolid, msofillPattern, msofillTexture, msofillPicture, then the shaded kinds.
		if (kind === 1) return { type: 'pattern', rgb, ...more };
		if (kind === 2 || kind === 3) return { type: 'picture', ...more };
		if (kind >= 4) return { type: 'gradient', rgb, ...more };
		if (color !== undefined) return { type: 'solid', rgb: color };
	}
	return { type: pattern === 1 ? 'solid' : 'pattern', rgb: rgbAt(area.rec.data, 0) };
}

/** Fill type and plain colour of the property table in a `GelFrame`. */
export function fillProperties(data: Uint8Array): { type: number; color?: string } | undefined {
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

/** Points: how wide Excel draws automatic lines, which it files as thick ones. */
export const AUTOMATIC_WIDTH = 2.25;
/** Widths in points that the weights stand for. */
const WEIGHT_WIDTHS: Readonly<Record<XlsChartLineWeight, number>> = { hairline: 0.25, thin: 0.75, medium: 2, thick: 3 };
/** Colour of a series with the automatic format of Excel 2007 and later: its properties are there, but empty. */
export function themeColor(list: readonly ChartNode[] | undefined): string | undefined {
	const streams = findAll(list, CH.shapeProperties);
	const gel = find(list, CH.gelFrame);
	if (!gel || !streams.length || streams.some(({ rec: { data } }) => data.length < 24 || viewOf(data).getUint32(20, true) !== 0) && !hasEffectsOnly(list)) return undefined;
	const { type, color } = fillProperties(nodeData(gel)) ?? {};
	return type === 0 ? color : undefined;
}

export function readLine(list: readonly ChartNode[] | undefined, theme?: readonly string[], context = 0): XlsChartLine | undefined {
	const item = find(list, CH.lineFormat);
	const data = item?.rec.data;
	if (!item || !data || data.length < 12 || field(item, 8) & 1) return undefined;
	const style = LINE_STYLES[field(item, 4)] ?? 'solid';
	const weight = LINE_WEIGHTS[(field(item, 6) + 1) & 0xffff] ?? 'thin';
	if (style === 'none') return { style, weight };
	const nearest = rgbAt(data, 0);
	const exact = exactLine(list, nearest, theme, context);
	const rgb = readLineXml(list, context) ?? exact.rgb ?? nearest;
	const transparency = lineTransparency(list, rgb, context);
	return { style, weight, rgb, ...(exact.width && Math.abs(exact.width - WEIGHT_WIDTHS[weight]) > 0.01 ? { width: exact.width } : {}), ...(exact.dash ? { dash: exact.dash } : {}), ...(transparency ? { transparency } : {}) };
}

export function readMarker(item: ChartNode | undefined): XlsChartMarker | undefined {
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

export const areaFormat = (frame: ChartNode | undefined, theme?: readonly string[]): XlsChartAreaFormat => {
	const fill = readFill(frame?.children);
	const line = readLine(frame?.children, theme);
	const automatic = !line && !!find(frame?.children, CH.lineFormat);
	const effects = readEffects(frame?.children, theme);
	return { ...(fill ? { fill } : {}), ...(line ? { line } : {}), ...(automatic ? { automaticLine: true } : {}), ...(effects ? { effects } : {}) };
};

/** `BRAI` of one part of a series or label: 0 name, 1 values, 2 categories, 3 bubble sizes. */
export const referenceNode = (item: ChartNode, id: number): ChartNode | undefined =>
	findAll(item.children, CH.reference).find((entry) => entry.rec.data[0] === id);

export function formulaOf(item: ChartNode | undefined, context: ChartContext): string | undefined {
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

export function readText(item: ChartNode, context: ChartContext): XlsChartText | undefined {
	const list = item.children ?? [];
	const reference = referenceNode(item, 0);
	const at = reference ? list.indexOf(reference) : -1;
	const next = at < 0 ? undefined : list[at + 1];
	const text = readSeriesText(next?.rec.op === CH.seriesText ? next : undefined);
	const formula = formulaOf(reference, context);
	if (text === undefined && formula === undefined) return undefined;
	return { text: text ?? '', ...(formula === undefined ? {} : { formula }) };
}

export function pointList(points: ReadonlyMap<number, XlsCellValue>, { budget }: ChartContext): XlsCellValue[] {
	let length = 0;
	for (const index of points.keys()) length = Math.max(length, index + 1);
	if (length > budget.points) return [];
	budget.points -= length;
	return Array.from({ length }, (_, i) => points.get(i) ?? null);
}
