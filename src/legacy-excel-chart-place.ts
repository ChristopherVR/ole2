/**
 * Where the parts of a chart were put by hand. Excel 2007 and later keep it in
 * `CrtLayout12` records, older versions and Graph in `Pos` records.
 *
 * @module legacy-excel-chart-place
 */

import { CH, field, find, type ChartNode } from './legacy-excel-chart-records.js';
import { viewOf } from './legacy-excel-stream-model.js';

export interface XlsChartPlace {
	/** `chart`: from the top left corner of the chart. `automatic`: from the place the program chooses. */
	from: 'chart' | 'automatic';
	/**
	 * Fractions of the width and height of the chart. For a label of a pie with
	 * `of: 'pie'`, `x` is a clockwise angle in degrees and `y` a fraction of the radius.
	 */
	x: number;
	y: number;
	width?: number;
	height?: number;
	/** What the fractions are of, when it is not the chart. */
	of?: 'plotArea' | 'pie';
}
export interface XlsPlotAreaPlace extends XlsChartPlace {
	/** Whether the place is that of the plot area without the labels of its axes. */
	inner: boolean;
}

const UNITS = 4000;
const AXIS_UNITS = 1000;
/** `CrtLayout12Mode`: 1 counts from the automatic place, or states a size; 2 names an edge. */
const OFFSET = 1;
const EDGE = 2;
/** Excel 16 takes the place for a chosen one only when both bits are set. */
const MANUAL_PLOT = 0x18;
/** Position of a label that was moved. */
const CUSTOM = 10;

/** Modes and numbers of a layout record; undefined when it leaves everything to the program. */
function readLayout(data: Uint8Array | undefined, modes: number): XlsChartPlace | undefined {
	if (!data || data.length < modes + 40) return undefined;
	const view = viewOf(data);
	const [across, down, wide, high] = [0, 2, 4, 6].map((at) => view.getUint16(modes + at, true)) as [number, number, number, number];
	const [x, y, width, height] = [8, 16, 24, 32].map((at) => view.getFloat64(modes + at, true)) as [number, number, number, number];
	if (![x, y, width, height].every((value) => Number.isFinite(value) && Math.abs(value) <= 10) || across > EDGE || down > EDGE || (!across && !down)) return undefined;
	const size = (mode: number, value: number, start: number): number | undefined => (mode === OFFSET ? value : mode === EDGE ? value - start : undefined);
	const [w, h] = [size(wide, width, x), size(high, height, y)];
	return { from: across === EDGE || down === EDGE ? 'chart' : 'automatic', x: across ? x : 0, y: down ? y : 0, ...(w !== undefined && w > 0 && h !== undefined && h > 0 ? { width: w, height: h } : {}) };
}
const positionOf = (item: ChartNode | undefined): number[] | undefined => {
	const data = find(item?.children, CH.position)?.rec.data;
	if (!data || data.length < 20) return undefined;
	const view = viewOf(data);
	return [4, 8, 12, 16].map((at) => view.getInt16(at, true));
};

/** Place of a title or label; `kind` tells what an old file measures it by. */
export function textPlace(item: ChartNode | undefined, kind: 'chart' | 'plotArea' | 'pie'): XlsChartPlace | undefined {
	const layout = find(item?.children, CH.layout)?.rec.data;
	const [x = 0, y = 0] = positionOf(item) ?? [];
	// A program that knows only the older record leaves a wrong checksum behind.
	const custom = item ? Number((field(item, 28) & 0x0f) === CUSTOM) : 0;
	if (layout && layout.length >= 16 && viewOf(layout).getInt32(12, true) === (x ^ y ^ custom)) return readLayout(layout, 18);
	if (!x && !y) return undefined;
	if (kind === 'chart') return { from: 'automatic', x: x / UNITS, y: y / UNITS };
	return { from: 'automatic', x: kind === 'pie' ? x : x / AXIS_UNITS, y: y / AXIS_UNITS, of: kind };
}
/** Place of a legend that stands on none of the sides. */
export function legendPlace(item: ChartNode): XlsChartPlace | undefined {
	const layout = find(item.children, CH.layout)?.rec.data;
	if (layout) return readLayout(layout, 18);
	const position = positionOf(item);
	if (!position || (item.rec.data[16] ?? 7) !== 7) return undefined;
	return { from: 'chart', x: position[0]! / UNITS, y: position[1]! / UNITS };
}
export function plotAreaPlace(body: readonly ChartNode[]): XlsPlotAreaPlace | undefined {
	const layout = find(body, CH.plotLayout)?.rec.data;
	if (layout && layout.length >= 66) {
		const place = readLayout(layout, 26);
		return place?.width ? { ...place, inner: (layout[16]! & 1) !== 0 } : undefined;
	}
	const parent = find(body, CH.axisParent);
	const data = parent?.rec.data;
	const properties = find(body, CH.sheetProperties);
	if (layout || !data || data.length < 18 || !properties || (field(properties, 0) & MANUAL_PLOT) !== MANUAL_PLOT) return undefined;
	const view = viewOf(data);
	const [x, y, width, height] = [2, 6, 10, 14].map((at) => view.getInt32(at, true) / UNITS) as [number, number, number, number];
	return width > 0 && height > 0 && width <= 1 && height <= 1 ? { from: 'chart', x, y, width, height, inner: true } : undefined;
}
