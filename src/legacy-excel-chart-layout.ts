/**
 * Where the parts of a chart are. Excel stores the place of the plot area with
 * a chart and, on opening it, moves the shapes drawn in the chart by as much as
 * the plot area moved since. A chart that Excel never saw has no such place, so
 * its shapes would end up elsewhere; it gets the one Excel is expected to choose.
 *
 * @module legacy-excel-chart-layout
 */
import { CH } from './legacy-excel-chart-records.js';
import { rec, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

const OBJ = 0x005d;
/** Records Excel writes with every chart: default texts and the version of its chart features. */
const SEEN_BY_EXCEL = [0x1024, 0x089c];
const NUMBER = 0x0203;
const LABEL = 0x0204;
const SERIES_TEXT = 0x100d;
const PIE = 0x1019;
const BAR = 0x1017;
const PLACED = 0x001a;
/** A title that was removed. */
const DELETED = 0x40;
const UNITS = 4000;
/** Lengths in points, as measured in Excel 16 with its default font. */
const SIZE = { margin: 6.5, letter: 5.6, tick: 10, row: 22.5, half: 8, title: 29.5, axisTitle: 18, legendRow: 19, legendKey: 18 };
const LEGEND = { bottom: 0, corner: 1, top: 2, right: 3, left: 4 };

/** Records of a chart with a place for its plot area, if it has shapes that depend on one. */
export function settleLayout(records: readonly XlsRec[], width: number, height: number): XlsRec[] {
	const out = [...records];
	const at = (op: number): number => out.findIndex((record) => record.op === op);
	const parent = at(CH.axisParent);
	const properties = at(CH.sheetProperties);
	const position = out.findIndex((record, i) => i > parent && record.op === CH.position);
	const unseen = !out.some((record) => SEEN_BY_EXCEL.includes(record.op));
	if (!unseen || !out.some((record) => record.op === OBJ) || parent < 0 || properties < 0 || position < 0) return out;
	if (out[parent]!.data.length < 18 || out[properties]!.data.length < 2 || out[position]!.data.length < 20) return out;

	let names = 0;
	let numbers = 1;
	let texts = 1;
	const titles = new Set<number>();
	let shown = false;
	for (const { op, data } of out) {
		if (op === SERIES_TEXT && data.length > 2) names = Math.max(names, data[2]!);
		else if (op === NUMBER && data.length >= 14) numbers = Math.max(numbers, String(Math.round(viewOf(data).getFloat64(6, true))).length);
		else if (op === LABEL && data.length >= 8) texts = Math.max(texts, viewOf(data).getUint16(6, true));
		else if (op === CH.text && data.length >= 26) shown = !(data[24]! & DELETED);
		else if (op === CH.objectLink && data.length >= 2 && shown) titles.add(viewOf(data).getUint16(0, true));
	}
	const sideways = ((out[at(BAR)]?.data[4] ?? 0) & 1) !== 0;
	const legend = out[at(CH.legend)]?.data[16];
	const outer = { left: SIZE.margin, top: SIZE.margin, right: width - SIZE.margin, bottom: height - SIZE.margin };
	const [below, beside] = sideways ? [2, 3] : [3, 2];
	if (titles.has(below)) outer.bottom -= SIZE.axisTitle;
	if (titles.has(beside)) outer.left += SIZE.axisTitle;
	const key = SIZE.legendKey + SIZE.letter * (names || 'Series1'.length);
	if (legend === LEGEND.right || legend === LEGEND.corner) outer.right -= key;
	if (legend === LEGEND.left) outer.left += key;
	if (legend === LEGEND.top) outer.top += SIZE.legendRow;
	if (legend === LEGEND.bottom) outer.bottom -= SIZE.legendRow;
	const inner = { ...outer };
	// Excel itself moves the plot area down when it would be under the title.
	if (titles.has(1)) inner.top += SIZE.title;
	if (at(PIE) >= 0) {
		const side = Math.min(inner.right - inner.left, inner.bottom - inner.top);
		inner.left = (inner.left + inner.right - side) / 2;
		inner.right = inner.left + side;
		inner.top = (inner.top + inner.bottom - side) / 2;
		inner.bottom = inner.top + side;
	} else {
		// Labels of the axes; those of small values have decimals, as in 4.5.
		inner.left += SIZE.tick + SIZE.letter * Math.min(sideways ? texts : numbers === 1 ? 2.3 : numbers, 20);
		if (!sideways) inner.top += SIZE.half;
		inner.bottom -= SIZE.row;
	}
	const place = (box: typeof outer, record: XlsRec, start: number): XlsRec => {
		const data = record.data.slice();
		const view = viewOf(data);
		const part = (value: number, size: number): number => Math.min(UNITS, Math.max(0, Math.round((value / size) * UNITS)));
		const [x, y] = [part(box.left, width), part(box.top, height)];
		const values = [x, y, Math.max(1, part(box.right, width) - x), Math.max(1, part(box.bottom, height) - y)];
		values.forEach((value, i) => view.setInt32(start + i * 4, value, true));
		return rec(record.op, data);
	};
	out[parent] = place(inner, out[parent]!, 2);
	out[position] = place(outer, out[position]!, 4);
	const flags = out[properties]!.data.slice();
	flags[0]! |= PLACED;
	out[properties] = rec(CH.sheetProperties, flags);
	return out;
}
