/**
 * Where the parts of a chart are. Excel stores the place of the plot area with
 * a chart and, on opening it, moves the shapes drawn in the chart by as much as
 * the plot area moved since. A chart that Excel never saw has no such place, so
 * its shapes would end up elsewhere; it gets the one Excel is expected to choose.
 *
 * @module legacy-excel-chart-layout
 */
import { EmfCanvas } from './chart-picture/emf-canvas.js';
import { paintChart, type ChartBoxes } from './chart-picture/paint-chart.js';
import { readChart, type XlsChart, type XlsChartData } from './legacy-excel-chart-read.js';
import { CH } from './legacy-excel-chart-records.js';
import { formatValue } from './legacy-excel-calc-format.js';
import { rec, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { parseGlobals } from './legacy-excel-workbook-globals.js';
import type { XlsRecord } from './legacy-excel-workbook-records.js';

const OBJ = 0x005d;
/** Records Excel writes with every chart: default texts and the version of its chart features. */
const SEEN_BY_EXCEL = [0x1024, 0x089c];
const UNITS = 4000;
/** Excel counts from this far inside the chart, in points. */
const INSET = 4;
/**
 * Excel counts shapes in a 3-D chart from the room for its labels on: how far that is inside of what title and legend leave.
 * Not resolved for 96 dpi, where the left edge of the one chart that was measured was 4.4 points further out.
 */
const SOLID = { left: 6.2, right: 14, title: 1.7, top: 5.8, bottom: 16 };
const BUDGET = { points: 65536, work: 65536 };

const CONTINUE = 0x003c;
function joined(records: readonly XlsRec[]): XlsRecord[] {
	const out: XlsRecord[] = [];
	for (const { op, data } of records) {
		if (op === CONTINUE && out.length) out[out.length - 1]!.continues.push(data);
		else out.push({ opcode: op, offset: 0, data, continues: [] });
	}
	return out;
}

/** The plot area as Excel lays it out, from the values stored with the chart. */
function measure(records: readonly XlsRec[], globals: readonly XlsRec[], width: number, height: number, sheet: boolean, dpi: number): (ChartBoxes & { chart: XlsChart }) | undefined {
	try {
		const { context, numberFormats, palette, fonts, theme } = parseGlobals(joined(globals));
		const read = readChart(records, { formulas: context, numberFormats, palette, fonts, ...(theme ? { theme } : {}), budget: { ...BUDGET } });
		if (!read) return undefined;
		const chart: XlsChart = { ...read, id: 0, hidden: false, grouped: false };
		const format = (value: number | string, code: string | undefined): string => {
			try {
				return formatValue(value, code ?? 'General', false);
			} catch {
				return String(value);
			}
		};
		const source = { chart, sheet, dpi, palette, values: (data: XlsChartData | undefined) => data?.cache ?? [], format, formatOf: () => undefined };
		return { ...paintChart(new EmfCanvas(width, height), source, width, height), chart };
	} catch {
		return undefined;
	}
}

interface Edges {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

/** Where Excel puts the plot area of a chart that it lays out for the first time: without its labels, but with them in 3-D charts. */
function naturalPlot({ inner: { x, y, w, h }, outer, chart }: ChartBoxes & { chart: XlsChart }): Edges {
	const box = { left: x - INSET, top: y - INSET, right: x + w - INSET, bottom: y + h - INSET };
	const { category, value } = chart.axes;
	const [group] = chart.groups;
	if (!group?.view3d || !category || !value) return box;
	const upright = group.type === 'bar' ? category : value;
	return { left: outer.x + SOLID.left + (upright.title ? SOLID.title : 0), top: outer.y + SOLID.top, right: outer.x + outer.w - SOLID.right, bottom: outer.y + outer.h - SOLID.bottom };
}

/** A plot area without a size was never laid out, as in charts of Excel 4 and earlier. */
const isEmpty = ({ data }: XlsRec): boolean => data.length >= 18 && data.subarray(10, 18).every((value) => value === 0);

/** Records of a chart with a place for its plot area on a screen of `dpi`, if it has shapes that depend on one. */
export function settleLayout(records: readonly XlsRec[], globals: readonly XlsRec[], width: number, height: number, border: number, sheet: boolean, dpi = 96): XlsRec[] {
	const out = [...records];
	const at = (op: number): number => out.findIndex((record) => record.op === op);
	const parent = at(CH.axisParent);
	const position = out.findIndex((record, i) => i > parent && record.op === CH.position);
	const unseen = !out.some((record) => SEEN_BY_EXCEL.includes(record.op)) || (parent >= 0 && isEmpty(out[parent]!));
	if (!unseen || !out.some((record) => record.op === OBJ) || parent < 0 || position < 0) return out;
	if (out[parent]!.data.length < 18 || out[position]!.data.length < 20) return out;
	const found = measure(records, globals, width, height, sheet, dpi);
	const natural = found && naturalPlot(found);
	if (!natural) return out;
	const place = (record: XlsRec, start: number): XlsRec => {
		const data = record.data.slice();
		const view = viewOf(data);
		const part = (value: number, size: number): number => Math.min(UNITS, Math.max(0, Math.round((value / Math.max(1, size - border)) * UNITS)));
		const [x, y] = [part(natural.left, width), part(natural.top, height)];
		const values = [x, y, Math.max(1, part(natural.right, width) - x), Math.max(1, part(natural.bottom, height) - y)];
		values.forEach((value, i) => view.setInt32(start + i * 4, value, true));
		return rec(record.op, data);
	};
	out[parent] = place(out[parent]!, 2);
	out[position] = place(out[position]!, 4);
	return out;
}
