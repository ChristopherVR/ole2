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
 * A chart Excel never saw is laid out by the rules of older versions, which
 * leave more room than those of `chart-picture`. In points, as measured in
 * Excel 16 over 60 charts of our own.
 */
const OLD = {
	left: 4.1, besideLegend: 1.7, titledLeft: 2, top: 7.6, under: 3.7, lying: -0.4, right: 1.5, free: -1, scatter: 17, bottom: -11, legendBelow: 4, titledBelow: 1.8,
};
/** What a title takes more: a share of the height, less this. */
const TITLE = { share: 0.04, less: 1.2 };
/** Share of the room that a pie takes. */
const PIE = 0.873;
/** Room around a radar chart, with that of a letter of its category names. */
const RADAR = { above: 58, beside: 31, letter: 5.1 };
/** A 3-D chart is placed with its labels. */
const SOLID = { left: 6.2, title: 1.7, top: -9.6, bottom: 19.7 };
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
function measure(records: readonly XlsRec[], globals: readonly XlsRec[], width: number, height: number, sheet: boolean): (ChartBoxes & { chart: XlsChart }) | undefined {
	try {
		const { context, numberFormats, palette, fonts } = parseGlobals(joined(globals));
		const read = readChart(records, { formulas: context, numberFormats, palette, fonts, budget: { ...BUDGET } });
		if (!read) return undefined;
		const chart: XlsChart = { ...read, id: 0, hidden: false, grouped: false };
		const format = (value: number | string, code: string | undefined): string => {
			try {
				return formatValue(value, code ?? 'General', false);
			} catch {
				return String(value);
			}
		};
		const source = { chart, sheet, palette, values: (data: XlsChartData | undefined) => data?.cache ?? [], format, formatOf: () => undefined };
		const painted = paintChart(new EmfCanvas(width, height), source, width, height);
		if (!chart.groups[0]?.view3d || !chart.axes.category) return { ...painted, chart };
		// Labels take as much room around a 3-D chart as around a flat one.
		const flat: XlsChart = { ...chart, groups: chart.groups.map(({ view3d: _view, ...group }) => ({ ...group, type: group.type === 'surface' ? 'column' : group.type })) };
		const { inner } = paintChart(new EmfCanvas(width, height), { ...source, chart: flat }, width, height);
		return { inner: { ...inner, w: painted.outer.x + painted.outer.w - inner.x }, outer: painted.outer, chart };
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
function naturalPlot({ inner, outer, chart }: ChartBoxes & { chart: XlsChart }, height: number): Edges {
	const edges = ({ x, y, w, h }: ChartBoxes['inner']): Edges => ({ left: x - INSET, top: y - INSET, right: x + w - INSET, bottom: y + h - INSET });
	const box = edges(inner);
	const side = chart.legend?.side ?? chart.legend?.position;
	const title = chart.title || chart.automaticTitle ? TITLE.share * height - TITLE.less : 0;
	const below = side === 'bottom' ? OLD.legendBelow : 0;
	const { category, value } = chart.axes;
	const { type, view3d } = chart.groups[0]!;
	if (type === 'radar' || !category || !value) {
		const room = edges(outer);
		const [wide, high] = [room.right - room.left, room.bottom + below - room.top - title];
		const names = Math.max(0, ...(chart.series[0]?.categories?.cache ?? []).map((name) => String(name ?? '').length));
		// A tilted pie is lower than wide.
		const squash = view3d ? inner.h / Math.max(1, inner.w) : 1;
		const size = Math.max(1, type === 'radar' ? Math.min(wide - RADAR.beside - RADAR.letter * 2 * names, high - RADAR.above) : Math.min(wide, high / squash) * PIE);
		const [x, y] = [(room.left + room.right) / 2, (room.top + title + room.bottom + below) / 2];
		return { left: x - size / 2, top: y - (size * squash) / 2, right: x + size / 2, bottom: y + (size * squash) / 2 };
	}
	const flat = type === 'bar';
	const [upright, level] = flat ? [category, value] : [value, category];
	const natural = {
		left: box.left + (upright.title ? OLD.titledLeft : side === 'left' ? OLD.besideLegend : OLD.left),
		top: box.top + title + (side === 'top' || side === 'corner' ? OLD.under : flat ? OLD.lying : OLD.top),
		right: box.right + (side === 'right' || side === 'corner' ? OLD.right : OLD.free) + (type === 'scatter' ? OLD.scatter : 0),
		bottom: box.bottom + OLD.bottom + below + (level.title ? OLD.titledBelow : 0),
	};
	if (!view3d) return natural;
	return { left: outer.x - 11 + SOLID.left + (upright.title ? SOLID.title : 0), top: natural.top + SOLID.top, right: natural.right, bottom: natural.bottom + SOLID.bottom };
}

/** Records of a chart with a place for its plot area, if it has shapes that depend on one. */
export function settleLayout(records: readonly XlsRec[], globals: readonly XlsRec[], width: number, height: number, border: number, sheet: boolean): XlsRec[] {
	const out = [...records];
	const at = (op: number): number => out.findIndex((record) => record.op === op);
	const parent = at(CH.axisParent);
	const position = out.findIndex((record, i) => i > parent && record.op === CH.position);
	const unseen = !out.some((record) => SEEN_BY_EXCEL.includes(record.op));
	if (!unseen || !out.some((record) => record.op === OBJ) || parent < 0 || position < 0) return out;
	if (out[parent]!.data.length < 18 || out[position]!.data.length < 20) return out;
	const found = measure(records, globals, width, height, sheet);
	const natural = found && naturalPlot(found, height);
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
