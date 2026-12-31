/**
 * The drawing inside a chart: finds the records of a chart, on a worksheet or
 * as a sheet, and puts changed ones back.
 *
 * @module legacy-excel-chart-grid
 */
import { readAnchor, SheetGrid, writeAnchor } from './legacy-excel-anchor.js';
import { settleLayout } from './legacy-excel-chart-layout.js';
import { ChartGrid, type ShapeGrid } from './legacy-excel-chart-space.js';
import { XlsDrawing } from './legacy-excel-drawing.js';
import { chartSubstream, isChart } from './legacy-excel-object-read.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { refuse, viewOf, type XlsRec, type XlsStreamModel } from './legacy-excel-stream-model.js';

export { ChartGrid, type ShapeGrid } from './legacy-excel-chart-space.js';

/** Where the shapes of an edit are: a worksheet, or the chart `chart` of a tab (0 for a chart sheet). */
export type ShapeTarget = number | { tab: number; chart: number };

/** What the border Excel leaves free takes off the size of a chart, in points. */
const BORDER = { object: 6, sheet: 7.5 };
/**
 * Where the points of a chart sheet start: Excel 16 stores a drawing at 0, 0 of
 * the chart this far from the corner, but not a control, and none on a worksheet.
 */
const SHEET_ORIGIN = 4;
const CHART = 0x1002;
const CHART_SHEET = 0x20;

const onCells = (grid: SheetGrid): ShapeGrid => ({
	bounds: (anchor) => grid.bounds(anchor),
	locate: (bounds, placement) => grid.locate(bounds, placement),
	place: (input, current, natural) => grid.place(input, current, natural),
	read: readAnchor,
	write: writeAnchor,
});
export const sheetGrid = (globals: readonly XlsRec[], records: readonly XlsRec[], dpi = 96): ShapeGrid => onCells(new SheetGrid(globals, records, dpi));

/** The records of one chart, with the way to put changed ones back. */
export interface OpenChart {
	records: XlsRec[];
	grid: ChartGrid;
	/** Replace the records of the chart in its sheet. */
	commit(records: readonly XlsRec[]): void;
}

/** Size the CHART record states, in points. */
function statedSize(records: readonly XlsRec[]): { width: number; height: number } {
	const data = records.find((record) => record.op === CHART)?.data;
	if (!data || data.length < 16) refuse('malformed-records');
	const view = viewOf(data);
	return { width: view.getInt32(8, true) / 65536, height: view.getInt32(12, true) / 65536 };
}
const inside = ({ width, height }: { width: number; height: number }, border: number, origin = 0): ChartGrid =>
	new ChartGrid(Math.max(1, width - border), Math.max(1, height - border), origin);

/** Open the chart `id` of a tab; 0 is that of a chart sheet. */
export function openChart(stream: XlsStreamModel, tab: number, id: number, dpi = 96): OpenChart {
	const bound = stream.globals.filter((record) => record.op === 0x0085)[tab];
	const sheet = (bound && stream.bounds.get(bound)) ?? refuse('sheet-not-found');
	if (sheet.kind === CHART_SHEET)
		return {
			records: [...sheet.records],
			grid: chartGrid(sheet.records),
			commit: (records) => {
				const { width, height } = statedSize(records);
				sheet.records = settleLayout(records, stream.globals, width, height, BORDER.sheet, true, dpi);
			},
		};
	const drawing = new XlsDrawing(sheet.records);
	const shape = drawing.find(id);
	if (!shape || !isChart(shape)) refuse('chart-not-found');
	const old = chartSubstream(shape.host);
	const size = frameOf(shape, sheetGrid(stream.globals, sheet.records, dpi));
	const whole = size ?? statedSize(old);
	const grid = inside(whole, BORDER.object);
	return {
		records: [...old],
		grid,
		commit: (records) => {
			const host = [...drawing.hosts.values()].find((list) => list.includes(old[0]!))!;
			host.splice(host.indexOf(old[0]!), old.length, ...settleLayout(records, stream.globals, whole.width, whole.height, BORDER.object, false, dpi));
			drawing.write();
		},
	};
}
/** Positions in a chart whose records state its size. */
export const chartGrid = (records: readonly XlsRec[], ownSheet = true): ChartGrid =>
	ownSheet ? inside(statedSize(records), BORDER.sheet, SHEET_ORIGIN) : inside(statedSize(records), BORDER.object);

/** Records of a finished chart with a place for its plot area, when Excel never gave it one. */
export function settleChart(records: readonly XlsRec[], globals: readonly XlsRec[], ownSheet: boolean): XlsRec[] {
	const { width, height } = statedSize(records);
	return settleLayout(records, globals, width, height, ownSheet ? BORDER.sheet : BORDER.object, ownSheet);
}

/** The drawing a target names, for reading. */
export function openDrawing(stream: XlsStreamModel, target: ShapeTarget): { drawing: XlsDrawing; grid: ShapeGrid } {
	if (typeof target !== 'number') {
		const { records, grid } = openChart(stream, target.tab, target.chart);
		return { drawing: new XlsDrawing(records), grid };
	}
	const bound = stream.globals.filter((record) => record.op === 0x0085)[target];
	const { records } = (bound && stream.bounds.get(bound)) ?? refuse('sheet-not-found');
	return { drawing: new XlsDrawing(records), grid: sheetGrid(stream.globals, records) };
}
