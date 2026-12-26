/**
 * The drawing inside a chart: finds the records of a chart, on a worksheet or
 * as a sheet, and converts the positions of the shapes in it. A shape in a chart
 * reaches from one point of the chart area to another, in fractions of its size
 * (`OfficeArtClientAnchorChart`, MS-XLS 2.5.192). `ChartGrid` offers the same
 * operations as `SheetGrid`, as if the chart area were a single cell.
 *
 * @module legacy-excel-chart-grid
 */
import {
	readAnchor,
	SheetGrid,
	writeAnchor,
	type XlsAnchor,
	type XlsBounds,
	type XlsObjectPlacement,
	type XlsPlacementInput,
} from './legacy-excel-anchor.js';
import { settleLayout } from './legacy-excel-chart-layout.js';
import { XlsDrawing } from './legacy-excel-drawing.js';
import { chartSubstream, isChart } from './legacy-excel-object-read.js';
import { frameOf } from './legacy-excel-shape-frame.js';
import { ByteWriter, refuse, viewOf, type XlsRec, type XlsStreamModel } from './legacy-excel-stream-model.js';

/** Where the shapes of an edit are: a worksheet, or the chart `chart` of a tab (0 for a chart sheet). */
export type ShapeTarget = number | { tab: number; chart: number };

/** Conversions between stored positions and points that both kinds of drawing offer. */
export interface ShapeGrid extends Pick<SheetGrid, 'bounds' | 'locate' | 'place'> {
	read(data: Uint8Array | undefined): XlsAnchor | undefined;
	write(anchor: XlsAnchor): Uint8Array;
	/** For form controls, where their positions start from another point. */
	readonly controls?: ShapeGrid;
}

/** Parts of the chart area positions count in. */
const UNITS = 4000;
const KEEP_SIZE = 2;
/** What the border Excel leaves free takes off the size of a chart, in points. */
const BORDER = { object: 6, sheet: 7.5 };
/**
 * Where the points of a chart sheet start: Excel 16 stores a drawing at 0, 0 of
 * the chart this far from the corner, but not a control, and none on a worksheet.
 */
const SHEET_ORIGIN = 4;
const CHART = 0x1002;
const CHART_SHEET = 0x20;

export class ChartGrid implements ShapeGrid {
	constructor(
		readonly width: number,
		readonly height: number,
		readonly origin = 0,
	) {}
	get controls(): ChartGrid {
		return this.origin ? new ChartGrid(this.width, this.height) : this;
	}
	read(data: Uint8Array | undefined): XlsAnchor | undefined {
		if (!data || data.length < 18) return undefined;
		const view = viewOf(data);
		const point = (at: number) => ({ row: 0, col: 0, x: view.getInt32(at, true) / UNITS, y: view.getInt32(at + 4, true) / UNITS });
		return { from: point(2), to: point(10), placement: view.getUint16(0, true) & KEEP_SIZE ? 'free' : 'move' };
	}
	write({ from, to, placement }: XlsAnchor): Uint8Array {
		const out = new ByteWriter().u16(placement === 'free' ? KEEP_SIZE : 0);
		for (const { x, y } of [from, to]) out.u32(Math.round(x * UNITS) >>> 0).u32(Math.round(y * UNITS) >>> 0);
		return out.done();
	}
	bounds({ from, to }: XlsAnchor): XlsBounds {
		return {
			left: from.x * this.width - this.origin,
			top: from.y * this.height - this.origin,
			width: Math.max(0, to.x - from.x) * this.width,
			height: Math.max(0, to.y - from.y) * this.height,
		};
	}
	/** The anchor of a rectangle in the chart, which a corner to the left or above moves to its edge. */
	locate({ left, top, width, height }: XlsBounds, placement: XlsObjectPlacement): XlsAnchor {
		const part = (value: number, size: number): number => {
			if (!Number.isFinite(value)) refuse('invalid-placement');
			value += this.origin;
			// Up to a point of rounding still ends at the edge.
			if (value > size + 1) refuse('object-outside-chart');
			return Math.min(1, Math.max(0, value / size));
		};
		const at = (x: number, y: number) => ({ row: 0, col: 0, x: part(x, this.width), y: part(y, this.height) });
		return { from: at(left, top), to: at(left + width, top + height), placement };
	}
	place(input: XlsPlacementInput, current: XlsAnchor | undefined, natural: { width: number; height: number }): XlsAnchor {
		const { offsetX, offsetY, width, height, row, col, to, placement } = input;
		// Cells mean nothing inside a chart.
		if ([row, col, to, placement].some((value) => value !== undefined)) refuse('chart-shapes-have-no-cells');
		for (const value of [offsetX, offsetY, width, height])
			if (value !== undefined && (typeof value !== 'number' || !(value >= 0))) refuse('invalid-placement');
		if (!current && (offsetX === undefined || offsetY === undefined || width === 0 || height === 0)) refuse('invalid-placement');
		const old = current ? this.bounds(current) : { left: 0, top: 0, ...natural };
		return this.locate(
			{ left: offsetX ?? old.left, top: offsetY ?? old.top, width: width ?? old.width, height: height ?? old.height },
			current?.placement ?? 'move',
		);
	}
}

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
				sheet.records = settleLayout(records, stream.globals, width, height, BORDER.sheet, true);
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
			host.splice(host.indexOf(old[0]!), old.length, ...settleLayout(records, stream.globals, whole.width, whole.height, BORDER.object, false));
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
