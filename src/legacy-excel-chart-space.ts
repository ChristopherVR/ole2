/**
 * Positions of shapes in a chart. A shape in a chart reaches from one point of
 * the chart area to another, in fractions of its size
 * (`OfficeArtClientAnchorChart`, MS-XLS 2.5.192). `ChartGrid` offers the same
 * operations as `SheetGrid`, as if the chart area were a single cell.
 *
 * @module legacy-excel-chart-space
 */
import type { SheetGrid, XlsAnchor, XlsBounds, XlsObjectPlacement, XlsPlacementInput } from './legacy-excel-anchor.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';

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
