/** Curve rows of binary Visio v11 geometry sections. Layout facts: libvisio's VSDParser, checked
 * against rows that Visio 16 wrote. Point lists of polylines and NURBS curves live in a shape data
 * record that the row names by id. */
import type { VsdGeometryRow } from './vsd-reader.js';

export interface VsdCurvePoint {
	readonly x: number;
	readonly y: number;
}
export interface VsdNurbsPoint extends VsdCurvePoint {
	readonly knot: number;
	readonly weight: number;
}

const INFINITE_LINE = 0x8d;
const ELLIPTICAL_ARC = 0x90;
const SPLINE_START = 0xa5;
const SPLINE_KNOT = 0xa6;
const POLYLINE = 0xc1;
const NURBS = 0xc3;
const DATA_POLYLINE = 0x80;
const DATA_NURBS = 0x82;
/** Shape data starts with its kind and a fixed class id. */
const DATA_HEADER = 16;

export const VSD_CURVE_ROWS: ReadonlySet<number> = new Set([
	INFINITE_LINE,
	ELLIPTICAL_ARC,
	SPLINE_START,
	SPLINE_KNOT,
	POLYLINE,
	NURBS,
]);

/** Decode a curve row; undefined when it or its point list is incomplete or not finite. */
export function readVsdCurveRow(
	type: number,
	id: number,
	data: Uint8Array,
	shapeData: ReadonlyMap<number, Uint8Array>,
): VsdGeometryRow | undefined {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	let valid = true;
	const read = (source: DataView, offset: number): number => {
		if (offset + 8 > source.byteLength) {
			valid = false;
			return 0;
		}
		const value = source.getFloat64(offset, true);
		if (!Number.isFinite(value)) valid = false;
		return value;
	};
	/** A cell with a unit byte in front of its double. */
	const cell = (index: number): number => read(view, index * 9 + 1);
	let row: VsdGeometryRow | undefined;
	if (type === INFINITE_LINE) {
		row = { kind: 'infiniteLine', id, x: cell(0), y: cell(1), secondX: cell(2), secondY: cell(3) };
	} else if (type === ELLIPTICAL_ARC) {
		row = {
			kind: 'ellipticalArcTo',
			id,
			x: cell(0),
			y: cell(1),
			controlX: cell(2),
			controlY: cell(3),
			axisAngle: cell(4),
			axisRatio: cell(5),
		};
	} else if (type === SPLINE_START) {
		if (data.length < 44) return undefined;
		row = {
			kind: 'splineStart',
			id,
			x: cell(0),
			y: cell(1),
			secondKnot: read(view, 18),
			firstKnot: read(view, 26),
			lastKnot: read(view, 34),
			degree: view.getUint16(42, true),
		};
	} else if (type === SPLINE_KNOT) {
		row = { kind: 'splineKnot', id, x: cell(0), y: cell(1), knot: read(view, 18) };
	} else if (type === POLYLINE || type === NURBS) {
		const reference = type === POLYLINE ? 18 : 50;
		if (data.length < reference + 9) return undefined;
		const list = shapeData.get(view.getUint32(reference + 5, true));
		const kind = type === POLYLINE ? DATA_POLYLINE : DATA_NURBS;
		if (!list || list[0] !== kind) return undefined;
		const source = new DataView(list.buffer, list.byteOffset, list.byteLength);
		const head = type === POLYLINE ? DATA_HEADER : DATA_HEADER + 10;
		const size = type === POLYLINE ? 16 : 32;
		if (list.length < head + 6) return undefined;
		const count = source.getUint32(head + 2, true);
		if (count > (list.length - head - 6) / size) return undefined;
		const at = (index: number, field: number): number =>
			read(source, head + 6 + index * size + field * 8);
		// Coordinates marked 0 are fractions of the shape's width or height.
		const relativeX = list[head] === 0;
		const relativeY = list[head + 1] === 0;
		if (type === POLYLINE) {
			const points = Array.from({ length: count }, (_, i) =>
				Object.freeze({ x: at(i, 0), y: at(i, 1) }),
			);
			row = {
				kind: 'polylineTo',
				id,
				x: cell(0),
				y: cell(1),
				relativeX,
				relativeY,
				points: Object.freeze(points),
			};
		} else {
			const points = Array.from({ length: count }, (_, i) =>
				Object.freeze({ x: at(i, 0), y: at(i, 1), knot: at(i, 2), weight: at(i, 3) }),
			);
			row = {
				kind: 'nurbsTo',
				id,
				x: cell(0),
				y: cell(1),
				knot: read(view, 18),
				weight: read(view, 26),
				firstKnot: read(view, 34),
				firstWeight: read(view, 42),
				lastKnot: read(source, DATA_HEADER),
				degree: source.getUint16(DATA_HEADER + 8, true),
				relativeX,
				relativeY,
				points: Object.freeze(points),
			};
		}
	}
	return valid ? row : undefined;
}
