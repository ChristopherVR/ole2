/** Point lists of polylines and NURBS curves, which a shape keeps in its data list. */
import type { VsdNurbsPoint } from './vsd-geometry.js';
import type { VsdNewGeometryRow } from './vsd-geometry-edit.js';
import { VsdError } from './vsd-reader.js';
import { f64, joinBytes, u32 } from './vsd-records.js';

/** List of a shape's texts and point lists. */
export const VSD_SHAPE_DATA = 0x2c;
export const VSD_POINT_DATA = 0xd1;
const MAX_POINTS = 100_000;

export function finiteVsdNumbers(...values: readonly unknown[]): number[] {
	if (!values.every((value) => typeof value === 'number' && Number.isFinite(value))) {
		throw new VsdError('invalid-geometry');
	}
	return values as number[];
}

/** Degree of a curve. */
export function vsdDegree(value: unknown): Uint8Array {
	if (!Number.isInteger(value) || (value as number) < 1 || (value as number) > 25) {
		throw new VsdError('invalid-geometry');
	}
	return Uint8Array.of(value as number, 0);
}

/** Point list behind the header of its record; the row's formula repeats the same bytes. */
export function vsdPointList(row: Extract<VsdNewGeometryRow, { kind: 'polylineTo' | 'nurbsTo' }>): Uint8Array {
	const { relativeX = true, relativeY = true } = row;
	const points = [...row.points];
	if (!points.length || points.length > MAX_POINTS) throw new VsdError('invalid-geometry');
	const flags = Uint8Array.of(relativeX ? 0 : 1, relativeY ? 0 : 1);
	if (row.kind === 'polylineTo') {
		const values = points.map(({ x, y }) => f64(...finiteVsdNumbers(x, y)));
		return joinBytes([flags, u32(points.length), ...values]);
	}
	const values = (points as readonly VsdNurbsPoint[]).map(({ x, y, knot, weight }) =>
		f64(...finiteVsdNumbers(x, y, knot, weight)),
	);
	const [lastKnot] = finiteVsdNumbers(row.lastKnot) as [number];
	return joinBytes([f64(lastKnot), vsdDegree(row.degree), flags, u32(points.length), ...values]);
}

/** Shape data starts with its kind and a class id. */
export function vsdPointData(kind: 'polylineTo' | 'nurbsTo', list: Uint8Array): Uint8Array {
	const head = new Uint8Array(16);
	head.set([kind === 'polylineTo' ? 0x80 : 0x82, 1, 0xd0]);
	head.set([0xc0, 0, 0, 0, 0, 0, 0, 0x46], 8);
	return joinBytes([head, list]);
}
