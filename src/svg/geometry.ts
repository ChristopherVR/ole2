/**
 * Affine transforms and outlines of lines and cubic curves.
 *
 * @module svg/geometry
 */

/** x' = a x + c y + e and y' = b x + d y + f. */
export type Matrix = readonly [a: number, b: number, c: number, d: number, e: number, f: number];
export const IDENTITY: Matrix = [1, 0, 0, 1, 0, 0];

/** The transform that applies `inner` first. */
export const multiply = (o: Matrix, i: Matrix): Matrix => [o[0] * i[0] + o[2] * i[1], o[1] * i[0] + o[3] * i[1], o[0] * i[2] + o[2] * i[3], o[1] * i[2] + o[3] * i[3], o[0] * i[4] + o[2] * i[5] + o[4], o[1] * i[4] + o[3] * i[5] + o[5]];
export const apply = (m: Matrix, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
export const determinant = (m: Matrix): number => m[0] * m[3] - m[1] * m[2];
export function invert(m: Matrix): Matrix | undefined {
	const det = determinant(m);
	if (!Number.isFinite(1 / det)) return undefined;
	return [m[3] / det, -m[1] / det, -m[2] / det, m[0] / det, (m[2] * m[5] - m[3] * m[4]) / det, (m[1] * m[4] - m[0] * m[5]) / det];
}
/** Whether circles stay circles. */
export const keepsShape = ([a, b, c, d]: Matrix): boolean => {
	const size = Math.hypot(a, b) || 1e-12;
	return (Math.abs(a - d) < size * 1e-3 && Math.abs(b + c) < size * 1e-3) || (Math.abs(a + d) < size * 1e-3 && Math.abs(b - c) < size * 1e-3);
};

export type Segment = readonly ['M' | 'L', number, number] | readonly ['C', number, number, number, number, number, number] | readonly ['Z'];
export type Outline = readonly Segment[];
export type Point = readonly [x: number, y: number];
export interface Box { left: number; top: number; right: number; bottom: number }

export function transformed(outline: Outline, m: Matrix): Segment[] {
	return outline.map((part): Segment => {
		if (part[0] === 'Z') return part;
		if (part[0] !== 'C') return [part[0], ...apply(m, part[1], part[2])];
		return ['C', ...apply(m, part[1], part[2]), ...apply(m, part[3], part[4]), ...apply(m, part[5], part[6])];
	});
}

/** Lines instead of curves, one list of points for each part of the outline. */
export function flattened(outline: Outline, tolerance: number): { points: Point[]; closed: boolean }[] {
	const out: { points: Point[]; closed: boolean }[] = [];
	let points: Point[] = [];
	const finish = (closed: boolean): void => {
		if (points.length) out.push({ points, closed });
		points = closed && points.length ? [points[0]!] : [];
	};
	for (const part of outline) {
		if (part[0] === 'M') {
			if (points.length === 1 && out.length && out[out.length - 1]!.closed) points = [];
			finish(false);
			points = [[part[1], part[2]]];
		} else if (part[0] === 'Z') finish(true);
		else if (part[0] !== 'C') points.push([part[1], part[2]]);
		else {
			const [x0, y0] = points[points.length - 1] ?? [part[1], part[2]], [, x1, y1, x2, y2, x3, y3] = part;
			// The distance of a cubic from its chord follows from its second differences.
			const bend = Math.max(Math.hypot(x0 - 2 * x1 + x2, y0 - 2 * y1 + y2), Math.hypot(x1 - 2 * x2 + x3, y1 - 2 * y2 + y3));
			const steps = Math.max(1, Math.min(256, Math.ceil(Math.sqrt((0.75 * bend) / tolerance) || 1)));
			for (let i = 1; i <= steps; i++) {
				const t = i / steps, u = 1 - t, [a, b, c, d] = [u * u * u, 3 * u * u * t, 3 * u * t * t, t * t * t] as const;
				points.push([a * x0 + b * x1 + c * x2 + d * x3, a * y0 + b * y1 + c * y2 + d * y3]);
			}
		}
	}
	if (points.length > 1 || !out.length || !out[out.length - 1]!.closed) finish(false);
	return out;
}

export function boundsOf(points: Iterable<Point>): Box | undefined {
	const box = { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity };
	for (const [x, y] of points) {
		box.left = Math.min(box.left, x);
		box.right = Math.max(box.right, x);
		box.top = Math.min(box.top, y);
		box.bottom = Math.max(box.bottom, y);
	}
	return box.left <= box.right && box.top <= box.bottom ? box : undefined;
}
export const joinBoxes = (boxes: Iterable<Box | undefined>): Box | undefined => boundsOf([...boxes].flatMap((box): Point[] => (box ? [[box.left, box.top], [box.right, box.bottom]] : [])));
export const cornersOf = ({ left, top, right, bottom }: Box): Point[] => [[left, top], [right, top], [right, bottom], [left, bottom]];
export const polygonOf = (points: readonly Point[]): Segment[] => [...points.map(([x, y], i): Segment => [i ? 'L' : 'M', x, y]), ['Z']];
