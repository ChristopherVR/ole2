/**
 * Parts of an outline that are not plain points: coordinates computed by the
 * formulas of a shape ([MS-ODRAW] 2.2.58) and the arcs of its path escapes
 * (2.4.31), given as cubic curves.
 *
 * @module ppt/edit/path-arcs
 */

import { getComplexProp, getProp } from './shape-props.js';
import { viewOf, type PptNode } from './record-node.js';

export type Point = readonly [number, number];
/** Part of an ellipse whose axes lie along those of the shape. Angles grow clockwise from the right. */
export interface Arc {
	center: Point;
	rx: number;
	ry: number;
	from: number;
	sweep: number;
}
export interface PathPart {
	type: 'move' | 'line' | 'curve' | 'arc' | 'close';
	points: readonly Point[];
	arc?: Arc;
}
/** Arcs as curves of equal length, as curves that end at each quadrant (as PowerPoint draws them), or whole. */
export type ArcStyle = 'curves' | 'quadrants' | 'arcs';
/** Coordinate space of an outline. */
export interface Space {
	left: number;
	top: number;
	width: number;
	height: number;
}

const GUIDES = 342;
const FIRST_ADJUSTMENT = 327;
const LIMO = 339;
const DEGREE = Math.PI / 180;
const FIXED = 65536;

/** The formulas of [MS-ODRAW] 2.4.30, by number; undefined for others. */
export function calculate(formula: number, a: number, b: number, c: number): number | undefined {
	switch (formula) {
		case 0:
			return a + b - c;
		case 1:
			return c ? (a * b) / c : 0;
		case 2:
			return (a + b) / 2;
		case 3:
			return Math.abs(a);
		case 4:
			return Math.min(a, b);
		case 5:
			return Math.max(a, b);
		case 6:
			return a > 0 ? b : c;
		case 7:
			return Math.hypot(a, b, c);
		case 8:
			return (Math.atan2(b, a) / DEGREE) * FIXED;
		case 9:
			return a * Math.sin((b / FIXED) * DEGREE);
		case 10:
			return a * Math.cos((b / FIXED) * DEGREE);
		case 11:
			return a * Math.cos(Math.atan2(c, b));
		case 12:
			return a * Math.sin(Math.atan2(c, b));
		case 13:
			return Math.sqrt(Math.max(0, a));
		case 14:
			return a + b * FIXED - c * FIXED;
		case 15:
			return b ? c * Math.sqrt(Math.max(0, 1 - (a / b) ** 2)) : 0;
		case 16:
			return a * Math.tan((b / FIXED) * DEGREE);
		default:
			return undefined;
	}
}
/** Values of a shape's formulas. A formula may only use the ones before it. */
export function readGuides(shape: PptNode, space: Space): readonly (number | undefined)[] {
	const data = getComplexProp(shape, GUIDES);
	if (!data || data.length < 6) return [];
	const view = viewOf(data);
	const values: Array<number | undefined> = [];
	const parameter = (value: number, computed: number): number | undefined => {
		if (!computed) return value;
		if (value >= 0x400 && value < 0x480) return values[value - 0x400];
		if (value >= FIRST_ADJUSTMENT && value < FIRST_ADJUSTMENT + 8) return (getProp(shape, value) ?? 0) | 0;
		switch (value) {
			case 0x140:
				return space.left + space.width / 2;
			case 0x141:
				return space.top + space.height / 2;
			case 0x142:
				return space.width;
			case 0x143:
				return space.height;
			case LIMO:
			case LIMO + 1:
				return (getProp(shape, value) ?? 0) | 0;
			default:
				// Line widths and sizes on the screen are not known here.
				return undefined;
		}
	};
	const count = Math.min(128, view.getUint16(0, true), Math.floor((data.length - 6) / 8));
	for (let i = 0; i < count; i++) {
		const at = 6 + i * 8;
		const head = view.getUint16(at, true);
		const [a, b, c] = [0, 1, 2].map((k) => parameter(view.getUint16(at + 2 + k * 2, true), (head >> (13 + k)) & 1));
		const value = a === undefined || b === undefined || c === undefined ? undefined : calculate(head & 0x1fff, a, b, c);
		values.push(value !== undefined && Number.isFinite(value) ? value : undefined);
	}
	return values;
}

const QUARTER = Math.PI / 2;
/** Angles where an arc is cut into curves of at most a quarter each. */
function cuts(from: number, sweep: number, style: ArcStyle): number[] {
	if (style === 'curves') {
		const steps = Math.max(1, Math.ceil(Math.abs(sweep) / QUARTER - 1e-9));
		return Array.from({ length: steps + 1 }, (_, i) => from + (i * sweep) / steps);
	}
	const angles = [from];
	const way = Math.sign(sweep) || 1;
	for (let next = way * (Math.floor((way * from) / QUARTER + 1e-6) + 1) * QUARTER; way * (from + sweep - next) > 1e-6; next += way * QUARTER) angles.push(next);
	return [...angles, from + sweep];
}
/** Points where an arc begins, crosses its axes and ends. */
export const arcPoints = ({ center: [x, y], rx, ry, from, sweep }: Arc): Point[] => cuts(from, sweep, 'quadrants').map((angle): Point => [x + rx * Math.cos(angle), y + ry * Math.sin(angle)]);
/** Curves along an ellipse between two angles of its parameter. */
function ellipse(center: Point, rx: number, ry: number, from: number, sweep: number, style: ArcStyle): PathPart[] {
	const [x, y] = center;
	const at = (angle: number): Point => [x + rx * Math.cos(angle), y + ry * Math.sin(angle)];
	if (style === 'arcs') return [{ type: 'arc', points: [at(from + sweep)], arc: { center, rx, ry, from, sweep } }];
	const angles = cuts(from, sweep, style);
	return angles.slice(1).map((b, i): PathPart => {
		const a = angles[i]!;
		const handle = (4 / 3) * Math.tan((b - a) / 4);
		const [p, q] = [at(a), at(b)];
		return {
			type: 'curve',
			points: [
				[p[0] - handle * rx * Math.sin(a), p[1] + handle * ry * Math.cos(a)],
				[q[0] + handle * rx * Math.sin(b), q[1] - handle * ry * Math.cos(b)],
				q,
			],
		};
	});
}
const start = (points: Point, joined: boolean): PathPart => ({ type: joined ? 'line' : 'move', points: [points] });

/** Escape whose points are all control points: it ends where the next part of the path begins. */
export const QUADRATIC = 9;
/**
 * The parts an escape draws, or undefined when its points do not fit it.
 * `last` is the current point and `end` the target of a quadratic curve.
 */
export function escapeParts(code: number, points: readonly Point[], last: Point | undefined, end?: Point, style: ArcStyle = 'curves'): PathPart[] | undefined {
	const parts: PathPart[] = [];
	const groups = (size: number): Point[][] | undefined =>
		points.length % size || !points.length ? undefined : Array.from({ length: points.length / size }, (_, i) => points.slice(i * size, (i + 1) * size));
	if (code === 1 || code === 2) {
		const all = groups(3);
		if (!all) return undefined;
		all.forEach(([center, radius, angles], i) => {
			// Angles are fixed point numbers and grow counterclockwise; the second one is the length of the arc.
			const [from, sweep] = [(-angles![0] / FIXED) * DEGREE, Math.max(-2 * Math.PI, Math.min(2 * Math.PI, (-angles![1] / FIXED) * DEGREE))];
			const [rx, ry] = radius!;
			parts.push(start([center![0] + rx * Math.cos(from), center![1] + ry * Math.sin(from)], (code === 1 && last !== undefined) || i > 0), ...ellipse(center!, rx, ry, from, sweep, style));
		});
		return parts;
	}
	if (code >= 3 && code <= 6) {
		const all = groups(4);
		if (!all) return undefined;
		const clockwise = code >= 5;
		all.forEach(([a, b, from, to], i) => {
			const center: Point = [(a![0] + b![0]) / 2, (a![1] + b![1]) / 2];
			const [rx, ry] = [Math.abs(b![0] - a![0]) / 2, Math.abs(b![1] - a![1]) / 2];
			const angle = ([x, y]: Point): number => Math.atan2((y - center[1]) * rx, (x - center[0]) * ry);
			const first = angle(from!);
			// The vertical axis points down, so angles grow clockwise.
			let sweep = angle(to!) - first;
			if (clockwise) while (sweep <= 1e-9) sweep += 2 * Math.PI;
			else while (sweep >= -1e-9) sweep -= 2 * Math.PI;
			parts.push(start([center[0] + rx * Math.cos(first), center[1] + ry * Math.sin(first)], ((code === 3 || code === 5) && last !== undefined) || i > 0), ...ellipse(center, rx, ry, first, sweep, style));
		});
		return parts;
	}
	if (!last) return undefined;
	let from = last;
	if (code === 7 || code === 8) {
		const k = (4 / 3) * Math.tan(Math.PI / 8);
		points.forEach((to, i) => {
			// Quadrants after the first one leave along the other axis, so that they join smoothly.
			const alongX = (code === 7) === (i % 2 === 0);
			const corner: Point = alongX ? [to[0], from[1]] : [from[0], to[1]];
			const toward = ([x, y]: Point): Point => [x + (corner[0] - x) * k, y + (corner[1] - y) * k];
			if (style === 'arcs') {
				const center: Point = alongX ? [from[0], to[1]] : [to[0], from[1]];
				const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
				const first = alongX ? (dy > 0 ? -QUARTER : QUARTER) : dx > 0 ? Math.PI : 0;
				const way = alongX === dx * dy > 0 ? 1 : -1;
				parts.push(...ellipse(center, Math.abs(dx), Math.abs(dy), first, way * QUARTER, style));
			} else parts.push({ type: 'curve', points: [toward(from), toward(to), to] });
			from = to;
		});
		return points.length ? parts : undefined;
	}
	if (code === QUADRATIC && end) {
		points.forEach((control, i) => {
			const next = points[i + 1];
			// Between two control points the curve passes through their middle.
			const to: Point = !next ? end : [(control[0] + next[0]) / 2, (control[1] + next[1]) / 2];
			const toward = ([x, y]: Point): Point => [x + ((control[0] - x) * 2) / 3, y + ((control[1] - y) * 2) / 3];
			parts.push({ type: 'curve', points: [toward(from), toward(to), to] });
			from = to;
		});
		return parts;
	}
	return undefined;
}
