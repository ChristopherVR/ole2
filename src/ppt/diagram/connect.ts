/**
 * Connectors of a graphic (the algorithm `conn`, ECMA-376 part 1, 21.4.7.2):
 * they run between two shapes once these have their places.
 *
 * @module ppt/diagram/connect
 */

import { Unlaid } from './definition.js';
import type { Box } from './solve.js';

export interface Spot {
	readonly x: number;
	readonly y: number;
	readonly w: number;
	readonly h: number;
	/** Zoom of all boxes around it. */
	readonly scale: number;
}
/** A connector: an arrow of its own shape, or a line through points within its frame. */
export interface Link {
	readonly x: number;
	readonly y: number;
	readonly w: number;
	readonly h: number;
	readonly rotation: number;
	readonly points: readonly (readonly [number, number])[] | undefined;
	/** A curve: a part of the circle that fills the frame. */
	readonly arc?: Arc;
}
/** Angles are degrees, clockwise from the right. */
export interface Arc {
	readonly start: number;
	readonly end: number;
	readonly clockwise: boolean;
	/** Height of the bar and of the head, and the angle that the head takes; for an arrow of its own shape. */
	readonly arrow: { readonly stem: number; readonly head: number; readonly turn: number } | undefined;
}
/** Sizes of a curved arrow. */
export interface Curve {
	/** Diameter of the circle; below 0 the curve runs the other way round. */
	readonly diameter: number;
	readonly stem: number;
	readonly headLength: number;
	readonly headHeight: number;
}
/** Width of the frame around a line that runs straight up or across: 0.1 inch. */
const THIN = 2.54;
const near = 1e-3;

const isShown = (box: Box): boolean => box.type !== 'conn' && box.node.shape.type !== 'none' && !box.node.shape.hidden;
/** First or last box of a tree that a connector can go to. */
function endIn(box: Box, name: string | undefined, last: boolean): Box | undefined {
	if (name ? box.node.name === name : isShown(box)) return box;
	for (const next of last ? [...box.children].reverse() : box.children) {
		const found = endIn(next, name, last);
		if (found) return found;
	}
	return undefined;
}
/** The two boxes that a connector runs between. */
export function endsOf(conn: Box): readonly [Box, Box] | undefined {
	const parent = conn.parent;
	if (!parent) return undefined;
	const params = conn.node.algorithm.params;
	const [from, to] = [params.get('srcNode'), params.get('dstNode')];
	const isBranch = (conn.node.content[0] ?? conn.node.point).type === 'parTrans' && (parent.type === 'hierChild' || parent.type === 'cycle');
	const at = parent.children.indexOf(conn);
	const round = parent.type === 'cycle';
	const before = (from: string | undefined): Box | undefined => {
		if (isBranch && round) return endIn(parent.children[0]!, from, false);
		let [item, level]: [Box, Box | undefined] = isBranch ? [parent, parent.parent] : [conn, parent];
		for (; level; [item, level] = [level, level.parent]) {
			for (let i = level.children.indexOf(item) - 1; i >= 0; i--) {
				// The other list of a node does not hold its root.
				if (isBranch && level.type === 'hierRoot' && level.children[i]!.type === 'hierChild') continue;
				const found = endIn(level.children[i]!, from, !!from);
				if (found) return found;
			}
			// The root of a branch is in the branch, whatever others hold of the name.
			if ((!isBranch && !from) || (isBranch && from && level.type === 'hierRoot')) return undefined;
		}
		return undefined;
	};
	const after = (to: string | undefined): Box | undefined => {
		const rest = parent.children.slice(at + 1);
		// The last connector of a circle leads back to the first shape.
		if (round && !isBranch) rest.push(...parent.children.slice(parent.param('ctrShpMap', 'none') === 'fNode' ? 1 : 0, at));
		for (const next of rest) {
			const found = endIn(next, to, false);
			if (found) return found;
		}
		if (!to) return undefined;
		for (let [item, level] = [parent, parent.parent]; level; [item, level] = [level, level.parent]) {
			for (const next of level.children.slice(level.children.indexOf(item) + 1)) {
				const found = endIn(next, to, false);
				if (found) return found;
			}
		}
		// In a row the next shape stands for a name that does not come any more.
		if (parent.type === 'snake' || parent.type === 'lin') for (const next of rest) {
			const found = endIn(next, undefined, false);
			if (found) return found;
		}
		// A named shape may stand before the connector too.
		for (const next of parent.children.slice(0, at)) {
			const found = endIn(next, to, false);
			if (found) return found;
		}
		return undefined;
	};
	// A name that no box has is as good as none.
	const [source, target] = [before(from) ?? before(undefined), after(to) ?? after(undefined)];
	return source && target ? [source, target] : undefined;
}

type Point = readonly [number, number];
/** Places on the outline of a frame, by their names in definitions. */
function site({ x, y, w, h }: Omit<Spot, 'scale'>, name: string): Point {
	const across = /L$/.test(name) ? 0 : /R$/.test(name) ? 1 : 0.5;
	const down = name.startsWith('t') ? 0 : name.startsWith('b') ? 1 : 0.5;
	return [x + w * across, y + h * down];
}
/** Where the line from the middle of a shape to a point leaves the shape. */
export function leave(spot: Omit<Spot, 'scale'>, type: string, to: Point): Point {
	const [x, y] = site(spot, 'ctr');
	const [dx, dy] = [to[0] - x, to[1] - y];
	if (!dx && !dy) return [x, y];
	const by = type === 'ellipse' ? 1 / Math.hypot(dx / (spot.w / 2), dy / (spot.h / 2)) : Math.min(dx ? spot.w / 2 / Math.abs(dx) : Infinity, dy ? spot.h / 2 / Math.abs(dy) : Infinity);
	return [x + dx * by, y + dy * by];
}

export interface Ends {
	readonly points: readonly [Point, Point];
	/** The names of the places on the shapes. */
	readonly names: readonly [string, string];
}
/** The circle that the middles of the shapes of a cycle lie on. */
export function ringOf(cycle: Box, spots: ReadonlyMap<Box, Spot>): { readonly x: number; readonly y: number; readonly radius: number } | undefined {
	const items = cycle.children.filter((item) => item.type !== 'conn' && item.type !== 'sp');
	const centre = cycle.param('ctrShpMap', 'none') === 'fNode' ? items.shift() : undefined;
	const middles = items.map((item) => spots.get(item)).filter((spot) => spot !== undefined).map((spot) => site(spot, 'ctr'));
	if (centre && middles.length) {
		const [x, y] = site(spots.get(centre)!, 'ctr');
		return { x, y, radius: Math.hypot(middles[0]![0] - x, middles[0]![1] - y) };
	}
	if (middles.length < 2) return undefined;
	const [a, b, c] = middles as [Point, Point, Point | undefined];
	let [x, y] = [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2];
	if (c) {
		const [bx, by, cx, cy] = [b[0] - a[0], b[1] - a[1], c[0] - a[0], c[1] - a[1]];
		const twice = 2 * (bx * cy - by * cx);
		if (Math.abs(twice) < near) return undefined;
		const [bb, cc] = [bx * bx + by * by, cx * cx + cy * cy];
		[x, y] = [a[0] + (cy * bb - by * cc) / twice, a[1] + (bx * cc - cx * bb) / twice];
	}
	return { x, y, radius: Math.hypot(a[0] - x, a[1] - y) };
}
/** Where a circle leaves the frame of a shape whose middle lies on it, on the way `side`. */
function leaveRing({ x: cx, y: cy, radius }: { readonly x: number; readonly y: number; readonly radius: number }, spot: Spot, side: number): Point | undefined {
	const [x, y] = site(spot, 'ctr');
	const from = Math.atan2(y - cy, x - cx);
	let least = Infinity;
	for (const angle of [
		...[spot.x, spot.x + spot.w].flatMap((edge) => { const at = Math.acos((edge - cx) / radius); return [at, -at]; }),
		...[spot.y, spot.y + spot.h].flatMap((edge) => { const at = Math.asin((edge - cy) / radius); return [at, Math.PI - at]; }),
	]) {
		if (Number.isNaN(angle)) continue;
		const way = (((angle - from) * side) % (2 * Math.PI) + 2 * Math.PI) % (2 * Math.PI);
		if (way < least) least = way;
	}
	if (least === Infinity) return undefined;
	return [cx + radius * Math.cos(from + side * least), cy + radius * Math.sin(from + side * least)];
}
/** Where the circle through the middles of the shapes leaves one round shape and meets the next. */
function alongRing(conn: Box, [source, target]: readonly [Box, Box], spots: ReadonlyMap<Box, Spot>): readonly [Point, Point] | undefined {
	const middles = conn.parent!.children.filter((item) => item.type !== 'conn' && item.type !== 'sp').map((item) => spots.get(item)).filter((spot) => spot !== undefined).map((spot) => site(spot, 'ctr'));
	const [cx, cy] = [0, 1].map((axis) => middles.reduce((sum, point) => sum + point[axis]!, 0) / middles.length) as [number, number];
	const way = Math.sign(Number(conn.parent!.param('spanAng', '360'))) || 1;
	const on = (box: Box, side: number): Point | undefined => {
		const spot = spots.get(box)!;
		const [x, y] = site(spot, 'ctr');
		const radius = Math.hypot(x - cx, y - cy);
		if (!(radius > 0) || spot.w / 4 / radius > 1) return undefined;
		const angle = Math.atan2(y - cy, x - cx) + side * way * 2 * Math.asin(spot.w / 4 / radius);
		return [cx + radius * Math.cos(angle), cy + radius * Math.sin(angle)];
	};
	const [start, end] = [on(source, 1), on(target, -1)];
	return start && end ? [start, end] : undefined;
}
/** Both ends of a connector on the shapes it joins. */
export function endPoints(conn: Box, [source, target]: readonly [Box, Box], spots: ReadonlyMap<Box, Spot>): Ends {
	const [from, to] = [spots.get(source)!, spots.get(target)!];
	const names = [conn.param('begPts', 'auto').replaceAll(',', '').split(' '), conn.param('endPts', 'auto').replaceAll(',', '').split(' ')] as const;
	// Arrows between the shapes of a circle take each shape for round.
	const round = conn.parent?.type === 'cycle' && conn.param('dim', '2D') === '2D';
	const around = (spot: Spot, other: Point): Point => leave({ ...spot, y: spot.y + (spot.h - spot.w) / 2, h: spot.w }, 'ellipse', other);
	const middle = [site(from, 'ctr'), site(to, 'ctr')] as const;
	if (isCurve(conn) && conn.parent?.type === 'cycle' && names.every(([name]) => name === 'radial')) {
		const circle = ringOf(conn.parent, spots);
		const way = Math.sign(Number(conn.parent.param('spanAng', '360'))) || 1;
		const [start, end] = circle ? [source.node.shape.type === 'ellipse' ? undefined : leaveRing(circle, from, way), target.node.shape.type === 'ellipse' ? undefined : leaveRing(circle, to, -way)] : [];
		if (start && end) return { points: [start, end], names: ['radial', 'radial'] };
	}
	const oval = (box: Box): boolean => box.node.shape.type === 'ellipse';
	const ring = round && oval(source) && oval(target) && names.every(([name]) => name === 'radial') ? alongRing(conn, [source, target], spots) : undefined;
	if (ring) return { points: ring, names: ['radial', 'radial'] };
	const choices = (spot: Spot, box: Box, list: readonly string[], other: Point): readonly Point[] =>
		list.map((name) => (name === 'auto' || name === 'radial' ? (round && (name === 'auto' || oval(box)) ? around(spot, other) : leave(spot, box.node.shape.type, other)) : site(spot, name)));
	const [starts, ends] = [choices(from, source, names[0], middle[1]), choices(to, target, names[1], middle[0])];
	// Of several places those with the shortest way are taken.
	let best: Ends = { points: [starts[0]!, ends[0]!], names: [names[0][0]!, names[1][0]!] };
	let least = Infinity;
	starts.forEach((start, i) => ends.forEach((end, k) => {
		const way = Math.hypot(end[0] - start[0], end[1] - start[1]);
		if (way < least - near) [best, least] = [{ points: [start, end], names: [names[0][i]!, names[1][k]!] }, way];
	}));
	return best;
}

export const isCurve = (conn: Box): boolean => /^(long)?[cC]urve$/.test(conn.param('connRout', 'stra'));
/** A curve between two points: a part of a circle, with or without heads. */
export function curveOf(conn: Box, { points: [start, end] }: Ends, pads: readonly [number, number], { diameter, stem, headLength, headHeight }: Curve): Link {
	const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
	const chord = Math.hypot(dx, dy);
	const radius = Math.max(Math.abs(diameter) / 2, chord / 2);
	if (chord < near || !Number.isFinite(radius)) throw new Unlaid('Layout has a curved connector without a length');
	const long = conn.param('connRout', 'stra') === 'longCurve';
	// The middle lies to the right of the way for a curve that runs clockwise.
	const aside = (Math.sqrt(Math.max(0, radius * radius - (chord * chord) / 4)) / chord) * (diameter < 0 ? -1 : 1);
	const [cx, cy] = [start[0] + dx / 2 - dy * aside, start[1] + dy / 2 + dx * aside];
	let clockwise = diameter < 0 === long;
	const way = clockwise ? 1 : -1;
	const angle = ([x, y]: Point, pad: number): number => ((((Math.atan2(y - cy, x - cx) + (pad / radius) * way) * 180) / Math.PI) % 360 + 360) % 360;
	let [from, to] = [angle(start, pads[0]), angle(end, -pads[1])];
	let [first, last] = [conn.param('begSty', 'noArr') === 'arr', conn.param('endSty', 'arr') === 'arr'];
	const flat = conn.param('dim', '2D') === '1D';
	if (!flat && first && last) throw new Unlaid('Layout has curved arrows with two heads');
	// An arrow with its head at the start is drawn as one that runs the other way.
	if (!flat && first) [from, to, clockwise, first, last] = [to, from, !clockwise, last, first];
	const turn = (2 * Math.asin(Math.min(1, headLength / 2 / radius)) * 180) / Math.PI;
	const outer = flat ? radius : radius + stem / 4 + (last ? headHeight / 2 : 0);
	const arrow = flat ? undefined : { stem: stem / 2 / outer, head: last ? (headHeight - stem / 2) / 2 / outer : 0, turn: last ? turn : 0 };
	return { x: cx - outer, y: cy - outer, w: outer * 2, h: outer * 2, rotation: 0, points: undefined, arc: { start: from, end: to, clockwise, arrow } };
}

/** Line or arrow between two points. `pads` are cut off its ends, `thick` is its height. */
export function linkOf(conn: Box, { points: [start, end], names: [first, last] }: Ends, pads: readonly [number, number], thick: number, bend: number | undefined): Link {
	const route = conn.param('connRout', 'stra');
	const flat = conn.param('dim', '2D') === '1D';
	if (route === 'bend') {
		// What is cut off shortens the first and the last leg.
		const cut = (at: Point, other: Point, name: string, pad: number): Point => (/^[tb]Ctr$/.test(name) ? [at[0], at[1] + Math.sign(other[1] - at[1]) * pad] : [at[0] + Math.sign(other[0] - at[0]) * pad, at[1]]);
		[start, end] = [cut(start, end, first, pads[0]), cut(end, start, last, pads[1])];
	}
	const [dx, dy] = [end[0] - start[0], end[1] - start[1]];
	if (route === 'bend') {
		if (!flat) throw new Unlaid('Layout has bent arrows');
		if (Math.abs(dx) < near || Math.abs(dy) < near) {
			// The frame is never smaller than that of a thin line either way; a short line starts in its middle.
			const size = Math.max(Math.abs(dx), Math.abs(dy));
			const [length, from] = [Math.max(THIN, size), size < THIN ? THIN / 2 : 0];
			const [first, last] = (Math.abs(dx) < near ? dy : dx) > 0 ? [from, from + size] : [from + size, from];
			return Math.abs(dx) < near
				? { x: start[0] - THIN / 2, y: Math.min(start[1], end[1]) - from, w: THIN, h: length, rotation: 0, points: [[THIN / 2, first], [THIN / 2, last]] }
				: { x: Math.min(start[0], end[0]) - from, y: start[1] - THIN / 2, w: length, h: THIN, rotation: 0, points: [[first, THIN / 2], [last, THIN / 2]] };
		}
		// A line gets to a corner from the side.
		const upright = (name: string): boolean => /^[tb]Ctr$/.test(name);
		// A frame is never thinner than that of a straight line.
		const [slimX, slimY] = [Math.abs(dx) < THIN, Math.abs(dy) < THIN];
		const [x, y] = [Math.min(start[0], end[0]) - (slimX ? THIN / 2 : 0), Math.min(start[1], end[1]) - (slimY ? THIN / 2 : 0)];
		const at = ([px, py]: Point): Point => [px - x, py - y];
		const middle = (axis: 0 | 1, way: number): number => (bend === undefined ? start[axis] + way / 2 : end[axis] - Math.sign(way) * bend);
		const corners: Point[] = upright(first) !== upright(last)
			? [upright(first) ? [start[0], end[1]] : [end[0], start[1]]]
			: upright(first)
				? [[start[0], middle(1, dy)], [end[0], middle(1, dy)]]
				: [[middle(0, dx), start[1]], [middle(0, dx), end[1]]];
		return { x, y, w: slimX ? THIN : Math.abs(dx), h: slimY ? THIN : Math.abs(dy), rotation: 0, points: [start, ...corners, end].map(at) };
	}
	const length = Math.hypot(dx, dy);
	const w = length - pads[0] - pads[1];
	const [ux, uy] = length ? [dx / length, dy / length] : [1, 0];
	const middle = pads[0] + w / 2;
	const [cx, cy] = [start[0] + ux * middle, start[1] + uy * middle];
	const rotation = ((Math.atan2(dy, dx) * 180) / Math.PI + 360) % 360;
	if (conn.node.shape.type !== 'conn') {
		// Another shape stands for the arrow, turned as the layout says.
		const turn = conn.node.shape.rotation;
		const [wide, high] = Math.round(turn / 90) % 2 ? [thick, w] : [w, thick];
		return { x: cx - wide / 2, y: cy - high / 2, w: wide, h: high, rotation: (rotation + turn + 720) % 360, points: undefined };
	}
	return { x: cx - w / 2, y: cy - thick / 2, w, h: thick, rotation, points: flat ? [[0, thick / 2], [w, thick / 2]] : undefined };
}
