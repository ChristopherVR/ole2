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
				const found = endIn(level.children[i]!, from, !!from);
				if (found) return found;
			}
			if (!isBranch && !from) return undefined;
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
	const ring = round && names.every(([name]) => name === 'radial') ? alongRing(conn, [source, target], spots) : undefined;
	if (ring) return { points: ring, names: ['radial', 'radial'] };
	const choices = (spot: Spot, box: Box, list: readonly string[], other: Point): readonly Point[] =>
		list.map((name) => (name === 'auto' || name === 'radial' ? (round ? around(spot, other) : leave(spot, box.node.shape.type, other)) : site(spot, name)));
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
	if (route === 'curve' || route === 'longCurve') throw new Unlaid('Layout has curved connectors');
	if (route === 'bend') {
		if (!flat) throw new Unlaid('Layout has bent arrows');
		if (Math.abs(dx) < near) return { x: start[0] - THIN / 2, y: Math.min(start[1], end[1]), w: THIN, h: Math.abs(dy), rotation: 0, points: dy > 0 ? [[THIN / 2, 0], [THIN / 2, dy]] : [[THIN / 2, -dy], [THIN / 2, 0]] };
		if (Math.abs(dy) < near) return { x: Math.min(start[0], end[0]), y: start[1] - THIN / 2, w: Math.abs(dx), h: THIN, rotation: 0, points: dx > 0 ? [[0, THIN / 2], [dx, THIN / 2]] : [[-dx, THIN / 2], [0, THIN / 2]] };
		// A line gets to a corner from the side.
		const upright = (name: string): boolean => /^[tb]Ctr$/.test(name);
		const [x, y] = [Math.min(start[0], end[0]), Math.min(start[1], end[1])];
		const at = ([px, py]: Point): Point => [px - x, py - y];
		const middle = (axis: 0 | 1, way: number): number => (bend === undefined ? start[axis] + way / 2 : end[axis] - Math.sign(way) * bend);
		const corners: Point[] = upright(first) !== upright(last)
			? [upright(first) ? [start[0], end[1]] : [end[0], start[1]]]
			: upright(first)
				? [[start[0], middle(1, dy)], [end[0], middle(1, dy)]]
				: [[middle(0, dx), start[1]], [middle(0, dx), end[1]]];
		return { x, y, w: Math.abs(dx), h: Math.abs(dy), rotation: 0, points: [start, ...corners, end].map(at) };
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
