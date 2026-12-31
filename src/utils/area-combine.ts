/**
 * Areas with dents, holes and outlines that cross, combined with each other. The
 * plane is cut in bands between all heights where an outline turns or two of them
 * cross: inside a band the outlines only have an order from left to right.
 *
 * @module utils/area-combine
 */

import type { ClipArea, ClipPoint } from './clip-figures.js';

export type AreaChoice = (inFirst: boolean, inSecond: boolean) => boolean;
/** Counts the work of all calls together; `take` is false once too much was done. */
export interface WorkLimit {
	take(amount: number): boolean;
}

interface Edge {
	readonly top: ClipPoint;
	readonly bottom: ClipPoint;
	/** Which area it belongs to, and whether it was drawn downwards. */
	readonly second: boolean;
	readonly down: 1 | -1;
}
interface Piece {
	readonly left: ClipPoint[];
	readonly right: ClipPoint[];
	leftEdge: Edge;
	rightEdge: Edge;
}
/** Places are rounded to whole numbers in the end. */
const NEAR = 1e-4;

const across = ({ top, bottom }: Edge, y: number): number => (y <= top.y ? top.x : y >= bottom.y ? bottom.x : top.x + ((bottom.x - top.x) * (y - top.y)) / (bottom.y - top.y));
function edgesOf({ figures }: ClipArea, second: boolean): Edge[] {
	return figures.flatMap((points) =>
		points.flatMap((from, i): Edge[] => {
			const to = points[(i + 1) % points.length]!;
			if (Math.abs(from.y - to.y) < NEAR) return [];
			return from.y < to.y ? [{ top: from, bottom: to, second, down: 1 }] : [{ top: to, bottom: from, second, down: -1 }];
		}),
	);
}
/** Heights at which two edges cross. `undefined` when that is too much work. */
function crossingsOf(edges: readonly Edge[], limit: WorkLimit): number[] | undefined {
	const heights: number[] = [];
	for (let i = 0; i < edges.length; i++) {
		const a = edges[i]!;
		let k = i + 1;
		for (; k < edges.length && edges[k]!.top.y < a.bottom.y - NEAR; k++) {
			const b = edges[k]!;
			const [from, to] = [b.top.y, Math.min(a.bottom.y, b.bottom.y)];
			const [before, after] = [across(a, from) - across(b, from), across(a, to) - across(b, to)];
			if ((before < -NEAR && after > NEAR) || (before > NEAR && after < -NEAR)) heights.push(from + ((to - from) * before) / (before - after));
		}
		if (!limit.take(k - i)) return undefined;
	}
	return heights;
}

const outline = ({ left, right }: Piece): ClipPoint[] => [...left, ...right.slice().reverse()];
/** All places for which `choose` says so. `undefined` when that is too much work. */
export function combineAreas(first: ClipArea, other: ClipArea, choose: AreaChoice, limit: WorkLimit): ClipArea | undefined {
	const edges = [...edgesOf(first, false), ...edgesOf(other, true)].sort((a, b) => a.top.y - b.top.y);
	const crossings = crossingsOf(edges, limit);
	if (!crossings) return undefined;
	const heights = [...edges.flatMap(({ top, bottom }) => [top.y, bottom.y]), ...crossings].sort((a, b) => a - b);
	const figures: ClipPoint[][] = [];
	let [next, active, open]: [number, Edge[], Piece[]] = [0, [], []];
	for (let i = 0; i + 1 < heights.length; i++) {
		const [from, to] = [heights[i]!, heights[i + 1]!];
		if (to - from < NEAR) continue;
		while (next < edges.length && edges[next]!.top.y < to - NEAR) active.push(edges[next++]!);
		active = active.filter((edge) => edge.bottom.y > from + NEAR);
		if (!limit.take(1 + active.length * (1 + open.length / 16))) return undefined;
		const middle = (from + to) / 2;
		const order = active.map((edge) => [across(edge, middle), edge] as const).sort((a, b) => a[0] - b[0]);
		const [rounds, passed, now]: [[number, number], [number, number], Piece[]] = [[0, 0], [0, 0], []];
		let start: Edge | undefined;
		const isIn = (area: 0 | 1): boolean => ((area ? other : first).winding ? rounds[area] !== 0 : passed[area] % 2 === 1);
		for (const [, edge] of order) {
			const area = edge.second ? 1 : 0;
			rounds[area] += edge.down;
			passed[area]++;
			const inside = choose(isIn(0), isIn(1));
			if (inside === (start !== undefined)) continue;
			if (inside) {
				start = edge;
				continue;
			}
			const [left, right] = [start!, edge];
			start = undefined;
			const [corner, end] = [{ x: across(left, from), y: from }, { x: across(right, from), y: from }];
			const [low, lowEnd] = [{ x: across(left, to), y: to }, { x: across(right, to), y: to }];
			if (end.x - corner.x < NEAR && lowEnd.x - low.x < NEAR) continue;
			// It goes on below the piece that ends just where it starts.
			const above = open.findIndex((piece) => Math.abs(piece.left.at(-1)!.x - corner.x) < NEAR && Math.abs(piece.right.at(-1)!.x - end.x) < NEAR && piece.left.at(-1)!.y > from - NEAR * 2);
			const piece = above < 0 ? { left: [corner], right: [end], leftEdge: left, rightEdge: right } : open.splice(above, 1)[0]!;
			if (above >= 0 && piece.leftEdge === left) piece.left.pop();
			if (above >= 0 && piece.rightEdge === right) piece.right.pop();
			piece.left.push(low);
			piece.right.push(lowEnd);
			[piece.leftEdge, piece.rightEdge] = [left, right];
			now.push(piece);
		}
		figures.push(...open.map(outline));
		open = now;
	}
	return { figures: [...figures, ...open.map(outline)].filter((points) => points.length > 2), winding: true };
}

export interface AreaBox {
	readonly left: number;
	readonly top: number;
	readonly right: number;
	readonly bottom: number;
}
/** Rectangles that cover an area, cut in rows of the given height at most. Rows with the same sides become one rectangle. */
export function boxesOf(area: ClipArea, bounds: AreaBox, height: number, limit: WorkLimit): AreaBox[] | undefined {
	const edges = edgesOf(area, false);
	const [top, bottom] = [Math.max(bounds.top, edges.reduce((least, edge) => Math.min(least, edge.top.y), Infinity)), Math.min(bounds.bottom, edges.reduce((most, edge) => Math.max(most, edge.bottom.y), -Infinity))];
	if (!(bottom > top)) return [];
	const rows = Math.max(1, Math.ceil((bottom - top) / height));
	const done: AreaBox[] = [];
	let open: { left: number; top: number; right: number; bottom: number }[] = [];
	for (let row = 0; row < rows; row++) {
		if (!limit.take(edges.length)) return undefined;
		const [from, to] = [top + ((bottom - top) * row) / rows, top + ((bottom - top) * (row + 1)) / rows];
		const middle = (from + to) / 2;
		const places = edges.filter((edge) => edge.top.y <= middle && edge.bottom.y > middle).map((edge) => [across(edge, middle), edge.down] as const).sort((a, b) => a[0] - b[0]);
		if (!limit.take((places.length * open.length) / 16)) return undefined;
		const now: typeof open = [];
		let [rounds, start]: [number, number] = [0, 0];
		places.forEach(([x, down], i) => {
			const was = area.winding ? rounds !== 0 : i % 2 === 1;
			rounds += down;
			const is = area.winding ? rounds !== 0 : i % 2 === 0;
			if (is && !was) start = x;
			const [left, right] = [Math.max(bounds.left, start), Math.min(bounds.right, x)];
			if (is || !was || right <= left) return;
			const above = open.findIndex((box) => Math.abs(box.left - left) < 0.5 && Math.abs(box.right - right) < 0.5);
			if (above < 0) now.push({ left, top: from, right, bottom: to });
			else now.push({ ...open.splice(above, 1)[0]!, bottom: to });
		});
		done.push(...open);
		open = now;
	}
	return [...done, ...open];
}
