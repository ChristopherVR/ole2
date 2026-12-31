/**
 * Small pictures with transparency for what an enhanced metafile has no records
 * of: blurred shadows, glow, soft edges, bevels and lines one can see through.
 *
 * @module chart-picture/raster
 */

import type { Point } from './emf-canvas.js';
import type { Frame } from './paint.js';

/** How much of each pixel something covers, from 0 to 1; rows from the top. */
export interface Mask {
	frame: Frame;
	/** Pixels to the point. */
	scale: number;
	width: number;
	height: number;
	cover: Float32Array;
}
const MAX_PIXELS = 40000;
const ROWS = 4;

/** A mask over a frame, whose dots are larger for large frames; at most twice as many as asked for. */
export function emptyMask(frame: Frame, most = MAX_PIXELS): Mask {
	const scale = Math.min(2, Math.sqrt(most / Math.max(1, frame.w * frame.h)), most / Math.max(1, frame.w, frame.h));
	const [width, height] = [Math.max(1, Math.ceil(frame.w * scale)), Math.max(1, Math.ceil(frame.h * scale))];
	return { frame: { ...frame, w: width / scale, h: height / scale }, scale, width, height, cover: new Float32Array(width * height) };
}
/** Add the inside of a polygon: what it runs around an odd number of times, or with `winding` at all. */
export function coverPolygon({ frame, scale, width, height, cover }: Mask, points: readonly Point[], winding = false): void {
	const list = points.map(([x, y]) => [(x - frame.x) * scale, (y - frame.y) * scale] as const);
	for (let row = 0; row < height; row++)
		for (let part = 0; part < ROWS; part++) {
			const y = row + (part + 0.5) / ROWS;
			let cuts: number[] = [];
			const ways: { at: number; way: number }[] = [];
			list.forEach(([ax, ay], i) => {
				const [bx, by] = list[(i + 1) % list.length]!;
				if (ay <= y === by <= y) return;
				const at = ax + ((y - ay) / (by - ay)) * (bx - ax);
				if (winding) ways.push({ at, way: ay <= y ? 1 : -1 });
				else cuts.push(at);
			});
			cuts.sort((a, b) => a - b);
			if (winding) {
				let turns = 0;
				cuts = ways.sort((a, b) => a.at - b.at).flatMap(({ at, way }) => {
					const before = turns;
					turns += way;
					return !before || !turns ? [at] : [];
				});
			}
			for (let i = 0; i + 1 < cuts.length; i += 2) {
				const [from, to] = [Math.max(0, cuts[i]!), Math.min(width, cuts[i + 1]!)];
				for (let x = Math.floor(from); x < to; x++) {
					const at = row * width + x;
					cover[at] = Math.min(1, cover[at]! + Math.max(0, Math.min(to, x + 1) - Math.max(from, x)) / ROWS);
				}
			}
		}
}
/** The longest tip of a corner, in halves of the width of its line. */
const LONGEST_TIP = 8;
/** Add a line of some width in points, with flat ends and pointed corners. */
export function coverSharpLine(mask: Mask, points: readonly Point[], thick: number): void {
	const wide = Math.max(thick, 1 / mask.scale);
	const own = points.filter(([x, y], i) => !i || Math.hypot(x - points[i - 1]![0], y - points[i - 1]![1]) > 1e-6);
	const [first, last] = [own[0], own.at(-1)];
	if (!first || !last || own.length < 2) return;
	const closed = own.length > 3 && Math.hypot(first[0] - last[0], first[1] - last[1]) < 1e-6;
	coverLine(mask, own, thick, !closed);
	for (let i = closed ? 0 : 1; i < own.length - 1; i++) {
		const [[ax, ay], [bx, by], [cx, cy]] = [i ? own[i - 1]! : own.at(-2)!, own[i]!, own[i + 1]!];
		const [from, to] = [Math.atan2(by - ay, bx - ax), Math.atan2(cy - by, cx - bx)];
		const bend = Math.atan2(Math.sin(to - from), Math.cos(to - from));
		// The outer side is to the left of a line that bends to the right.
		const side = (bend > 0 ? -1 : 1) * (wide / 2);
		const at = (angle: number, length: number): Point => [bx - Math.sin(angle) * length, by + Math.cos(angle) * length];
		const tip = 1 / Math.max(1e-6, Math.cos(bend / 2));
		coverPolygon(mask, [[bx, by], at(from, side), ...(tip <= LONGEST_TIP ? [at(from + bend / 2, side * tip)] : []), at(to, side)]);
	}
}
/** Pixels that the two functions for lines look at. */
export function lineWork({ frame, scale, width, height }: Mask, points: readonly Point[], thick: number): number {
	const around = Math.max(0.5, (thick * scale) / 2) + 1;
	let work = 0;
	for (let i = 1; i < points.length; i++) {
		const [ax, ay, bx, by] = [(points[i - 1]![0] - frame.x) * scale, (points[i - 1]![1] - frame.y) * scale, (points[i]![0] - frame.x) * scale, (points[i]![1] - frame.y) * scale];
		const wide = Math.min(width, Math.max(ax, bx) + around + 1) - Math.max(0, Math.min(ax, bx) - around - 1);
		const high = Math.min(height, Math.max(ay, by) + around + 1) - Math.max(0, Math.min(ay, by) - around - 1);
		work += height + Math.max(0, wide) * Math.max(0, high);
	}
	return work;
}
/** Add a line of some width in points. */
export function coverLine({ frame, scale, width, height, cover }: Mask, points: readonly Point[], thick: number, flat = false): void {
	const half = Math.max(0.5, (thick * scale) / 2);
	for (let i = 1; i < points.length; i++) {
		const [ax, ay, bx, by] = [(points[i - 1]![0] - frame.x) * scale, (points[i - 1]![1] - frame.y) * scale, (points[i]![0] - frame.x) * scale, (points[i]![1] - frame.y) * scale];
		const length = (bx - ax) ** 2 + (by - ay) ** 2;
		const [left, right] = [Math.max(0, Math.floor(Math.min(ax, bx) - half - 1)), Math.min(width - 1, Math.ceil(Math.max(ax, bx) + half + 1))];
		const [top, bottom] = [Math.max(0, Math.floor(Math.min(ay, by) - half - 1)), Math.min(height - 1, Math.ceil(Math.max(ay, by) + half + 1))];
		for (let y = top; y <= bottom; y++)
			for (let x = left; x <= right; x++) {
				const [px, py] = [x + 0.5, y + 0.5];
				const along = length ? ((px - ax) * (bx - ax) + (py - ay) * (by - ay)) / length : 0;
				const [open, end] = [flat && i === 1, flat && i === points.length - 1];
				const t = Math.max(open ? -Infinity : 0, Math.min(end ? Infinity : 1, along));
				const beyond = Math.max(open ? -along : -1, end ? along - 1 : -1) * Math.sqrt(length);
				const share = Math.min(half + 0.5 - Math.hypot(px - ax - t * (bx - ax), py - ay - t * (by - ay)), 0.5 - beyond);
				const at = y * width + x;
				if (share > cover[at]!) cover[at] = Math.min(1, share);
			}
	}
}
/** Spread the edges like a normal distribution, `spread` points wide and `upright` points high; three running means come close to one. */
export function blur(mask: Mask, spread: number, upright = spread): void {
	const { width, height, cover, scale } = mask;
	const reachOf = (points: number): number => (points * scale < 0.2 ? 0 : Math.max(1, Math.round((Math.sqrt(4 * (points * scale) ** 2 + 1) - 1) / 2)));
	const [wide, high] = [reachOf(spread), reachOf(upright)];
	const line = new Float32Array(Math.max(width, height));
	const run = (start: number, step: number, count: number, reach: number): void => {
		for (let i = 0; i < count; i++) line[i] = cover[start + i * step]!;
		let sum = 0;
		for (let i = 0; i <= reach && i < count; i++) sum += line[i]!;
		for (let i = 0; i < count; i++) {
			cover[start + i * step] = sum / (reach * 2 + 1);
			sum += (line[i + reach + 1] ?? 0) * Number(i + reach + 1 < count) - (i - reach >= 0 ? line[i - reach]! : 0);
		}
	};
	for (let pass = 0; pass < 3; pass++) {
		if (wide) for (let y = 0; y < height; y++) run(y * width, 1, width, wide);
		if (high) for (let x = 0; x < width; x++) run(x, width, height, high);
	}
}
/** Distance in points to the nearest edge of a polygon, and the direction to it, for the pixels inside. */
export function eachInside(mask: Mask, points: readonly Point[], reach: number, visit: (at: number, distance: number, right: number, down: number) => void): void {
	const { frame, scale, width, height, cover } = mask;
	const edges = points.map((from, i) => ({ from, to: points[(i + 1) % points.length]! })).filter(({ from, to }) => from[0] !== to[0] || from[1] !== to[1]);
	for (let row = 0; row < height; row++)
		for (let col = 0; col < width; col++) {
			const at = row * width + col;
			if (cover[at]! <= 0) continue;
			const [x, y] = [frame.x + (col + 0.5) / scale, frame.y + (row + 0.5) / scale];
			let [best, right, down] = [Infinity, 0, 0];
			for (const { from, to } of edges) {
				const [dx, dy] = [to[0] - from[0], to[1] - from[1]];
				const t = Math.max(0, Math.min(1, ((x - from[0]) * dx + (y - from[1]) * dy) / (dx * dx + dy * dy)));
				const [ex, ey] = [from[0] + t * dx - x, from[1] + t * dy - y];
				const distance = Math.hypot(ex, ey);
				if (distance < best) [best, right, down] = [distance, ex, ey];
			}
			if (best < reach) visit(at, best, best ? right / best : 0, best ? down / best : 0);
		}
}
/** A bitmap of 32 bits a pixel whose colours are multiplied by their share; rows from the bottom. */
export function pixelsOf({ width, height, cover }: Mask, color: (at: number) => readonly [red: number, green: number, blue: number], opacity = 1): Uint8Array {
	const out = new Uint8Array(width * height * 4);
	for (let row = 0; row < height; row++)
		for (let col = 0; col < width; col++) {
			const at = row * width + col;
			const share = Math.max(0, Math.min(1, cover[at]!)) * opacity;
			if (share <= 0) continue;
			const [r, g, b] = color(at);
			out.set([Math.round(b * share * 255), Math.round(g * share * 255), Math.round(r * share * 255), Math.round(share * 255)], ((height - 1 - row) * width + col) * 4);
		}
	return out;
}
