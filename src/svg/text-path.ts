/**
 * The line that the letters of an SVG `textPath` stand on.
 *
 * @module svg/text-path
 */

import { flattened, type Outline, type Point } from './geometry.js';

/** A path that is measured already; texts share it. */
export class MeasuredPath {
	readonly #parts: { readonly from: Point; readonly way: Point; readonly at: number; readonly length: number }[] = [];
	/** Length in pixels. */
	readonly length: number;
	/** Where the last part ends. */
	readonly end: Point;
	constructor(outline: Outline) {
		let at = 0, end: Point = [0, 0];
		for (const { points, closed } of flattened(outline, 0.01)) {
			const list = closed ? [...points, points[0]!] : points;
			for (const [i, to] of list.entries()) {
				const from = list[i - 1], length = from ? Math.hypot(to[0] - from[0], to[1] - from[1]) : 0;
				end = to;
				if (!from || !(length > 0)) continue;
				this.#parts.push({ from, way: [(to[0] - from[0]) / length, (to[1] - from[1]) / length], at, length });
				at += length;
			}
		}
		this.length = at;
		this.end = end;
	}
	/** Number of straight parts. */
	get size(): number {
		return this.#parts.length;
	}
	/** Place and direction at a distance from the beginning; undefined beyond the ends. */
	at(distance: number): { readonly place: Point; readonly way: Point } | undefined {
		if (!(distance >= 0 && distance <= this.length)) return undefined;
		let [low, high] = [0, this.#parts.length - 1];
		while (low < high) {
			const middle = (low + high + 1) >> 1;
			if (this.#parts[middle]!.at <= distance) low = middle;
			else high = middle - 1;
		}
		const part = this.#parts[low];
		return part && { way: part.way, place: [part.from[0] + part.way[0] * (distance - part.at), part.from[1] + part.way[1] * (distance - part.at)] };
	}
}
export interface TextLine {
	readonly path: MeasuredPath;
	/** Distance along the path where the text begins. */
	readonly start: number;
}
