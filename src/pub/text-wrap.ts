/**
 * Room that shapes in front of a text frame leave for its lines.
 *
 * @module pub/text-wrap
 */
import type { Span, TextArea } from './text-flow.js';

/** Publisher puts no text in a gap beside a line or a shape that is less wide than this. */
export const NARROWEST = 9;
/** Where a shape is in the way of a line, counted from the corner of the first column. */
export interface Obstacle {
	/** Which part of a line the shape covers; undefined where it is not in the way. */
	readonly cover: (top: number, bottom: number) => Span | undefined;
	/** Sides on which text goes on; `none` leaves the whole line free. */
	readonly side: 'both' | 'left' | 'right' | 'largest' | 'none';
}

/** Parts of a line from `left` to `right` that the shapes leave free. */
function freeParts(left: number, right: number, top: number, bottom: number, obstacles: readonly Obstacle[]): Span[] {
	let parts: Span[] = [{ left, right }];
	for (const { cover, side } of obstacles) {
		const covered = cover(top, bottom);
		if (!covered || covered.right <= left || covered.left >= right) continue;
		let [from, to] = [covered.left, covered.right];
		const only = side === 'largest' ? (from - left >= right - to ? 'left' : 'right') : side;
		if (only === 'left' || only === 'none') to = right;
		if (only === 'right' || only === 'none') from = left;
		parts = parts.flatMap((part) => (to <= part.left || from >= part.right ? [part] : [{ left: part.left, right: from }, { left: to, right: part.right }].filter((item) => item.right > item.left)));
	}
	return parts.filter((part) => part.right - part.left >= NARROWEST || (part.left === left && part.right === right));
}
/** A column at `across` whose text runs around the obstacles. */
export function areaAround(across: number, width: number, height: number, obstacles: readonly Obstacle[]): TextArea {
	return {
		height,
		spans: (top, tall) => (Number.isFinite(top) ? freeParts(across, across + width, top, top + tall, obstacles).map(({ left, right }) => ({ left: left - across, right: right - across })) : [{ left: 0, right: width }]),
		// Publisher tries again half a line lower.
		below: (top, tall) => (top < height ? top + tall / 2 : undefined),
	};
}
