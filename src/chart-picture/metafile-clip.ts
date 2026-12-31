/**
 * Clip regions of metafiles as a choice of outlines: a place can be seen when
 * it lies inside all outlines of at least one entry. That needs no boolean
 * operations on polygons, and any program can draw it.
 *
 * @module chart-picture/metafile-clip
 */

import { joined, type Point } from './emf-canvas.js';

export interface ClipOutline {
	readonly points: readonly Point[];
	/** Parts that the outline runs around twice belong to the inside. */
	readonly winding?: boolean;
}
/** Undefined where everything can be seen; an empty list where nothing can. */
export type Clip = readonly (readonly ClipOutline[])[] | undefined;
export type ClipMode = 'and' | 'or' | 'xor' | 'exclude' | 'complement' | 'replace';

const FAR = 1e6;
const MAX_CHOICES = 16;
const MAX_OUTLINES = 12;
const AROUND: readonly Point[] = [[-FAR, -FAR], [FAR, -FAR], [FAR, FAR], [-FAR, FAR]];

/** Everything outside an outline. */
const beyond = ({ points }: ClipOutline): ClipOutline => ({ points: joined([AROUND, points]) });
export const clipOf = (points: readonly Point[], winding = false): Clip => (points.length < 3 ? [] : [[winding ? { points, winding } : { points }]]);

function both(a: Clip, b: Clip): Clip {
	if (!a) return b;
	if (!b) return a;
	return a.flatMap((one) => b.map((other) => [...one, ...other].slice(-MAX_OUTLINES))).slice(0, MAX_CHOICES);
}
const without = (clip: Clip): Clip => (clip ? clip.reduce<Clip>((left, choice) => both(left, choice.map((outline) => [beyond(outline)])), undefined) : []);
function either(a: Clip, b: Clip): Clip {
	if (!a || !b) return undefined;
	// Parts that belong to both are drawn once where that is simple.
	const rest = a.length === 1 && a[0]!.length === 1 ? both(b, without(a))! : b;
	return [...a, ...rest].slice(0, MAX_CHOICES);
}
export function combined(old: Clip, next: Clip, mode: ClipMode): Clip {
	switch (mode) {
		case 'and': return both(old, next);
		case 'or': return either(old, next);
		case 'exclude': return both(old, without(next));
		case 'complement': return both(next, without(old));
		case 'xor': {
			if (!old) return without(next);
			if (!next) return without(old);
			const [a, b] = [old[0]?.[0], next[0]?.[0]];
			if (old.length === 1 && next.length === 1 && old[0]!.length === 1 && next[0]!.length === 1 && !a!.winding && !b!.winding) return [[{ points: joined([a!.points, b!.points]) }]];
			return [...both(old, without(next))!, ...both(next, without(old))!].slice(0, MAX_CHOICES);
		}
		default: return next;
	}
}
export const movedClip = (clip: Clip, dx: number, dy: number): Clip => clip?.map((choice) => choice.map((outline) => ({ ...outline, points: outline.points.map(([x, y]): Point => [x + dx, y + dy]) })));
