/** Connectors that Visio does not lead anew when a shape moves: `ConFixedCode` 1 to 3. The end follows the shape,
 * and the line beside it is made longer or moved. Measured with Visio 16 (test/fixtures/vsd/page-events.json). */
import type { VsdBox, VsdRoutePoint, VsdRouteSpacing } from './vsd-route-boxes.js';
import { vsdWakeOf, type VsdWake } from './vsd-route-wake.js';

const EPSILON = 1e-6;

/** The path after one of its ends moved by `step`. */
export function stretchVsdPath(path: readonly VsdRoutePoint[], end: 'begin' | 'end', step: VsdRoutePoint): VsdRoutePoint[] {
	const points = end === 'begin' ? [...path] : [...path].reverse();
	const [first, next, ...rest] = points as [VsdRoutePoint, VsdRoutePoint, ...VsdRoutePoint[]];
	const level = Math.abs(first.y - next.y) < EPSILON;
	const moved = { x: first.x + step.x, y: first.y + step.y };
	const follow = level ? { x: next.x, y: next.y + step.y } : { x: next.x + step.x, y: next.y };
	let stretched: VsdRoutePoint[];
	if (rest.length) stretched = [moved, follow, ...rest];
	else if (Math.abs(level ? step.y : step.x) < EPSILON) stretched = [moved, next];
	else {
		// A straight line gets a step in the middle of where it was.
		const middle = level ? (first.x + next.x) / 2 : (first.y + next.y) / 2;
		stretched = level
			? [moved, { x: middle, y: moved.y }, { x: middle, y: next.y }, next]
			: [moved, { x: moved.x, y: middle }, { x: next.x, y: middle }, next];
	}
	return end === 'begin' ? stretched : stretched.reverse();
}

/** Limits for the shortest line at an end of a kept path, less than 0 where it goes back over the shape: up to
 * the first one Visio leads the connector anew, from the second one it keeps the path. */
type Limits = readonly [led: number, kept: number];
const POINT: Limits = [-0.185, 0.02];
const LIMITS: ReadonlyMap<number, Limits> = new Map([[2, [-0.13, 0.015]], [3, [-0.16, 0.017]], [4, [-0.045, 0.02]]]);
/** The same for the end that did not move, where the path has a single corner. */
const STILL: Limits = [0.12, 0.21];
/** A smaller step in a straight line was not always drawn. */
const LEAST_STEP = 0.02;
/** With other corners only paths with longer lines were measured. */
const LEAST_LINE = 0.25;

/** Whether Visio keeps the path with the codes 1 and 3 after an end moved; undefined where that is not known. */
export function isVsdPathKept(
	before: readonly VsdRoutePoint[],
	after: readonly VsdRoutePoint[],
	/** The end that moved. */
	end: 'begin' | 'end',
	/** Whether an end is glued to a connection point. */
	hasPoint: boolean,
): boolean | undefined {
	const steps = (path: readonly VsdRoutePoint[]) => path.slice(1).map((point, i) => ({ x: point.x - path[i]!.x, y: point.y - path[i]!.y }));
	const [was, is] = [steps(before), steps(after)];
	/** Length of a line in the direction that it had; a straight line that got a step has the same one at both ends. */
	const along = ({ x, y }: VsdRoutePoint, old: VsdRoutePoint): number => (x * old.x + y * old.y) / Math.hypot(old.x, old.y);
	const ends = Math.min(along(is[0]!, was[0]!), along(is.at(-1)!, was.at(-1)!));
	if (before.length === 2 && after.length === 4 && Math.hypot(is[1]!.x, is[1]!.y) < LEAST_STEP) return undefined;
	const limits = hasPoint && before.length !== 4 ? undefined : hasPoint ? POINT : LIMITS.get(before.length);
	if (!limits) return is.every((step, i) => (was.length === is.length ? along(step, was[i]!) : Infinity) >= LEAST_LINE) && ends >= LEAST_LINE || undefined;
	const within = (length: number, [led, kept]: Limits): boolean | undefined => length <= led ? false : length >= kept ? true : undefined;
	if (before.length !== 3) return within(ends, limits);
	const [first, last] = [along(is[0]!, was[0]!), along(is[1]!, was[1]!)];
	const answers = [within(end === 'begin' ? first : last, limits), within(end === 'begin' ? last : first, STILL)];
	return answers.includes(false) ? false : answers.includes(undefined) ? undefined : true;
}

/** Distance between two places of a shape that decides whether they are apart, with the doubt around 0. */
const APART = 0.01;
/** Up to the first of these steps along an axis Visio kept such a line in all samples, from the second in none. */
const STEPS = [0.61, 0.69] as const;

/** What a shape that moves does to a connector with code 1 that is not glued to it: Visio leads it anew when the
 * shape comes nearer than an avenue is wide, but not after a small step or when its old and new place overlap. */
export function wakeOfKeptVsdLine(
	path: readonly VsdRoutePoint[],
	before: VsdBox | undefined,
	after: VsdBox | undefined,
	spacing: VsdRouteSpacing,
): VsdWake {
	if (!before || !after) return vsdWakeOf(path, before, after, spacing, 'node') === 'stays' ? 'stays' : 'unsure';
	const wake = vsdWakeOf(path, undefined, after, spacing);
	const apart = Math.max(before.left - after.right, after.left - before.right, before.bottom - after.top, after.bottom - before.top);
	const step = Math.max(Math.abs(after.left - before.left), Math.abs(after.right - before.right),
		Math.abs(after.bottom - before.bottom), Math.abs(after.top - before.top));
	if (wake === 'stays' || apart < -APART || step < STEPS[0]) return 'stays';
	return apart > APART && step > STEPS[1] ? wake : 'unsure';
}
