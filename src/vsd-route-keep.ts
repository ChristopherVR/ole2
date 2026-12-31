/** Connectors that Visio does not lead anew when a shape moves: `ConFixedCode` 1 to 3. The end follows the shape,
 * and the line beside it is made longer or moved. Measured with Visio 16 (test/fixtures/vsd/kept-paths.json). */
import type { VsdRoutePoint } from './vsd-route-boxes.js';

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

/** The shortest line that surely stays. */
const LEAST = 0.25;

/** Whether Visio surely keeps the path with the codes 1 and 3: each line goes the way that it went, and is long enough. */
export function isVsdPathKept(before: readonly VsdRoutePoint[], after: readonly VsdRoutePoint[]): boolean {
	const steps = (path: readonly VsdRoutePoint[]) => path.slice(1).map((point, i) => ({ x: point.x - path[i]!.x, y: point.y - path[i]!.y }));
	const [was, is] = [steps(before), steps(after)];
	if (was.length !== is.length) return was.length === 1;
	return is.every(({ x, y }, i) => x * was[i]!.x + y * was[i]!.y > 0 && Math.abs(x) + Math.abs(y) >= LEAST);
}
