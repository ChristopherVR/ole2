/** Which connectors Visio leads anew after a shape moved that they are not glued to.
 *
 * The rule comes from 800 moves of a shape in Visio 16 and was checked on 1,500 others, among them turned
 * shapes, ellipses, groups, new sizes and shapes with a connector of their own. */
import { isUsualVsdSpacing } from './vsd-route.js';
import type { VsdBox, VsdRoutePoint, VsdRouteSpacing } from './vsd-route-boxes.js';
import { vsdPathBoxes } from './vsd-route-lanes.js';

/** A connector is free to change when a shape goes away that was closer to it than this. */
const LEFT = 0.1875;
/** Around both limits samples a few 1/10,000 inch apart went either way. */
const UNSURE = 0.002;
const TOUCH = 0.001;
const SHORT = 0.6;

export type VsdWake = 'stays' | 'wakes' | 'unsure';

/** By how much a box must grow on every side to reach the path; negative where they overlap. */
function gapOf(path: readonly VsdRoutePoint[], box: VsdBox): number {
	return Math.min(...vsdPathBoxes(path).map((line) =>
		Math.max(line.left - box.right, box.left - line.right, line.bottom - box.top, box.bottom - line.top)));
}

/** What a shape that connectors avoid does to a path when it leaves one place and comes to another. */
export function vsdWakeOf(
	path: readonly VsdRoutePoint[],
	before: VsdBox | undefined,
	after: VsdBox | undefined,
	spacing: VsdRouteSpacing,
): VsdWake {
	const left = before ? gapOf(path, before) : Infinity;
	const entered = after ? gapOf(path, after) : Infinity;
	const { x, y } = spacing.avenueSize;
	const room = Math.max(x, y);
	if (left > LEFT + UNSURE && entered > room + UNSURE && isUsualVsdSpacing(spacing)) return 'stays';
	if (!isUsualVsdSpacing(spacing)) return Math.min(left, entered) > Math.max(room, LEFT) + UNSURE ? 'stays' : 'unsure';
	return left < LEFT - UNSURE || entered < room - UNSURE ? 'wakes' : 'unsure';
}

/** Whether a connector with a free end keeps its path when the shape at one of its ends goes away: of 500
 * such, one changed, whose last line was 0.41 inch long. */
export function staysWithoutVsdShape(
	path: readonly VsdRoutePoint[],
	/** Ends that are glued to a shape. */
	glued: number,
	before: VsdBox,
	after: VsdBox | undefined,
	spacing: VsdRouteSpacing,
): boolean {
	if (after && vsdWakeOf(path, undefined, after, spacing) !== 'stays') return false;
	const ends = [path[0]!, path.at(-1)!];
	const touches = ends.some((end) => Math.abs(gapOf([end, end], before)) < TOUCH);
	const last = [[path[0]!, path[1]!], [path.at(-1)!, path.at(-2)!]] as const;
	return touches && (!glued || path.length < 3 || last.every(([a, b]) => Math.hypot(a.x - b.x, a.y - b.y) > SHORT));
}
