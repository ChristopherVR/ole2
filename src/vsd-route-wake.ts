/** Which connectors Visio leads anew after a shape moved that they are not glued to.
 *
 * The rule comes from 800 moves of a shape in Visio 16 and was checked on 1,500 others, among them turned
 * shapes, ellipses, groups, new sizes and shapes with a connector of their own. */
import type { VsdBox, VsdRoutePoint, VsdRouteSpacing } from './vsd-route-boxes.js';
import { vsdPathBoxes } from './vsd-route-lanes.js';

/** Around the limits samples a few 1/10,000 inch apart went either way. */
const UNSURE = 0.002;
const TOUCH = 0.001;
const SHORT = 0.6;

export type VsdWake = 'stays' | 'wakes' | 'unsure';

/** By how much a box must grow on every side to reach the path; negative where they overlap. */
function gapOf(path: readonly VsdRoutePoint[], box: VsdBox): number {
	return Math.min(...vsdPathBoxes(path).map((line) =>
		Math.max(line.left - box.right, box.left - line.right, line.bottom - box.top, box.bottom - line.top)));
}

/** Whether a box that grows by `room` on every side reaches the path; undefined at the very limit. */
function isWithin(path: readonly VsdRoutePoint[], box: VsdBox | undefined, room: VsdRoutePoint): boolean | undefined {
	if (!box) return false;
	const past = Math.min(...vsdPathBoxes(path).map((line) => Math.max(
		line.left - box.right - room.x, box.left - line.right - room.x,
		line.bottom - box.top - room.y, box.bottom - line.top - room.y)));
	return Math.abs(past) < UNSURE ? undefined : past < 0;
}

/** How far a shape reaches that goes away: an avenue when connectors no longer avoid it by itself, one and a
 * half times the room that lines keep from shapes when it is deleted or gets another size, and the smaller of
 * that and half an avenue when it moves. */
export type VsdLeavingReach = 'avenue' | 'node' | 'half' | 'unsure';

/** What a shape that connectors avoid does to a path when it leaves one place and comes to another. A path
 * changes when a shape comes nearer than an avenue is wide. */
export function vsdWakeOf(
	path: readonly VsdRoutePoint[],
	before: VsdBox | undefined,
	after: VsdBox | undefined,
	{ avenueSize, lineToNode }: VsdRouteSpacing,
	reach: VsdLeavingReach = 'half',
): VsdWake {
	const node = { x: lineToNode.x * 1.5, y: lineToNode.y * 1.5 };
	const half = { x: Math.min(avenueSize.x / 2, node.x), y: Math.min(avenueSize.y / 2, node.y) };
	const left = (way: VsdLeavingReach): boolean | undefined =>
		isWithin(path, before, way === 'avenue' ? avenueSize : way === 'node' ? node : half);
	const leaves = reach !== 'unsure' ? left(reach) : left('half') === left('node') ? left('half') : undefined;
	const ways = [leaves, isWithin(path, after, avenueSize)];
	return ways.includes(true) ? 'wakes' : ways.includes(undefined) ? 'unsure' : 'stays';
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
