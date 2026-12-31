/** Connectors between two shapes that lie well over each other, in other styles than right-angled.
 * Measured with Visio 16; how many samples there are is in docs/limitations.md. */
import { isUsualVsdSpacing, VSD_USUAL_SPACING, vsdBoxRoute, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';

/** Share of the shorter sides of both shapes that they must have in common, across and along. */
const FACING = 0.1;
const EPSILON = 1e-6;
/** Close to that limit no samples were taken. */
const DOUBT = 0.002;
const STRAIGHT = 2;
/** Tree and simple styles: always around the right side. */
const RIGHT_SIDE = new Set([17, 18, 19, 20, 21, 22]);

/** Organization charts, flowcharts and trees. */
const FLOW = new Set([3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14, 15]);
/** Distance of a line from the shapes. */
const PAD = 3 / 16;
/** Between sides that are nearly level no rule was found. */
const LEVEL = 0.05;

/** Whether both shapes share enough of their width and of their height. */
function isWellOver(a: VsdBox, b: VsdBox): boolean {
	const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
	const least = FACING * (shorter(a) + shorter(b)) + DOUBT;
	return Math.min(a.right, b.right) - Math.max(a.left, b.left) >= least && Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom) >= least;
}

/** Where the ways around two sides are nearly as long, Visio did not always take the shorter one. */
const NEARER = 0.1;

/** Whether a path around one side is clearly shorter than around the others. */
function isClearlyNearest(a: VsdBox, b: VsdBox, path: readonly VsdRoutePoint[]): boolean {
	const [across, up] = [Math.abs(middleX(a) - middleX(b)), Math.abs(middleY(a) - middleY(b))];
	const lengths = { right: Math.abs(a.right - b.right) + up, left: Math.abs(a.left - b.left) + up, top: Math.abs(a.top - b.top) + across, bottom: Math.abs(a.bottom - b.bottom) + across };
	const [start, next] = path as [VsdRoutePoint, VsdRoutePoint];
	const side = Math.abs(start.y - next.y) < EPSILON ? (next.x > start.x ? 'right' : 'left') : next.y > start.y ? 'top' : 'bottom';
	return (Object.keys(lengths) as (keyof typeof lengths)[]).every((name) => name === side || lengths[name] >= lengths[side] + NEARER);
}

/** Path that Visio draws; undefined where it is not known. */
export function vsdOverlapPath(
	a: VsdBox,
	b: VsdBox,
	style: number,
	spacing: VsdRouteSpacing = VSD_USUAL_SPACING,
): readonly VsdRoutePoint[] | undefined {
	if (!isWellOver(a, b)) return undefined;
	if (style === STRAIGHT) {
		// Around the nearest side, as right-angled ones.
		const route = vsdBoxRoute(a, b, spacing);
		return route?.known && isClearlyNearest(a, b, route.path) ? route.path : undefined;
	}
	if (FLOW.has(style)) return isUsualVsdSpacing(spacing) ? aroundCorner(a, b) : undefined;
	if (!RIGHT_SIDE.has(style)) return undefined;
	const x = Math.max(a.right, b.right) + Math.min(spacing.avenueSize.x / 3, spacing.lineToNode.x);
	const [from, to] = [(a.bottom + a.top) / 2, (b.bottom + b.top) / 2];
	if (Math.abs(from - to) < EPSILON) return undefined;
	return [{ x: a.right, y: from }, { x, y: from }, { x, y: to }, { x: b.right, y: to }];
}

type Side = 0 | 1 | 2 | 3;
/** Right, top, left and bottom: the sides from and to which a connector goes around a corner. */
const CORNERS: readonly (readonly [Side, Side])[] = [[0, 1], [1, 2], [2, 3], [3, 0]];
const SIDES: readonly Side[] = [0, 1, 2, 3];
const isUpright = (side: Side): boolean => side === 1 || side === 3;
const middleX = (box: VsdBox): number => (box.left + box.right) / 2;
const middleY = (box: VsdBox): number => (box.bottom + box.top) / 2;
const middleOf = (box: VsdBox, side: Side): VsdRoutePoint =>
	isUpright(side) ? { x: middleX(box), y: side === 1 ? box.top : box.bottom } : { x: side === 0 ? box.right : box.left, y: middleY(box) };
/** The line beside a side of a shape. */
const beside = (box: VsdBox, side: Side): number => [box.right + PAD, box.top + PAD, box.left - PAD, box.bottom - PAD][side]!;

/** Path around one corner, where only one pair of sides has its middles free; undefined elsewhere. */
function aroundCorner(a: VsdBox, b: VsdBox): VsdRoutePoint[] | undefined {
	const isFree = (box: VsdBox, other: VsdBox, side: Side, room: number): boolean => {
		const { x, y } = middleOf(box, side);
		return x <= other.left - room + EPSILON || x >= other.right + room - EPSILON || y <= other.bottom - room + EPSILON || y >= other.top + room - EPSILON;
	};
	const free = (room: number) => CORNERS.filter(([from, to]) => isFree(a, b, from, room) && isFree(b, a, to, room));
	const [corner, ...others] = free(PAD);
	if (!corner || others.length || free(0).length > 1) return undefined;
	if ((['left', 'right', 'bottom', 'top'] as const).some((side) => Math.abs(a[side] - b[side]) < LEVEL)) return undefined;
	const [from, to] = corner;
	if (isPartlyCovered(b, a, to) || hasShortWay(a, b)) return undefined;
	const [start, end] = [middleOf(a, from), middleOf(b, to)];
	const [first, second] = [beside(a, from), beside(b, to)];
	return isUpright(from)
		? [start, { x: start.x, y: first }, { x: second, y: first }, { x: second, y: end.y }, end]
		: [start, { x: first, y: start.y }, { x: first, y: second }, { x: end.x, y: second }, end];
}

/** Whether a part of a side lies in the other shape. */
function isPartlyCovered(box: VsdBox, other: VsdBox, side: Side): boolean {
	const { x, y } = middleOf(box, side);
	return isUpright(side)
		? y > other.bottom - EPSILON && y < other.top + EPSILON && box.left < other.right && box.right > other.left
		: x > other.left - EPSILON && x < other.right + EPSILON && box.bottom < other.top && box.top > other.bottom;
}

/** Whether a line with one bend, or one with a step, joins two middles without crossing a shape. */
function hasShortWay(a: VsdBox, b: VsdBox): boolean {
	const isClear = (path: readonly VsdRoutePoint[]): boolean => path.slice(1).every((to, i) => {
		const from = path[i]!;
		return [a, b].every((box) =>
			Math.min(from.x, to.x) >= box.right - EPSILON || Math.max(from.x, to.x) <= box.left + EPSILON ||
			Math.min(from.y, to.y) >= box.top - EPSILON || Math.max(from.y, to.y) <= box.bottom + EPSILON);
	});
	const leaves = (point: VsdRoutePoint, next: VsdRoutePoint, side: Side): boolean =>
		[next.x > point.x, next.y > point.y, next.x < point.x, next.y < point.y][side]!;
	return SIDES.some((from) => SIDES.some((to) => {
		if (from === to) return false;
		const [start, end] = [middleOf(a, from), middleOf(b, to)];
		if (isUpright(from) !== isUpright(to)) {
			const bend = isUpright(from) ? { x: start.x, y: end.y } : { x: end.x, y: start.y };
			return leaves(start, bend, from) && leaves(end, bend, to) && isClear([start, bend, end]);
		}
		const [x, y] = [(start.x + end.x) / 2, (start.y + end.y) / 2];
		return isClear(isUpright(from) ? [start, { x: start.x, y }, { x: end.x, y }, end] : [start, { x, y: start.y }, { x, y: end.y }, end]);
	}));
}
