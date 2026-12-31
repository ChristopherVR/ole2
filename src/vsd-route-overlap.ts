/** Connectors between two shapes that lie over each other, in other styles than right-angled, and straight ones between
 * oblique shapes.
 * Measured with Visio 16; how many samples there are is in docs/limitations.md. */
import { isUsualVsdSpacing, sharedLength, VSD_USUAL_SPACING, vsdBoxRoute, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';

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
/** Between middles that are nearly level no rule was found. */
const LEVEL = 0.05;

const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);

/** How much two shapes share on an axis. */
const shared = (a: VsdBox, b: VsdBox, low: 'left' | 'bottom', high: 'right' | 'top'): number => sharedLength([a[low], a[high]], [b[low], b[high]]);

/** Whether both shapes share enough of their width and of their height. */
function isWellOver(a: VsdBox, b: VsdBox): boolean {
	const least = FACING * (shorter(a) + shorter(b)) + DOUBT;
	return shared(a, b, 'left', 'right') >= least && shared(a, b, 'bottom', 'top') >= least;
}

/** Whether a point lies outside a shape. */
const isOutside = (box: VsdBox, { x, y }: VsdRoutePoint): boolean =>
	x < box.left - EPSILON || x > box.right + EPSILON || y < box.bottom - EPSILON || y > box.top + EPSILON;

/** Where a line from a point on the outline of a shape through it leaves it again; the point itself if it does not. */
function leave(box: VsdBox, from: VsdRoutePoint, to: VsdRoutePoint): VsdRoutePoint {
	if (!isOutside(box, to)) return from;
	const [dx, dy] = [to.x - from.x, to.y - from.y];
	const share = (d: number, low: number, high: number): number => (Math.abs(d) < EPSILON ? 1 : (d > 0 ? high : low) / d);
	const along = Math.max(0, Math.min(1, share(dx, box.left - from.x, box.right - from.x), share(dy, box.bottom - from.y, box.top - from.y)));
	return { x: from.x + along * dx, y: from.y + along * dy };
}

/** Visio joins the corners of oblique shapes, but not where that line is within a degree of level or upright. */
const FLAT = Math.tan(Math.PI / 180);
/** The samples nearest to that slope lie 0.0002 below and 0.00003 above it. */
const FLAT_DOUBT = 2e-5;

/** Straight line between two shapes that do not face each other; undefined where it is not known. */
export function vsdObliqueLine(a: VsdBox, b: VsdBox): readonly VsdRoutePoint[] | undefined {
	const least = FACING * (shorter(a) + shorter(b)) - EPSILON;
	const [shareX, shareY] = [shared(a, b, 'left', 'right'), shared(a, b, 'bottom', 'top')];
	const [dx, dy] = [middleX(b) - middleX(a), middleY(b) - middleY(a)];
	const [right, up]: [Side, Side] = [dx > 0 ? 0 : 2, dy > 0 ? 1 : 3];
	const [left, down] = [((right + 2) % 4) as Side, ((up + 2) % 4) as Side];
	if (shareX < -EPSILON && shareY < -EPSILON) {
		const slope = Math.max(shareX, shareY) / Math.min(shareX, shareY);
		if (slope > FLAT + FLAT_DOUBT) return [corner(a, right, up), corner(b, left, down)];
		if (slope > FLAT - FLAT_DOUBT) return undefined;
	}
	// Between shapes that touch along an edge Visio draws lines without a length, or along that edge.
	if (Math.max(shareX, shareY) > EPSILON && Math.min(Math.abs(shareX), Math.abs(shareY)) <= EPSILON) return undefined;
	// Of shapes that lie over each other only the sides that just overlap are joined.
	const isOver = shareX > EPSILON && shareY > EPSILON;
	const pairs: readonly (readonly [Side, Side])[] =
		isOver && shareY >= least ? [[right, left]] : isOver && shareX >= least ? [[up, down]] : [[right, left], [up, down], [right, down], [up, left]];
	if ((Math.abs(dx) < LEVEL && pairs[0]![0] === right) || (Math.abs(dy) < LEVEL && pairs[0]![0] === up)) return undefined;
	const [nearest, next] = pairs
		.map(([first, last]) => {
			const [from, to] = [middleOf(a, first), middleOf(b, last)];
			// Nor is it known along an edge.
			const isEdge = [first, last].some((side) => Math.abs(isUpright(side) ? to.y - from.y : to.x - from.x) < 1e-4);
			return { from, to, isEdge, length: Math.hypot(to.x - from.x, to.y - from.y) };
		})
		.sort((p, q) => p.length - q.length);
	if (nearest!.isEdge || (next && next.length - nearest!.length < 1e-4)) return undefined;
	const { from, to } = nearest!;
	// Of a line that starts into its shape only what lies outside is drawn.
	const start = leave(a, from, to);
	const end = leave(b, to, start);
	return Math.hypot(end.x - start.x, end.y - start.y) < DOUBT ? undefined : [start, end];
}

/** Path that Visio draws; undefined where it is not known. */
export function vsdOverlapPath(
	a: VsdBox,
	b: VsdBox,
	style: number,
	spacing: VsdRouteSpacing = VSD_USUAL_SPACING,
): readonly VsdRoutePoint[] | undefined {
	if (style === STRAIGHT) {
		const least = FACING * (shorter(a) + shorter(b)) - EPSILON;
		const [narrowX, narrowY] = [shared(a, b, 'left', 'right') < least, shared(a, b, 'bottom', 'top') < least];
		if (narrowX || narrowY) return vsdObliqueLine(a, b);
		// Around the nearest side, as right-angled ones.
		const route = vsdBoxRoute(a, b, spacing);
		return route?.known ? route.path : undefined;
	}
	if (!isWellOver(a, b)) return undefined;
	if (FLOW.has(style)) return isUsualVsdSpacing(spacing) ? aroundCorner(a, b) : undefined;
	if (!RIGHT_SIDE.has(style)) return undefined;
	const x = Math.max(a.right, b.right) + Math.min(spacing.avenueSize.x / 3, spacing.lineToNode.x);
	const [from, to] = [(a.bottom + a.top) / 2, (b.bottom + b.top) / 2];
	return [{ x: a.right, y: from }, { x, y: from }, { x, y: to }, { x: b.right, y: to }];
}

type Side = 0 | 1 | 2 | 3;
/** Right, top, left and bottom: the sides from and to which a connector goes around a corner. Visio takes the first of
 * these pairs that is free. */
const CORNERS: readonly (readonly [Side, Side])[] = [[3, 0], [1, 2], [2, 3], [0, 1]];
/** The other shape may stick out this far beside the first and the second line before they keep their distance from it.
 * Just below that no lines were measured. */
const FIRST_MOST = PAD / 3;
const SECOND_MOST = (2 * PAD) / 3;
const NEAR = 0.007;
const isUpright = (side: Side): boolean => side === 1 || side === 3;
const middleX = (box: VsdBox): number => (box.left + box.right) / 2;
const middleY = (box: VsdBox): number => (box.bottom + box.top) / 2;
const middleOf = (box: VsdBox, side: Side): VsdRoutePoint =>
	isUpright(side) ? { x: middleX(box), y: side === 1 ? box.top : box.bottom } : { x: side === 0 ? box.right : box.left, y: middleY(box) };
const corner = (box: VsdBox, side: Side, end: Side): VsdRoutePoint => ({ x: side === 0 ? box.right : box.left, y: end === 1 ? box.top : box.bottom });
/** The line beside a side of a shape. */
const beside = (box: VsdBox, side: Side): number => [box.right + PAD, box.top + PAD, box.left - PAD, box.bottom - PAD][side]!;

/** Path around the first corner with sides whose middles are free; undefined where that is not certain. */
function aroundCorner(a: VsdBox, b: VsdBox): VsdRoutePoint[] | undefined {
	const isFree = (box: VsdBox, other: VsdBox, side: Side, room: number): boolean => {
		const { x, y } = middleOf(box, side);
		return x <= other.left - room + EPSILON || x >= other.right + room - EPSILON || y <= other.bottom - room + EPSILON || y >= other.top + room - EPSILON;
	};
	const free = (room: number) => CORNERS.filter(([from, to]) => isFree(a, b, from, room) && isFree(b, a, to, room));
	const [turn] = free(PAD);
	// Of a corner before it with less room than that it is not known whether it is taken.
	if (!turn || free(0)[0] !== turn) return undefined;
	const [from, to] = turn;
	const [start, middle] = [middleOf(a, from), middleOf(b, to)];
	const bend = isUpright(from) ? { x: start.x, y: middle.y } : { x: middle.x, y: start.y };
	// Where one bend is enough no rule was found for the place at which the line ends.
	if (leaves(start, bend, from) && leaves(middle, bend, to) && isClear([start, bend, middle], [a, b])) return undefined;
	const reach = (side: Side, box: VsdBox): number => beside(box, side) * (side < 2 ? 1 : -1);
	const isWithin = (box: VsdBox, side: Side, p: number, q: number): boolean => {
		const [low, high] = isUpright(side) ? [box.left, box.right] : [box.bottom, box.top];
		return Math.min(p, q) < high - EPSILON && Math.max(p, q) > low + EPSILON;
	};
	/** A line beside `own`, or beside `other` if that lies in its way and sticks out too far. */
	const lane = (side: Side, own: VsdBox, other: VsdBox, p: number, q: number, most: number): number | undefined => {
		const out = reach(side, other) - reach(side, own);
		if (!isWithin(other, side, p, q)) return beside(own, side);
		if (out > most - NEAR && out < most - EPSILON) return undefined;
		return beside(out < most - EPSILON ? own : other, side);
	};
	const along = (point: VsdRoutePoint, side: Side): number => (isUpright(side) ? point.x : point.y);
	const first = lane(from, a, b, along(start, from), beside(b, to), FIRST_MOST);
	if (first === undefined) return undefined;
	// Past the first shape the line ends in the middle of what that leaves free of the side; short of it either was seen.
	const isCut = isPartlyCovered(b, a, to);
	if (isCut && !isWithin(a, to, first, along(middle, to))) return undefined;
	const end = isCut ? freeMiddleOf(b, a, to) : middle;
	const second = lane(to, b, a, first, along(end, to), SECOND_MOST);
	if (second === undefined) return undefined;
	return isUpright(from)
		? [start, { x: start.x, y: first }, { x: second, y: first }, { x: second, y: end.y }, end]
		: [start, { x: first, y: start.y }, { x: first, y: second }, { x: end.x, y: second }, end];
}

/** Middle of the part of a side around its middle that the other shape leaves free. */
function freeMiddleOf(box: VsdBox, other: VsdBox, side: Side): VsdRoutePoint {
	const { x, y } = middleOf(box, side);
	return isUpright(side)
		? { x: x > other.right ? (other.right + box.right) / 2 : (box.left + other.left) / 2, y }
		: { x, y: y > other.top ? (other.top + box.top) / 2 : (box.bottom + other.bottom) / 2 };
}

/** Whether a part of a side lies in the other shape. */
function isPartlyCovered(box: VsdBox, other: VsdBox, side: Side): boolean {
	const { x, y } = middleOf(box, side);
	return isUpright(side)
		? y > other.bottom + EPSILON && y < other.top - EPSILON && box.left < other.right && box.right > other.left
		: x > other.left + EPSILON && x < other.right - EPSILON && box.bottom < other.top && box.top > other.bottom;
}

/** Whether a line from a point to the next one goes away from that side. */
const leaves = (point: VsdRoutePoint, next: VsdRoutePoint, side: Side): boolean =>
	[next.x > point.x, next.y > point.y, next.x < point.x, next.y < point.y][side]!;

/** Whether a path crosses none of the shapes. */
const isClear = (path: readonly VsdRoutePoint[], boxes: readonly VsdBox[]): boolean => path.slice(1).every((to, i) => {
	const from = path[i]!;
	return boxes.every((box) =>
		Math.min(from.x, to.x) >= box.right - EPSILON || Math.max(from.x, to.x) <= box.left + EPSILON ||
		Math.min(from.y, to.y) >= box.top - EPSILON || Math.max(from.y, to.y) <= box.bottom + EPSILON);
});
