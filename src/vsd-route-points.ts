/** Right-angled path between two connection points of shapes.
 *
 * Visio leaves both sides straight for 3/16 inch and keeps that distance from both shapes. Between
 * those ends it takes the shortest path with the fewest bends along the lines at that distance.
 * Where two such paths are equally good, one line lies near the first shape or near the second, and
 * `isNearFirst` says which it takes. Everything else is not known.
 *
 * The rules were found on some thousand connectors that Visio 16 drew. All 932 that it drew
 * afterwards agree with them. A point inside a shape is left straight through the shape: on the side that
 * its direction leads away from, or that it is close to, or else on the side with the shortest path. */
import { vsdBoxRoute, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';
import { vsdLoosePath } from './vsd-route-loose.js';
import { vsdEndAtWhole } from './vsd-route-sides.js';
import { mayVsdPathChange, vsdFewestCorners, vsdMazeRoute } from './vsd-route-maze.js';

type Point = VsdRoutePoint;

/** Side of a shape: bottom, right, top or left. */
export type VsdSide = 'B' | 'R' | 'T' | 'L';

export interface VsdSidePoint {
	/** Upright box around the shape. */
	readonly box: VsdBox;
	readonly point: Point;
	readonly side: VsdSide;
}

const STUB = 0.1875;
/** What a bend costs, in inches of line. A path that is best only for one of these is not certain. */
const BENDS = [0.25, 0.2, 0.3] as const;
/** Shapes closer than this take other paths. */
const GAP = 0.4;
/** Lines closer than this may be merged or changed in other ways. */
const LINES = 0.18;
const EPSILON = 1e-6;
/** How much longer than the shortest path those through the other sides must be. */
const CLEAR = 0.4;
/** Paths are equally long within this. */
const LEVEL = 1e-3;
const SIDES = ['B', 'R', 'T', 'L'] as const;
/** Steps to the right, up, left and down. */
const STEPS = [[1, 0], [0, 1], [-1, 0], [0, -1]] as const;
const DIRECTION: Record<VsdSide, number> = { R: 0, T: 1, L: 2, B: 3 };
const isUpright = (side: VsdSide): boolean => side === 'T' || side === 'B';
const near = (a: number, b: number): boolean => Math.abs(a - b) < EPSILON;

const inflate = ({ left, right, bottom, top }: VsdBox): VsdBox => ({
	left: left - STUB,
	right: right + STUB,
	bottom: bottom - STUB,
	top: top + STUB,
});

/** Different places in order. */
function places(values: readonly number[]): number[] {
	return [...values].sort((a, b) => a - b).filter((value, i, all) => !i || value - all[i - 1]! > EPSILON);
}

/** Path without repeated points and points on a straight line. */
function corners(points: readonly Point[]): Point[] {
	const result: Point[] = [];
	for (const point of points) {
		const last = result.at(-1);
		if (last && near(last.x, point.x) && near(last.y, point.y)) continue;
		const before = result.at(-2);
		if (last && before && ((near(before.x, last.x) && near(last.x, point.x)) || (near(before.y, last.y) && near(last.y, point.y)))) {
			result.pop();
		}
		result.push(point);
	}
	return result;
}

/** All paths of least cost; more than `MOST` are cut off. */
const MOST = 3;
interface BestPaths {
	readonly paths: Point[][];
	readonly cost: number;
}
function bestPaths(from: VsdSidePoint, to: VsdSidePoint, bend: number): BestPaths {
	const boxes = [inflate(from.box), inflate(to.box)] as const;
	const [leave, enter] = [DIRECTION[from.side], DIRECTION[to.side]];
	const stub = ({ point: { x, y }, side }: VsdSidePoint, { left, right, bottom, top }: VsdBox): Point =>
		({ B: { x, y: bottom }, R: { x: right, y }, T: { x, y: top }, L: { x: left, y } })[side];
	const [start, goal] = [stub(from, boxes[0]!), stub(to, boxes[1]!)];
	const xs = places([start.x, goal.x, ...boxes.flatMap(({ left, right }) => [left, right])]);
	const ys = places([start.y, goal.y, ...boxes.flatMap(({ bottom, top }) => [bottom, top])]);
	const isBlocked = (a: Point, b: Point): boolean => boxes.some(({ left, right, bottom, top }) =>
		Math.min(a.x, b.x) < right - EPSILON && Math.max(a.x, b.x) > left + EPSILON &&
		Math.min(a.y, b.y) < top - EPSILON && Math.max(a.y, b.y) > bottom + EPSILON);
	const indexOf = ({ x, y }: Point, direction: number): number =>
		(xs.findIndex((value) => near(value, x)) * ys.length + ys.findIndex((value) => near(value, y))) * 4 + direction;
	const count = xs.length * ys.length * 4;
	const costs = new Array<number>(count).fill(Infinity);
	const earlier: number[][] = Array.from({ length: count }, () => []);
	const done = new Set<number>();
	const pointAt = (node: number): Point => {
		const place = node >> 2;
		return { x: xs[Math.floor(place / ys.length)]!, y: ys[place % ys.length]! };
	};
	const first = indexOf(start, leave);
	costs[first] = 0;
	for (;;) {
		let node = -1;
		costs.forEach((cost, i) => {
			if (!done.has(i) && cost < (node < 0 ? Infinity : costs[node]!)) node = i;
		});
		if (node < 0) break;
		done.add(node);
		const [here, direction] = [pointAt(node), node & 3];
		const place = node >> 2;
		STEPS.forEach(([dx, dy], turn) => {
			if (turn === ((direction + 2) & 3)) return;
			const [column, row] = [Math.floor(place / ys.length) + dx, (place % ys.length) + dy];
			if (column < 0 || row < 0 || column >= xs.length || row >= ys.length) return;
			const there = { x: xs[column]!, y: ys[row]! };
			if (isBlocked(here, there)) return;
			const cost = costs[node]! + Math.abs(there.x - here.x) + Math.abs(there.y - here.y) + (turn === direction ? 0 : bend);
			const next = (column * ys.length + row) * 4 + turn;
			if (cost < costs[next]! - EPSILON) {
				costs[next] = cost;
				earlier[next] = [node];
			} else if (cost < costs[next]! + EPSILON) earlier[next]!.push(node);
		});
	}
	const arrive = (enter + 2) & 3;
	const ends = [0, 1, 2, 3].filter((direction) => direction !== enter).map((direction) => {
		const node = indexOf(goal, direction);
		return { node, cost: costs[node]! + (direction === arrive ? 0 : bend) };
	});
	const least = Math.min(...ends.map(({ cost }) => cost));
	const paths = new Map<string, Point[]>();
	const walk = (node: number, tail: readonly Point[]): void => {
		if (paths.size > MOST) return;
		const points = [pointAt(node), ...tail];
		if (node !== first) {
			for (const previous of earlier[node]!) walk(previous, points);
			return;
		}
		const path = corners([from.point, ...points, to.point]);
		paths.set(path.map(({ x, y }) => `${x.toFixed(6)} ${y.toFixed(6)}`).join(), path);
	};
	if (least < Infinity) for (const { node, cost } of ends) if (cost < least + EPSILON) walk(node, []);
	const away = (a: Point, b: Point): number => Math.abs(a.x - b.x) + Math.abs(a.y - b.y);
	return { paths: [...paths.values()], cost: least + away(from.point, start) + away(goal, to.point) };
}

const isSamePath = (a: readonly Point[], b: readonly Point[]): boolean =>
	a.length === b.length && a.every((point, i) => near(point.x, b[i]!.x) && near(point.y, b[i]!.y));

/** Line that lies elsewhere in two paths of the same form. */
function movedLine(a: readonly Point[], b: readonly Point[]): { readonly axis: 'x' | 'y'; readonly index: number } | undefined {
	if (a.length !== b.length) return undefined;
	for (let index = 1; index < a.length; index++) {
		for (const axis of ['x', 'y'] as const) {
			const [p, q, r, s] = [a[index - 1]![axis], a[index]![axis], b[index - 1]![axis], b[index]![axis]];
			if (near(p, q) && near(r, s) && Math.abs(p - r) > EPSILON) return { axis, index };
		}
	}
	return undefined;
}

/** Width of an avenue and a block with the spacing that pages have from the start. */
const FAR = 0.625;
const shorterOf = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);

/** Whether the line that could lie at either shape lies at the first one; undefined where no rule held.
 * `line` is its direction, its place in the path and the number of lines, `x3/4` for an upright third
 * of four. */
function isNearFirst(from: VsdSidePoint, to: VsdSidePoint, line: string): boolean | undefined {
	const [a, b] = [from.box, to.box];
	const sides = from.side + to.side;
	const commonX = Math.min(a.right, b.right) - Math.max(a.left, b.left);
	const commonY = Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom);
	const facing = 0.1 * (shorterOf(a) + shorterOf(b));
	const [centreA, centreB] = [(a.left + a.right) / 2, (b.left + b.right) / 2];
	if (isUpright(from.side) !== isUpright(to.side)) {
		if (isUpright(from.side)) return line === 'x3/4' ? true : line === 'y2/4' ? false : undefined;
		if (line === 'y3/4') return commonX > 0.4 ? true : commonX < 0 ? false : undefined;
		if (line === 'x2/4') return commonY < 0 ? true : commonY > 0.5 ? false : undefined;
		return undefined;
	}
	switch (`${sides} ${line}`) {
		case 'LL x2/5':
		case 'RR x2/5':
		case 'TT y2/5':
		case 'BB y2/5':
		case 'LR x2/3':
		case 'RL x2/3':
			return true;
		case 'LL x4/5':
		case 'RR x4/5':
		case 'TT y4/5':
		case 'BB y4/5':
		case 'RL y3/5':
			return false;
		case 'BT x3/5':
			return Math.abs(centreB - centreA) > 0.405 || undefined;
		case 'TB x3/5':
			return (commonX < -0.05 && (centreB > centreA + 0.405 || commonY < -0.405)) || undefined;
		case 'BT y2/3':
		case 'TB y2/3':
			return commonX < facing - FAR - LEVEL || undefined;
		case 'LR y3/5': {
			if (b.bottom + b.top < a.bottom + a.top) return false;
			const [before, behind] = [a.right - b.left + 2 * STUB, b.right - a.right];
			if (before > 0.03 && behind > 0.03) return true;
			return before < -0.03 || behind < -0.03 ? false : undefined;
		}
		default:
			return undefined;
	}
}

/** Whether the line out of the first shape passes the second one closely, beside a stretch that both
 * have in common. Visio then takes a longer path in some places that look like the others. */
function isUncertain(from: VsdSidePoint, to: VsdSidePoint): boolean {
	const upright = from.side === 'T' || from.side === 'B';
	if (upright === (to.side === 'T' || to.side === 'B')) return false;
	const across = ({ left, right, bottom, top }: VsdBox): readonly [number, number] => (upright ? [left, right] : [bottom, top]);
	const along = ({ left, right, bottom, top }: VsdBox): number => (upright ? bottom + top : left + right);
	const [[low, high], [first, last]] = [across(from.box), across(to.box)];
	const [leave, enter] = upright ? [from.point.x, to.point.x] : [from.point.y, to.point.y];
	if (Math.min(high, last) - Math.max(low, first) < 0.1) return false;
	if (leave > first - STUB && leave < last + STUB) return false;
	const isAhead = along(to.box) > along(from.box) === (from.side === 'T' || from.side === 'R');
	const isAway = enter > leave === (to.side === 'T' || to.side === 'R');
	return isAhead === isAway;
}

/** A point that a connector is glued to, with the side through which it is left, unless it lies inside the
 * shape and has no direction of its own. */
export type VsdGluedPoint = Omit<VsdSidePoint, 'side'> & Partial<Pick<VsdSidePoint, 'side'>>;

/** Side through which a connector leaves a point with a direction. The direction leads into the shape. */
export function sideOfVsdDirection({ x, y }: Point): VsdSide | undefined {
	const [across, up] = [Math.abs(x), Math.abs(y)];
	if (Math.abs(across - up) < 1e-3 * Math.max(across, up)) return undefined;
	if (across > up) return x > 0 ? 'L' : 'R';
	return y > 0 ? 'B' : 'T';
}

/** Share of the width or height of a shape: a point nearer to a side belongs to that side. */
const EDGE = 1 / 6;

/** The side that a point inside a shape belongs to: the nearest by its share of the size; undefined for a
 * point in the middle, and `null` where rounding decides. */
function edgeOf({ box, point }: VsdGluedPoint): VsdSide | undefined | null {
	const [width, height] = [box.right - box.left, box.top - box.bottom];
	const shares: Record<VsdSide, number> = {
		B: (point.y - box.bottom) / height,
		R: (box.right - point.x) / width,
		T: (box.top - point.y) / height,
		L: (point.x - box.left) / width,
	};
	const [first, second] = [...SIDES].sort((a, b) => shares[a] - shares[b]) as [VsdSide, VsdSide];
	if (Math.abs(shares[first] - EDGE) < 1e-4) return null;
	if (shares[first] > EDGE) return undefined;
	return shares[second] - shares[first] < 1e-4 ? null : first;
}

/** Path from a point to a whole shape that lies ahead of its side and beside it: straight out, and with
 * one bend to the middle of the shape. Elsewhere no rule for the side that Visio takes was found. */
export function vsdPointBend(from: VsdGluedPoint, to: VsdBox): Point[] | undefined {
	const { box, point } = from;
	const side = from.side ?? edgeOf(from);
	if (!side) return undefined;
	const middle = { x: (to.left + to.right) / 2, y: (to.bottom + to.top) / 2 };
	const beside = to.left >= box.right || to.right <= box.left;
	const above = to.bottom >= box.top;
	if (!beside || !(above || to.top <= box.bottom)) return undefined;
	const right = to.left >= box.right;
	if (side === 'T' || side === 'B') {
		if (above !== (side === 'T')) return undefined;
		return [point, { x: point.x, y: middle.y }, { x: right ? to.left : to.right, y: middle.y }];
	}
	if (right !== (side === 'R')) return undefined;
	return [point, { x: middle.x, y: point.y }, { x: middle.x, y: above ? to.bottom : to.top }];
}

/** The usual `LineToNode`. */
const BEYOND = 0.125;

/** From a point inside a whole shape the connector goes out past the side ahead, along it to its middle and back. Where
 * the two shapes share less than a tenth of their shorter sides on an axis Visio goes other ways. */
function outAndBack({ box: own, point, side }: VsdSidePoint, box: VsdBox): Point[] | undefined {
	const least = 0.1 * (shorterOf(own) + shorterOf(box)) - EPSILON;
	if (Math.min(own.right - box.left, box.right - own.left, own.top - box.bottom, box.top - own.bottom) < least) return undefined;
	const end = middleOf(box, side);
	const axis = isUpright(side) ? 'x' : 'y';
	if (near(point[axis], end[axis])) return [point, end];
	const out = side === 'T' || side === 'R' ? BEYOND : -BEYOND;
	return axis === 'x'
		? [point, { x: point.x, y: end.y + out }, { x: end.x, y: end.y + out }, end]
		: [point, { x: end.x + out, y: point.y }, { x: end.x + out, y: end.y }, end];
}
const isWithin = (box: VsdBox, { x, y }: Point): boolean =>
	x > box.left + EPSILON && x < box.right - EPSILON && y > box.bottom + EPSILON && y < box.top - EPSILON;

const boxOf = ({ x, y }: Point): VsdBox => ({ left: x, right: x, bottom: y, top: y });

/** Path between a point and a whole shape, given from the point; undefined where it is not known which side of
 * the shape Visio takes. `isBegin` tells whether the connector begins at the point. */
export function vsdPointToShape(from: VsdGluedPoint, to: VsdBox, isBegin: boolean): Point[] | undefined {
	const bend = vsdPointBend(from, to);
	const side = from.side ?? edgeOf(from);
	if (side && isWithin(to, from.point) && isOnSide(from, side)) return outAndBack({ ...from, side }, to);
	if (bend || !side || !isOnSide(from, side)) return bend;
	const end = { ...from, side };
	// Where a connector from a shape without a size leaves straight out of the side, the shape itself does not matter.
	const point = boxOf(from.point);
	const route = isBegin ? vsdBoxRoute(point, to) : vsdBoxRoute(to, point);
	const path = route && (isBegin ? [...route.path] : [...route.path].reverse());
	if (path && isUpright(side) === near(path[0]!.x, path[1]!.x)) {
		const step = isUpright(side) ? path[1]!.y - path[0]!.y : path[1]!.x - path[0]!.x;
		if (path.length <= 3 && step > 0 === (side === 'T' || side === 'R')) return route.known ? path : undefined;
	}
	const other = vsdEndAtWhole(end, to, isBegin);
	if (other === null) return undefined;
	const known = other && (isBegin ? vsdMazeRoute(end, other, []) : vsdMazeRoute(other, end, [])?.reverse());
	if (known) return known;
	const beside = bendBeside(end, to);
	if (beside !== undefined) return beside ?? undefined;
	if (isBegin) return side === 'T' ? undefined : aroundOwn(end, to, isBelowLeft(side, path) ? undefined : SHORTER);
	// Beside a taller shape such a connector comes out of the near side.
	if (side === 'B') return isBesideLevel(end.box, to) ? undefined : aroundOwn(end, to, MUCH_SHORTER, false);
	return path && !isUpright(side) ? throughNearSide(end, to, path) : undefined;
}

/** Whether a connector would go down and into the left of the other shape if its point on the left of a shape had no
 * shape. Then it always goes around to that side. */
function isBelowLeft(side: VsdSide, plain: readonly Point[] | undefined): boolean {
	const [first, bend, last] = plain ?? [];
	return side === 'L' && plain?.length === 3 && near(first!.x, bend!.x) && bend!.y < first!.y && bend!.x < last!.x;
}

const isBesideLevel = (a: VsdBox, b: VsdBox): boolean => a.bottom < b.top - EPSILON && b.bottom < a.top - EPSILON;

/** The least room that a line keeps from the shape that it leaves. */
const LEAST_ROOM = 0.125;
/** A shape that ends nearer before the side than this was not seen to leave the usual rules alone. */
const LEAST_PAST = 0.15;

/** One bend to a shape beside the point's one that reaches past its side: to the middle of what lies past it.
 * `null` where that part is too small, and undefined where there is none. */
function bendBeside({ box, point, side }: VsdSidePoint, to: VsdBox): Point[] | null | undefined {
	const upright = isUpright(side);
	const after = upright ? to.left >= box.right : to.bottom >= box.top;
	if (!after && !(upright ? to.right <= box.left : to.top <= box.bottom)) return undefined;
	const forward = side === 'T' || side === 'R';
	const edge = { B: box.bottom, R: box.right, T: box.top, L: box.left }[side];
	const [low, high] = upright ? [to.bottom, to.top] : [to.left, to.right];
	const [near, far] = forward ? [low - edge, high - edge] : [edge - high, edge - low];
	if (near >= 0 || far < -LEAST_PAST) return undefined;
	// With less room Visio goes another way, not always the shortest.
	if (far / 2 < LEAST_ROOM + LEVEL) return null;
	const at = edge + (forward ? far : -far) / 2;
	return upright
		? [point, { x: point.x, y: at }, { x: after ? to.left : to.right, y: at }]
		: [point, { x: at, y: point.y }, { x: at, y: after ? to.bottom : to.top }];
}

/** Middle of a side. */
const middleOf = (box: VsdBox, side: VsdSide): Point => ({
	x: side === 'L' ? box.left : side === 'R' ? box.right : (box.left + box.right) / 2,
	y: side === 'B' ? box.bottom : side === 'T' ? box.top : (box.bottom + box.top) / 2,
});

/** How far a shape over or under the point's one may reach past it. Visio left one through another place that
 * reached 0.83 inch past it. */
const MOST_PAST = 0.7;

/** Path of a connector that begins at a shape and ends at a point on the left or right of another, away from
 * the first: through the side that it would take if the point had no shape, where that is shorter than around. */
function throughNearSide(from: VsdSidePoint, to: VsdBox, plain: readonly Point[]): Point[] | undefined {
	const [before, last] = plain.slice(-2) as [Point, Point];
	if (plain.length !== 3 || !near(before.x, last.x)) return undefined;
	const side: VsdSide = before.y > last.y ? 'T' : 'B';
	// A shape that lies over or under a part of the point's one and reaches far past it can be left through the
	// middle of what lies past it.
	const isBeside = to.right < from.box.left || to.left > from.box.right;
	const past = from.side === 'L' ? to.right - from.box.right : from.box.left - to.left;
	if (!isBeside && past > MOST_PAST) return undefined;
	const end = { box: to, point: middleOf(to, side), side };
	const [way, around] = [vsdFewestCorners(end, from), vsdFewestCorners({ box: to, point: middleOf(to, from.side), side: from.side }, from)];
	if (way?.corners !== 3 || around?.corners !== 2 || around.length < way.length + SURELY_SHORTER) return undefined;
	return vsdMazeRoute(end, from, [])?.reverse();
}

/** How much shorter the way to the same side of the other shape must be than one to a side next to it. */
const SHORTER = 0.1;
/** The same for the near side: once Visio went around although that was 0.12 longer. */
const SURELY_SHORTER = 0.16;
/** The same for a connector that ends at the point. */
const MUCH_SHORTER = 0.6;

/** Path out of a side, around the shape and to the same side of the other one, which lies behind that side. It
 * ends in the middle of the part of the side that has nothing of the first shape beside it. Without `shorter` it may
 * be longer than the way to another side. */
function aroundOwn(from: VsdSidePoint, to: VsdBox, shorter: number | undefined, isBegin = true): Point[] | undefined {
	const { box, side } = from;
	const upright = isUpright(side);
	const [low, high, first, last] = upright ? [to.left, to.right, box.left, box.right] : [to.bottom, to.top, box.bottom, box.top];
	const apart = Math.max(first - high, low - last);
	if (apart > -LEVEL && apart < 2 * STUB + LEVEL) return undefined;
	// The other shape reaches past this one on both sides: which part it takes was not found.
	if (first > low - LEVEL && last < high + LEVEL) return undefined;
	const isPartly = apart < 0 && first <= low !== last >= high;
	const at = !isPartly ? (low + high) / 2 : first <= low ? (last + high) / 2 : (low + first) / 2;
	const wayTo = (way: VsdSide) => vsdFewestCorners(from, { box: to, point: middleOf(to, way), side: way });
	const own = wayTo(side);
	if (own?.corners !== 2) return undefined;
	const isShorter = SIDES.every((way) => {
		if (way === side || shorter === undefined) return true;
		const other = wayTo(way);
		return !other || (other.corners > 1 && (way === OPPOSITE[side] || other.length > own.length + shorter));
	});
	if (!isShorter) return undefined;
	const middle = middleOf(to, side);
	const end = { box: to, point: upright ? { ...middle, x: at } : { ...middle, y: at }, side };
	return isBegin ? vsdMazeRoute(from, end, []) : vsdMazeRoute(end, from, [])?.reverse();
}

const OPPOSITE: Record<VsdSide, VsdSide> = { B: 'T', T: 'B', L: 'R', R: 'L' };

/** Side through which a connector leaves a point in the middle of a shape. The shortest path decides; of
 * equally short ones Visio takes the one with fewer bends, or one that is upright at this end.
 * `isBegin` tells whether the connector begins at this point. */
function middleSide(inner: VsdGluedPoint, outer: VsdSidePoint, isBegin: boolean): VsdSide | undefined {
	const [bend] = BENDS;
	const ways = SIDES.map((side) => {
		const end = { box: inner.box, point: inner.point, side };
		const { paths, cost } = isBegin ? bestPaths(end, outer, bend) : bestPaths(outer, end, bend);
		const bends = paths[0] ? paths[0].length - 2 : 0;
		return { side, bends, length: cost - bend * bends };
	});
	const least = Math.min(...ways.map(({ length }) => length));
	const equal = ways.filter(({ length }) => length < least + LEVEL).sort((a, b) => a.bends - b.bends);
	const clearance = Math.min(...ways.map(({ length }) => (length < least + LEVEL ? Infinity : length - least)));
	const same = outer.side;
	const kinds = equal.map(({ side, bends }) => bends + (side === same ? 'same' : side === OPPOSITE[same] ? 'opposite' : 'across')).join();
	switch (kinds) {
		case '1across,2opposite':
		case '1across':
			return equal[0]!.side;
		case '2opposite':
			return clearance > CLEAR ? equal[0]!.side : undefined;
		case '3across':
			return isBegin || clearance < CLEAR ? undefined : equal[0]!.side;
		case '2same':
			return isBegin && isUpright(same) && clearance > CLEAR ? same : undefined;
		case '2same,3across': {
			const across = equal[1]!.side;
			// Beside a point at the left or right the last digits of Visio's numbers decide in some places.
			if (!isUpright(same)) return undefined;
			const [a, b] = [inner.box, outer.box];
			const gap = same === 'T' ? b.bottom - a.top : a.bottom - b.top;
			if (isBegin) return gap > -0.1 ? same : gap < -1 ? across : undefined;
			return gap < 0.2 ? same : gap > 0.8 ? across : undefined;
		}
		default:
			return undefined;
	}
}

/** Path of the connector, if Visio is known to draw it that way. */
export function vsdPointRoute(from: VsdGluedPoint, to: VsdGluedPoint): Point[] | undefined {
	const [leave, enter] = [from.side ?? edgeOf(from), to.side ?? edgeOf(to)];
	if (leave === null || enter === null) return undefined;
	const [first, last] = [leave && { ...from, side: leave }, enter && { ...to, side: enter }];
	if (first && last) return sideRoute(first, last);
	if (last) {
		const side = middleSide(from, last, true);
		return side && sideRoute({ ...from, side }, last);
	}
	const side = first && middleSide(to, first, false);
	return side && sideRoute(first, { ...to, side });
}

/** Path between two points on the outlines of their shapes, around `obstacles`; undefined where Visio is not
 * known to draw it. */
export function vsdPointDetour(from: VsdGluedPoint, to: VsdGluedPoint, obstacles: readonly VsdBox[], spacing: VsdRouteSpacing): Point[] | undefined {
	const [leave, enter] = [from.side ?? edgeOf(from), to.side ?? edgeOf(to)];
	if (!leave || !enter || !isOnSide(from, leave) || !isOnSide(to, enter)) return undefined;
	const path = vsdMazeRoute({ ...from, side: leave }, { ...to, side: enter }, obstacles, spacing);
	return path && !isBesideOther(path, [from.box, to.box], obstacles, spacing) ? path : undefined;
}

/** Whether a line keeps its distance from a third shape and from neither of the two that are joined. Visio often went
 * another way then. */
function isBesideOther(path: readonly Point[], ends: readonly VsdBox[], obstacles: readonly VsdBox[], { avenueSize }: VsdRouteSpacing): boolean {
	const isBeside = (boxes: readonly VsdBox[], axis: 'x' | 'y', at: number): boolean => boxes.some((box) => {
		const [low, high] = axis === 'x' ? [box.left, box.right] : [box.bottom, box.top];
		const pad = avenueSize[axis] / 2;
		return Math.abs(at - low + pad) < 1e-4 || Math.abs(at - high - pad) < 1e-4;
	});
	return path.slice(1, -2).some((point, i) => {
		const axis = Math.abs(point.x - path[i + 2]!.x) < EPSILON ? 'x' : 'y';
		return !isBeside(ends, axis, point[axis]) && isBeside(obstacles, axis, point[axis]);
	});
}

/** The same past other shapes that are not near it. */
export function vsdPointPast(from: VsdGluedPoint, to: VsdGluedPoint, spacing: VsdRouteSpacing): Point[] | undefined {
	const [leave, enter] = [from.side ?? edgeOf(from), to.side ?? edgeOf(to)];
	const path = vsdPointDetour(from, to, [], spacing);
	return path && leave && enter && !mayVsdPathChange({ side: leave }, { side: enter }, path.length - 2) ? path : undefined;
}

/** Path from a point on the outline of a shape to an end that is not glued. */
export function vsdPointToFree(from: VsdGluedPoint, end: Point, isBegin: boolean): Point[] | undefined {
	const side = from.side ?? edgeOf(from);
	return side && isOnSide(from, side) ? vsdLoosePath({ ...from, side }, end, isBegin) : undefined;
}

/** Whether a point lies on the side of its shape that the connector leaves. */
export function isVsdPointOutside(at: VsdGluedPoint): boolean {
	const side = at.side ?? edgeOf(at);
	return !!side && isOnSide(at, side);
}

const isOnSide = ({ box, point }: VsdGluedPoint, side: VsdSide): boolean =>
	Math.abs({ B: point.y - box.bottom, R: point.x - box.right, T: point.y - box.top, L: point.x - box.left }[side]) < EPSILON;

function sideRoute(from: VsdSidePoint, to: VsdSidePoint): Point[] | undefined {
	const [a, b] = [from.box, to.box];
	if (Math.max(b.left - a.right, a.left - b.right, b.bottom - a.top, a.bottom - b.top) < GAP) return undefined;
	if (isUncertain(from, to)) return undefined;
	const lines = (values: readonly number[]): boolean => places(values).every((value, i, all) => !i || value - all[i - 1]! >= LINES);
	const [p, q] = [inflate(a), inflate(b)];
	if (!lines([from.point.x, to.point.x, p.left, p.right, q.left, q.right])) return undefined;
	if (!lines([from.point.y, to.point.y, p.bottom, p.top, q.bottom, q.top])) return undefined;
	const [paths, ...others] = BENDS.map((bend) => bestPaths(from, to, bend).paths) as [Point[][], ...Point[][][]];
	if (others.some((other) => other.length !== paths.length || !other.every((path) => paths.some((item) => isSamePath(item, path))))) return undefined;
	const [one, two] = paths;
	if (paths.length === 1) return one;
	const line = paths.length === 2 ? movedLine(one!, two!) : undefined;
	if (!line) return undefined;
	const { axis, index } = line;
	const first = isNearFirst(from, to, `${axis}${index}/${one!.length - 1}`);
	if (first === undefined) return undefined;
	const middle = axis === 'x' ? (a.left + a.right) / 2 : (a.bottom + a.top) / 2;
	const distance = (path: readonly Point[]): number => Math.abs(path[index]![axis] - middle);
	return distance(one!) < distance(two!) === first ? one : two;
}
