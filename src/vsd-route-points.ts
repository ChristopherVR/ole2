/** Right-angled path between two connection points on the sides of shapes.
 *
 * Visio leaves both sides straight for 3/16 inch and keeps that distance from both shapes. Between
 * those ends it takes the shortest path with the fewest bends along the lines at that distance.
 * Where two such paths are equally good, one line lies near the first shape or near the second, and
 * `isNearFirst` says which it takes. Everything else is not known.
 *
 * The rules were found on some thousand connectors that Visio 16 drew. All 932 that it drew
 * afterwards agree with them. */
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';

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
/** Steps to the right, up, left and down. */
const STEPS = [[1, 0], [0, 1], [-1, 0], [0, -1]] as const;
const DIRECTION: Record<VsdSide, number> = { R: 0, T: 1, L: 2, B: 3 };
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
function bestPaths(from: VsdSidePoint, to: VsdSidePoint, bend: number): Point[][] {
	const boxes = [inflate(from.box), inflate(to.box)];
	const [leave, enter] = [DIRECTION[from.side], DIRECTION[to.side]];
	const stub = ({ x, y }: Point, direction: number): Point => ({ x: x + STEPS[direction]![0] * STUB, y: y + STEPS[direction]![1] * STUB });
	const [start, goal] = [stub(from.point, leave), stub(to.point, enter)];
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
	return [...paths.values()];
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

/** Whether the line that could lie at either shape lies at the first one; undefined where no rule held.
 * `line` is its direction, its place in the path and the number of lines, `x3/4` for an upright third
 * of four. */
function isNearFirst(from: VsdSidePoint, to: VsdSidePoint, line: string): boolean | undefined {
	const [a, b] = [from.box, to.box];
	const sides = from.side + to.side;
	const commonX = Math.min(a.right, b.right) - Math.max(a.left, b.left);
	const commonY = Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom);
	const [centreA, centreB] = [(a.left + a.right) / 2, (b.left + b.right) / 2];
	const upright = (side: VsdSide): boolean => side === 'T' || side === 'B';
	if (upright(from.side) !== upright(to.side)) {
		if (upright(from.side)) return line === 'x3/4' ? true : line === 'y2/4' ? false : undefined;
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
			return commonX < -0.575 || undefined;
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

/** Path from a point to a whole shape that lies ahead of its side and beside it: straight out, and with
 * one bend to the middle of the shape. Elsewhere no rule for the side that Visio takes was found. */
export function vsdPointBend({ box, point, side }: VsdSidePoint, to: VsdBox): Point[] | undefined {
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

/** Path of the connector, if Visio is known to draw it that way. */
export function vsdPointRoute(from: VsdSidePoint, to: VsdSidePoint): Point[] | undefined {
	const [a, b] = [from.box, to.box];
	if (Math.max(b.left - a.right, a.left - b.right, b.bottom - a.top, a.bottom - b.top) < GAP) return undefined;
	if (isUncertain(from, to)) return undefined;
	const lines = (values: readonly number[]): boolean => places(values).every((value, i, all) => !i || value - all[i - 1]! >= LINES);
	const [p, q] = [inflate(a), inflate(b)];
	if (!lines([from.point.x, to.point.x, p.left, p.right, q.left, q.right])) return undefined;
	if (!lines([from.point.y, to.point.y, p.bottom, p.top, q.bottom, q.top])) return undefined;
	const [paths, ...others] = BENDS.map((bend) => bestPaths(from, to, bend)) as [Point[][], ...Point[][][]];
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
