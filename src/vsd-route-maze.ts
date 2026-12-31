/** Right-angled path from one side of a shape to a side of another one, around both and around what lies between.
 *
 * Visio looks for this path on the lines that run at a fixed distance (`pad`) from all shapes. It takes the
 * shortest one, and one with more corners only if that saves some length. Among equally good ones the choice
 * depends on the two sides and on where the shapes lie; `isEarly` has the cases for which a rule was found.
 *
 * The rules were found on about 3,000 connectors that Visio 16 drew. Every place at which samples did not agree
 * with them is left out: the result is `undefined` there. */
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';

type Point = VsdRoutePoint;

/** An end of a connector on the outline of `box`. */
export interface VsdMazeEnd {
	readonly box: VsdBox;
	readonly point: Point;
	readonly side: 'B' | 'R' | 'T' | 'L';
}

/** Distance of the lines from the shapes with the spacing that pages have from the start. */
export const VSD_MAZE_PAD = 0.1875;
const EPSILON = 1e-6;
/** More shapes than this near one connector are not looked at. */
const MOST_BOXES = 24;
const MOST_CORNERS = 8;
/** More equally good paths than this are not told apart. */
const MOST_PATHS = 12;
/** A line can move to another one nearby if it keeps this distance from all shapes. */
const CLEAR = 1 / 16;
/** Shapes closer than two pads halve them. */
const CLOSE = 0.375;
/** Room around both ends in which the path is looked for at first. */
const AREA = 2;
/** The most that Visio pays for fewer corners. */
const DETOUR = 1.7;

const STEPS = [[1, 0], [0, 1], [-1, 0], [0, -1]] as const;
const DIRECTION = { R: 0, T: 1, L: 2, B: 3 } as const;

const OPPOSITE = { R: 'L', L: 'R', T: 'B', B: 'T' } as const;

const inflate = ({ left, right, bottom, top }: VsdBox, by: number): VsdBox =>
	({ left: left - by, right: right + by, bottom: bottom - by, top: top + by });
const isSame = (a: number, b: number): boolean => Math.abs(a - b) < EPSILON;
const shorterOf = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
const isUpright = (a: Point, b: Point): boolean => isSame(a.x, b.x);
const lengthOf = (path: readonly Point[]): number =>
	path.reduce((sum, { x, y }, i) => sum + (i ? Math.abs(x - path[i - 1]!.x) + Math.abs(y - path[i - 1]!.y) : 0), 0);

/** Different places in order. */
const places = (values: readonly number[]): number[] =>
	[...values].sort((a, b) => a - b).filter((value, i, all) => !i || value - all[i - 1]! > EPSILON);

const crosses = (a: Point, b: Point, { left, right, bottom, top }: VsdBox): boolean =>
	Math.min(a.x, b.x) < right - EPSILON && Math.max(a.x, b.x) > left + EPSILON &&
	Math.min(a.y, b.y) < top - EPSILON && Math.max(a.y, b.y) > bottom + EPSILON;

/** Path without repeated points and points on a straight line. */
function cornersOf(points: readonly Point[]): Point[] {
	const result: Point[] = [];
	for (const point of points) {
		const last = result.at(-1);
		if (last && isSame(last.x, point.x) && isSame(last.y, point.y)) continue;
		const before = result.at(-2);
		if (last && before && ((isUpright(before, last) && isUpright(last, point)) || (isSame(before.y, last.y) && isSame(last.y, point.y)))) result.pop();
		result.push(point);
	}
	return result;
}

/** Whether a path keeps `clear` from all shapes, and does not run through those that it joins. */
function isFree(path: readonly Point[], boxes: readonly VsdBox[], clear: number): boolean {
	return path.every((point, i) => !i || !boxes.some((box, k) => {
		const isOwn = (k === 0 && i === 1) || (k === 1 && i === path.length - 1);
		return crosses(path[i - 1]!, point, isOwn ? box : inflate(box, clear));
	}));
}

interface Shortest {
	readonly corners: number;
	readonly length: number;
	readonly paths: readonly Point[][];
}

/** The shortest paths for each number of corners, as far as more corners make them shorter. */
function shortestPaths(from: VsdMazeEnd, to: VsdMazeEnd, pads: readonly VsdBox[], pad: number): Shortest[] {
	const stub = ({ point, side }: VsdMazeEnd): Point => {
		const [dx, dy] = STEPS[DIRECTION[side]];
		return { x: point.x + dx * pad, y: point.y + dy * pad };
	};
	const [start, goal] = [stub(from), stub(to)];
	const xs = places([start.x, goal.x, ...pads.flatMap(({ left, right }) => [left, right])]);
	const ys = places([start.y, goal.y, ...pads.flatMap(({ bottom, top }) => [bottom, top])]);
	const rows = ys.length;
	const count = xs.length * rows;
	const placeOf = ({ x, y }: Point): number =>
		xs.findIndex((value) => Math.abs(value - x) < 2 * EPSILON) * rows + ys.findIndex((value) => Math.abs(value - y) < 2 * EPSILON);
	const pointOf = (place: number): Point => ({ x: xs[Math.floor(place / rows)]!, y: ys[place % rows]! });
	/** Length of the step in each direction, 0 where there is none. */
	const steps = STEPS.map(() => new Float64Array(count));
	for (let place = 0; place < count; place++) {
		const here = pointOf(place);
		for (const direction of [0, 1] as const) {
			if (direction ? place % rows === rows - 1 : place + rows >= count) continue;
			const next = place + (direction ? 1 : rows);
			const there = pointOf(next);
			if (pads.some((box) => crosses(here, there, box))) continue;
			const length = there.x - here.x + there.y - here.y;
			steps[direction]![place] = length;
			steps[direction + 2]![next] = length;
		}
	}
	const [first, last] = [placeOf(start) * 4 + DIRECTION[from.side], placeOf(goal) * 4 + ((DIRECTION[to.side] + 2) & 3)];
	const outside = 2 * pad;
	const layers: { readonly cost: Float64Array; readonly earlier: (number[] | undefined)[] }[] = [];
	const result: Shortest[] = [];
	for (let corners = 0; corners <= MOST_CORNERS; corners++) {
		const cost = new Float64Array(count * 4).fill(Infinity);
		const earlier = new Array<number[] | undefined>(count * 4);
		/** Nodes from the layer before are marked by adding their number once more. */
		const reach = (node: number, value: number, previous: number): void => {
			if (value < cost[node]! - EPSILON) {
				cost[node] = value;
				earlier[node] = [previous];
			} else if (value < cost[node]! + EPSILON) earlier[node]?.push(previous);
		};
		const before = layers.at(-1)?.cost;
		if (!before) cost[first] = 0;
		else {
			for (let node = 0; node < before.length; node++) {
				if (before[node] === Infinity) continue;
				for (const turn of [1, 3]) reach((node & ~3) | ((node + turn) & 3), before[node]!, node + count * 4);
			}
		}
		for (let direction = 0; direction < 4; direction++) {
			const offset = [rows, 1, -rows, -1][direction]!;
			const forward = direction < 2;
			for (let i = 0; i < count; i++) {
				const place = forward ? i : count - 1 - i;
				const step = steps[direction]![place]!;
				const node = place * 4 + direction;
				if (step && cost[node]! < Infinity) reach((place + offset) * 4 + direction, cost[node]! + step, node);
			}
		}
		layers.push({ cost, earlier });
		const length = cost[last]! + outside;
		if (length === Infinity || result.some((other) => length > other.length - EPSILON)) continue;
		const paths = new Map<string, Point[]>();
		let visits = 0;
		const walk = (layer: number, node: number, tail: readonly Point[]): void => {
			if (paths.size > MOST_PATHS || ++visits > 5000) return;
			const points = [pointOf(node >> 2), ...tail];
			if (!layer && node === first) {
				const path = cornersOf([from.point, ...points, to.point]);
				if (path.length - 2 === corners) paths.set(path.map(({ x, y }) => `${x.toFixed(6)} ${y.toFixed(6)}`).join(), path);
				return;
			}
			for (const previous of layers[layer]!.earlier[node] ?? []) {
				if (previous >= count * 4) walk(layer - 1, previous - count * 4, points);
				else walk(layer, previous, points);
			}
		};
		walk(corners, last, []);
		if (paths.size && paths.size <= MOST_PATHS && visits <= 5000) result.push({ corners, length, paths: [...paths.values()] });
		else if (paths.size) return [];
	}
	return result;
}

/** Whether a value is above a limit; undefined within `doubt` of it, where samples show both. */
const isAbove = (value: number, limit: number, doubt: number): boolean | undefined =>
	(Math.abs(value - limit) < doubt ? undefined : value > limit);

/** Whether all or any of some conditions hold, as far as that is known. */
const all = (...values: readonly (boolean | undefined)[]): boolean | undefined =>
	(values.includes(false) ? false : values.includes(undefined) ? undefined : true);
const any = (...values: readonly (boolean | undefined)[]): boolean | undefined =>
	(values.includes(true) ? true : values.includes(undefined) ? undefined : false);
const not = (value: boolean | undefined): boolean | undefined => (value === undefined ? undefined : !value);

/** Whether the path turns at the first of the places where line `line` of equally good paths could end;
 * undefined where no rule was found. The limits are where the choices of Visio change in the samples. */
function isEarly(from: VsdMazeEnd, to: VsdMazeEnd, corners: number, line: number, crowded: boolean): boolean | undefined {
	const sides = from.side + to.side;
	if (from.side === to.side) return corners !== 4 || line === 2 ? undefined : line === 1;
	// Shapes between the two change the other choices.
	if (crowded) return undefined;
	const [a, b] = [from.box, to.box];
	const facing = 0.1 * (shorterOf(a) + shorterOf(b));
	const [sharedX, sharedY] = [Math.min(a.right, b.right) - Math.max(a.left, b.left), Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom)];
	const facesX = isAbove(sharedX - facing, 0, 0.05);
	const facesY = isAbove(sharedY - facing, 0, 0.05);
	switch (`${sides}${corners}${line}`) {
		// The two look at each other from below and above.
		case 'BT21':
		case 'TB21':
			return any(facesX, not(isAbove(sharedX, -0.445, 0.025)), not(isAbove(-sharedY, 0.5, 0.055)));
		case 'LR21':
		case 'RL21':
			return true;
		case 'BT42':
			// To the lower left one sample of seven is different.
			return b.right < a.left - 0.3 && b.bottom < a.bottom - 0.5 ? undefined : true;
		case 'RL42':
			return false;
		case 'LR42':
			return all(isAbove(b.bottom - a.top, 0.395, 0.01), isAbove(b.right - a.right, 0.0875, 0.03), not(isAbove(b.left - a.right, 0.312, 0.02)));
		case 'TB42':
			return any(
				isAbove(b.right - a.left, -0.41, 0.02),
				not(isAbove(b.top - a.bottom, -0.312, 0.02)),
				isAbove(b.bottom - a.top, 0, 0.03),
				all(not(isAbove(b.bottom - a.bottom, -0.12, 0.1)), isAbove(b.top - a.top, 0.1, 0.2)),
			);
	}
	if (corners !== 3) return undefined;
	if (from.side === 'T' || from.side === 'B') return line === 1 ? false : line === 2 || undefined;
	return line === 1 ? not(facesY) : line === 2 ? facesX : undefined;
}

/** What more corners must save: below the first number Visio keeps fewer, above the second it takes more. */
function savingFor(fewer: number, more: number, crowded: boolean): readonly [number, number] {
	if (more - fewer === 1) return [0.25, 0.27];
	if (more - fewer > 2) return [0.1, DETOUR];
	if (fewer === 3) return crowded ? [0.2, 0.71] : [0.45, 0.6];
	return crowded ? [0.55, DETOUR] : [0.9, DETOUR];
}

/** The path of the number of corners that Visio takes, and of the equally good ones the one that it takes. */
function choose(from: VsdMazeEnd, to: VsdMazeEnd, ways: readonly Shortest[], crowded: boolean): readonly Point[] | undefined {
	let best = ways[0];
	if (!best) return undefined;
	for (const way of ways.slice(1)) {
		const saved = best.length - way.length;
		const [keep, change] = savingFor(best.corners, way.corners, crowded);
		if (saved > keep && saved < change) return undefined;
		if (saved >= change) best = way;
	}
	let paths = best.paths;
	while (paths.length > 1) {
		const [first] = paths as readonly [Point[], ...Point[][]];
		const line = first.findIndex((point, i) => paths.some((path) => !isSame(path[i]!.x, point.x) || !isSame(path[i]!.y, point.y)));
		const lengths = paths.map((path) => lengthOf(path.slice(line - 1, line + 1)));
		const early = isEarly(from, to, best.corners, line, crowded);
		if (early === undefined) return undefined;
		const wanted = early ? Math.min(...lengths) : Math.max(...lengths);
		paths = paths.filter((_, i) => isSame(lengths[i]!, wanted));
	}
	return paths[0];
}

/** Between a line out of the left or bottom and a side of a shape ahead that points away, the line runs behind the
 * other shape instead of before it. Undefined where that is not certain. */
function behind(from: VsdMazeEnd, to: VsdMazeEnd, path: readonly Point[], pad: number): readonly Point[] | undefined {
	const upright = from.side === 'B';
	if ((!upright && from.side !== 'L') || path.length !== 5 || (to.side === 'T' || to.side === 'B') === upright) return path;
	const [a, b] = [from.box, to.box];
	const shared = upright ? Math.min(a.right, b.right) - Math.max(a.left, b.left) : Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom);
	const facing = 0.1 * (shorterOf(a) + shorterOf(b));
	if (shared < facing - 0.05) return path;
	const [near, start, line] = upright ? [b.top, from.point.y, path[1]!.y] : [b.right, from.point.x, path[1]!.x];
	if (near > start + EPSILON || !isSame(line, near + pad)) return path;
	const [ray, low, high] = upright ? [from.point.x, b.left, b.right] : [from.point.y, b.bottom, b.top];
	const beside = Math.max(low - ray, ray - high);
	const away = to.side === 'R' || to.side === 'T' ? ray <= low + EPSILON : ray >= high - EPSILON;
	if (beside < 0.05 || !away) return path;
	if (beside < 0.14 || shared < facing + 0.1) return undefined;
	const far = (upright ? b.bottom : b.left) - pad;
	return path.map(({ x, y }, i) => (i !== 1 && i !== 2 ? { x, y } : upright ? { x, y: far } : { x: far, y }));
}

/** Whether a line of the path could move to another line within `pad`. Visio moves some of them. */
function canMove(path: readonly Point[], boxes: readonly VsdBox[], pads: readonly VsdBox[], pad: number): boolean {
	const last = path.length - 1;
	const heading = (points: readonly Point[], i: number): string =>
		(['x', 'y'] as const).map((axis) => Math.sign(+(points[i]![axis] - points[i - 1]![axis]).toFixed(7))).join();
	for (let line = 2; line < last; line++) {
		const axis = isUpright(path[line - 1]!, path[line]!) ? 'x' : 'y';
		const at = path[line]![axis];
		const others = pads.flatMap((box) => (axis === 'x' ? [box.left, box.right] : [box.bottom, box.top]));
		if (line === 3) others.push(path[0]![axis]);
		if (line === last - 2) others.push(path[last]![axis]);
		for (const other of others) {
			if (isSame(other, at) || Math.abs(other - at) >= pad - EPSILON) continue;
			const moved = path.map((point, i) => (i === line - 1 || i === line ? { ...point, [axis]: other } : point));
			if (heading(moved, 1) === heading(path, 1) && heading(moved, last) === heading(path, last) && isFree(moved, boxes, CLEAR)) return true;
		}
	}
	return false;
}

/** Whether the line straight out of an end passes a shape at less than the pad. Visio may let it. */
function isTight({ point, side }: VsdMazeEnd, boxes: readonly VsdBox[], pad: number): boolean {
	const upright = side === 'T' || side === 'B';
	const [at, start] = upright ? [point.x, point.y] : [point.y, point.x];
	return boxes.some(({ left, right, bottom, top }) => {
		const [low, high, near, far] = upright ? [left, right, bottom, top] : [bottom, top, left, right];
		const beside = Math.max(low - at, at - high);
		const ahead = side === 'R' || side === 'T' ? far > start : near < start;
		return ahead && beside > -EPSILON && beside < pad - EPSILON;
	});
}

/** Path of the connector, if Visio is known to draw it that way. `obstacles` are the shapes that it leads
 * connectors around. */
export function vsdMazeRoute(from: VsdMazeEnd, to: VsdMazeEnd, obstacles: readonly VsdBox[], pad = VSD_MAZE_PAD): Point[] | undefined {
	const [a, b] = [from.box, to.box];
	const whole: VsdBox = { left: Math.min(a.left, b.left), right: Math.max(a.right, b.right), bottom: Math.min(a.bottom, b.bottom), top: Math.max(a.top, b.top) };
	// Stubs that meet between two sides that look at each other are halved.
	const ahead = { R: b.left - a.right, L: a.left - b.right, T: b.bottom - a.top, B: a.bottom - b.top }[from.side];
	if (OPPOSITE[from.side] === to.side && ahead > -EPSILON && ahead < 0.4375) return undefined;
	const straight = Math.abs(from.point.x - to.point.x) + Math.abs(from.point.y - to.point.y);
	const touches = (box: VsdBox, other: VsdBox): boolean =>
		box.left < other.right && box.right > other.left && box.bottom < other.top && box.top > other.bottom;
	for (let area = AREA; ; area *= 2) {
		const near = obstacles.filter((box) => touches(box, inflate(whole, area)));
		if (near.length + 2 > MOST_BOXES) return undefined;
		const boxes = [a, b, ...near];
		const isClose = (box: VsdBox, i: number): boolean => boxes.slice(i + 1).some((other) => touches(inflate(box, CLOSE - EPSILON), other));
		const pads = boxes.map((box) => inflate(box, pad));
		const ways = shortestPaths(from, to, pads, pad);
		// A shape farther away than this cannot matter: a path past it would be longer.
		const reached = !ways[0] || ways[0].length + 2 * pad > straight + 2 * area - DETOUR;
		if (reached && near.length < obstacles.length) continue;
		const path = choose(from, to, ways, near.some((box) => touches(box, inflate(whole, CLOSE))));
		const chosen = path && behind(from, to, path, pad);
		if (!chosen || !isFree(chosen, boxes, pad) || canMove(chosen, boxes, pads, pad)) return undefined;
		if (isTight(from, near, pad) || isTight(to, near, pad)) return undefined;
		return boxes.some(isClose) ? undefined : [...chosen];
	}
}
