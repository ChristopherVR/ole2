/** Right-angled path from one side of a shape to a side of another one, around both and around what lies between.
 *
 * Visio looks for this path on the lines that run at a fixed distance (`pad`) from all shapes; a line may pass
 * another shape at less than that. It takes the shortest path, and one with more corners only if that saves some
 * length. `vsd-route-ties.ts` has the rules for this and for equally good paths.
 *
 * The rules were found on about 17,000 connectors that Visio 16 drew. Every place at which samples did not agree
 * with them is left out: the result is `undefined` there. */
import { isVsdTieTurned, isVsdRoundTie, isVsdRoundTurnEarly, isVsdTurnEarly, takesVsdCorners, vsdBoxPlace, vsdMirrorSide } from './vsd-route-ties.js';
import { VSD_USUAL_SPACING, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';

type Point = VsdRoutePoint;

type VsdMazeSpacing = Pick<VsdRouteSpacing, 'avenueSize' | 'blockSize'>;
const padOf = ({ avenueSize }: VsdMazeSpacing): Point => ({ x: avenueSize.x * PAD_SHARE, y: avenueSize.y * PAD_SHARE });

/** An end of a connector on the outline of `box`. */
export interface VsdMazeEnd {
	readonly box: VsdBox;
	readonly point: Point;
	readonly side: 'B' | 'R' | 'T' | 'L';
}

/** Distance of the lines from the shapes, as a share of an avenue. */
const PAD_SHARE = 1 / 2;
/** The same with the spacing that pages have from the start. */
export const VSD_MAZE_PAD = 0.1875;
const EPSILON = 1e-6;
/** Sides that look at each other closer than this many pads halve them. */
const STUBS = 1.7;
/** Narrower avenues were not measured. */
const LEAST_PAD = 0.05;
/** More shapes than this near one connector are not looked at. */
const MOST_BOXES = 24;
const MOST_CORNERS = 8;
/** More equally good paths than this are not told apart. */
const MOST_PATHS = 12;
/** A line can move to another one nearby if it keeps this distance from all shapes. */
const CLEAR = 1 / 16;
/** Between shapes that are this close no line moves. */
const LEAST_STEP = 0.25;
/** Less room than this between two sides shortens the lines out of them. */
const SQUEEZED = 0.3125;
/** With less than this between them, other paths are shorter. */
const LEAST_SQUEEZE = 0.15625;
/** Lines may be led past a shape at this share of the pad, and are always at the other one. */
const [NARROW, WIDE] = [0.334, 0.667];
/** Room around both ends in which the path is looked for at first. */
const AREA = 2;
/** Shapes farther away than this many inches are not looked for. */
const FARTHEST = 1e6;
/** The most that Visio pays for fewer corners. */
const DETOUR = 1.7;

const STEPS = [[1, 0], [0, 1], [-1, 0], [0, -1]] as const;
const DIRECTION = { R: 0, T: 1, L: 2, B: 3 } as const;

const OPPOSITE = { R: 'L', L: 'R', T: 'B', B: 'T' } as const;

const inflate = ({ left, right, bottom, top }: VsdBox, { x, y }: Point): VsdBox =>
	({ left: left - x, right: right + x, bottom: bottom - y, top: top + y });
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
function isFree(path: readonly Point[], boxes: readonly VsdBox[], clear: Point): boolean {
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
function shortestPaths(from: VsdMazeEnd, to: VsdMazeEnd, pads: readonly VsdBox[], pad: Point, walls: readonly VsdBox[] = pads): Shortest[] {
	const [start, goal] = [stubOf(from, pad), stubOf(to, pad)];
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
			if (walls.some((box) => crosses(here, there, box))) continue;
			const length = there.x - here.x + there.y - here.y;
			steps[direction]![place] = length;
			steps[direction + 2]![next] = length;
		}
	}
	const [first, last] = [placeOf(start) * 4 + DIRECTION[from.side], placeOf(goal) * 4 + ((DIRECTION[to.side] + 2) & 3)];
	const outside = lengthOf([from.point, start]) + lengthOf([goal, to.point]);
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

/** What the choice among equally good paths depends on. */
interface Surroundings {
	/** Another shape lies between the two or close to them. */
	readonly crowded: boolean;
	/** There are other shapes near the path. */
	readonly isBetween: boolean;
	/** The page has the spacing that it has from the start, with which the limits were measured. */
	readonly usual: boolean;
	/** Width of an avenue and a block. */
	readonly limit: Point;
	/** Length of the lines straight out of both sides. */
	readonly stubs: number;
	readonly pad: Point;
}

/** For a path with three corners that goes past the side of a shape that sticks out: how far the other end lies on the
 * other side of the line that it could turn on instead, and how much longer the way with five corners around that shape
 * is. */
function wayAround(from: VsdMazeEnd, to: VsdMazeEnd, path: readonly Point[], pad: Point): { readonly past: number; readonly longer: number } | undefined {
	const [start, goal] = [stubOf(from, pad), stubOf(to, pad)];
	const look = (end: VsdMazeEnd, turn: Point, stub: Point, other: Point, box: VsdBox) => {
		const axis = end.side === 'L' || end.side === 'R' ? 'x' : 'y';
		const out = end.side === 'R' || end.side === 'T' ? 1 : -1;
		const twice = axis === 'x' ? box.left + box.right : box.bottom + box.top;
		return (turn[axis] - stub[axis]) * out > EPSILON
			? { past: (stub[axis] - other[axis]) * out - pad[axis], longer: 2 * (stub[axis] + other[axis] - twice) * out }
			: undefined;
	};
	return look(from, path[1]!, start, goal, to.box) ?? look(to, path.at(-2)!, goal, start, from.box);
}

/** Whether a path with three corners is so nearly as long as the way with five on the other side of the shape that it is
 * not known which of the two Visio takes. */
export function isVsdWayAroundEven(from: VsdMazeEnd, to: VsdMazeEnd, path: readonly Point[], pad: Point): boolean {
	const around = path.length === 5 ? wayAround(from, to, path, pad) : undefined;
	if (!around || around.past < -NEAR_LIMIT) return false;
	// Just at the limit it is not known whether the corners cost something.
	return around.past < EPSILON ? around.longer < EPSILON : isVsdRoundTie(from, to, around.longer, lengthOf(path) - padAt(from, pad) - padAt(to, pad));
}

/** Up to this much before a limit the equally good paths were not always the ones that the rules say. */
const DOUBTFUL = 0.13;
/** Up to this much before it, it is not known whether corners cost something. */
const NEAR_LIMIT = 0.02;

/** Ties for which the choice does not depend on a limit in inches. */
const FREE_OF_LIMITS = new Set([31, 32, 41, 43, 21]);

/** The path of the number of corners that Visio takes, and of the equally good ones the one that it takes. */
function choose(from: VsdMazeEnd, to: VsdMazeEnd, ways: readonly Shortest[], { crowded, isBetween, usual, limit, stubs, pad }: Surroundings): readonly Point[] | undefined {
	let best = ways[0];
	if (!best) return undefined;
	const place = vsdBoxPlace(from.box, to.box, limit);
	const costOf = ({ corners, length }: Shortest) => ({ corners, length: length - stubs });
	let beaten: Shortest | undefined;
	let isAround = false;
	let isLimit = false;
	for (const way of ways.slice(1)) {
		const around = best.corners === 3 && way.corners === 5 ? wayAround(from, to, best.paths[0]!, pad) : undefined;
		isAround = !!around && around.past > EPSILON;
		isLimit = !!around && !isAround && around.past > -DOUBTFUL;
		const isTaken = takesVsdCorners(from, to, place, costOf(best), costOf(way), isAround);
		if (isTaken === undefined) return undefined;
		// Beside other shapes Visio also takes them for less.
		if (!isTaken && isBetween && way.corners > 4) return undefined;
		if (!isTaken) continue;
		beaten = best;
		best = way;
	}
	if (best.corners === 3 && isVsdWayAroundEven(from, to, best.paths[0]!, pad)) return undefined;
	let paths = best.paths;
	if (paths.length > 1 && crowded) return undefined;
	const sideOf = (path: readonly Point[]): string => directionsOf(path).join('');
	if (paths.length > 1 && new Set(paths.map(sideOf)).size > 1) {
		if (best.corners !== 4 || isTouching(from.box, to.box, pad)) return undefined;
		// With other spacing it is not known which way Visio takes between shapes in line.
		if (!usual && (!place.dx || !place.dy)) return undefined;
		const side = vsdMirrorSide(from, to, place);
		paths = paths.filter((path) => directionsOf(path)[1] === side);
	}
	while (paths.length > 1) {
		const [first] = paths as readonly [Point[], ...Point[][]];
		const line = first.findIndex((point, i) => paths.some((path) => !isSame(path[i]!.x, point.x) || !isSame(path[i]!.y, point.y)));
		const lengths = paths.map((path) => lengthOf(path.slice(line - 1, line + 1)));
		const early = isAround ? isVsdRoundTurnEarly(from, to, line) : isVsdTurnEarly(from, to, best.corners, line, place);
		const isTurned = beaten && !isAround ? isVsdTieTurned(from, to, line, place, costOf(beaten), costOf(best)) : false;
		if (early === undefined || isTurned === undefined || place.isEdge || isLimit) return undefined;
		if (!usual && !FREE_OF_LIMITS.has(best.corners * 10 + line) && !(from.side + to.side === 'RL' && best.corners === 4)) return undefined;
		// Early is the line at the first shape. Where the pads of the two overlap, that is the farther one.
		const axis = isUpright(first[line - 1]!, first[line]!) ? 'y' : 'x';
		const own = axis === 'x' ? [from.box.left - pad.x, from.box.right + pad.x] : [from.box.bottom - pad.y, from.box.top + pad.y];
		const shortest = Math.min(...lengths);
		const isSwapped = isOverlapped(from.box, to.box, axis, pad)
			&& !paths.some((path, i) => isSame(lengths[i]!, shortest) && own.some((at) => isSame(at, path[line]![axis])));
		const wanted = (early !== isTurned) !== isSwapped ? shortest : Math.max(...lengths);
		const left = paths.filter((_, i) => isSame(lengths[i]!, wanted));
		if (left.length === paths.length) return undefined;
		paths = left;
	}
	return paths[0];
}

/** Whether two shapes lie beside each other with less than two pads between them. */
function isOverlapped(a: VsdBox, b: VsdBox, axis: 'x' | 'y', pad: Point): boolean {
	const gap = axis === 'x' ? Math.max(b.left - a.right, a.left - b.right) : Math.max(b.bottom - a.top, a.bottom - b.top);
	return gap > -EPSILON && gap < 2 * pad[axis] - EPSILON;
}

/** Whether Visio is sure to take a path that may pass the shapes at less than the pad: at some distances it sometimes
 * does and sometimes does not. */
function isCertain(path: readonly Point[], boxes: readonly VsdBox[], pad: Point, wide: Point, chooseAt: (clear: Point) => readonly Point[] | undefined): boolean {
	if (path.length < 5 || isFree(path, boxes, pad)) return true;
	const isAt = (clear: Point): boolean => {
		const other = chooseAt(clear);
		return !!other && other.length === path.length && other.every(({ x, y }, i) => isSame(x, path[i]!.x) && isSame(y, path[i]!.y));
	};
	const [a, b] = boxes as readonly [VsdBox, VsdBox];
	return isAt(wide) && (isOverlapped(a, b, 'x', pad) || isOverlapped(a, b, 'y', pad) || isAt(pad));
}

/** Whether an end points away from a shape that lies one to two pads behind it and within its width. */
function isLedBetween({ side, box: a }: VsdMazeEnd, b: VsdBox, pad: Point): boolean {
	const isUp = side === 'T' || side === 'B';
	const behindIt = { T: a.bottom - b.top, B: b.bottom - a.top, R: a.left - b.right, L: b.left - a.right }[side];
	const at = isUp ? pad.y : pad.x;
	return behindIt > at - EPSILON && behindIt < 2 * at - EPSILON && (isUp ? b.left > a.left && b.right < a.right : b.bottom > a.bottom && b.top < a.top);
}

/** Whether just two pads lie between two shapes. */
const isTouching = (a: VsdBox, b: VsdBox, pad: Point): boolean =>
	isSame(Math.max(b.left - a.right, a.left - b.right), 2 * pad.x) || isSame(Math.max(b.bottom - a.top, a.bottom - b.top), 2 * pad.y);

/** Whether two shapes have at least `room` between them along an axis. */
const isApart = (a: VsdBox, b: VsdBox, axis: 'x' | 'y', room: number): boolean =>
	(axis === 'x' ? Math.max(b.left - a.right, a.left - b.right) : Math.max(b.bottom - a.top, a.bottom - b.top)) > room - EPSILON;

/** Whether two shapes with less than two pads between them have a left, right, bottom or top side in common. */
const isInLine = (a: VsdBox, b: VsdBox, pad: Point): boolean =>
	(isOverlapped(a, b, 'y', pad) && (isSame(a.left, b.left) || isSame(a.right, b.right))) ||
	(isOverlapped(a, b, 'x', pad) && (isSame(a.bottom, b.bottom) || isSame(a.top, b.top)));

/** The direction of each line of a path. */
const directionsOf = (path: readonly Point[]): ('R' | 'T' | 'L' | 'B')[] => path.slice(1).map((point, i) => {
	const before = path[i]!;
	return isSame(point.x, before.x) ? (point.y > before.y ? 'T' : 'B') : point.x > before.x ? 'R' : 'L';
});

/** Between a line out of the left or bottom and a side of a shape ahead that points away, the line runs behind the
 * other shape instead of before it. Undefined where that is not certain. */
function behind(from: VsdMazeEnd, to: VsdMazeEnd, path: readonly Point[], pads: Point): readonly Point[] | undefined {
	const upright = from.side === 'B';
	if ((!upright && from.side !== 'L') || path.length !== 5 || (to.side === 'T' || to.side === 'B') === upright) return path;
	const [a, b] = [from.box, to.box];
	const shared = upright ? Math.min(a.right, b.right) - Math.max(a.left, b.left) : Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom);
	const facing = 0.1 * (shorterOf(a) + shorterOf(b));
	if (shared < facing - 0.05) return path;
	const pad = upright ? pads.y : pads.x;
	const [near, start, line] = upright ? [b.top, from.point.y, path[1]!.y] : [b.right, from.point.x, path[1]!.x];
	if (near > start + EPSILON || !isSame(line, near + pad)) return path;
	const [ray, low, high] = upright ? [from.point.x, b.left, b.right] : [from.point.y, b.bottom, b.top];
	const beside = Math.max(low - ray, ray - high);
	const away = to.side === 'R' || to.side === 'T' ? ray <= low + EPSILON : ray >= high - EPSILON;
	if (beside < 0.05 || !away) return path;
	if (beside < 0.14 * Math.max(1, pad / VSD_MAZE_PAD) + EPSILON || shared < facing + 0.1) return undefined;
	const far = (upright ? b.bottom : b.left) - pad;
	return path.map(({ x, y }, i) => (i !== 1 && i !== 2 ? { x, y } : upright ? { x, y: far } : { x: far, y }));
}

/** The path after Visio moved lines of it to others within the pad, which it does to save corners. Undefined
 * where it moves some lines and leaves others that look the same. */
function straighten(path: readonly Point[], boxes: readonly VsdBox[], pads: readonly VsdBox[], pad: Point): readonly Point[] | undefined {
	const isDoubtful = !(isSame(pad.x, VSD_MAZE_PAD) && isSame(pad.y, VSD_MAZE_PAD));
	const last = path.length - 1;
	const heading = (points: readonly Point[], i: number): string =>
		(['x', 'y'] as const).map((axis) => Math.sign(+(points[i]![axis] - points[i - 1]![axis]).toFixed(7))).join();
	const clear = { x: Math.min(CLEAR, pad.x / 3), y: Math.min(CLEAR, pad.y / 3) };
	const shorter: { readonly path: readonly Point[]; readonly line: number; readonly by: number }[] = [];
	for (let line = 2; line < last; line++) {
		const axis = isUpright(path[line - 1]!, path[line]!) ? 'x' : 'y';
		const at = path[line]![axis];
		const others = pads.flatMap((box) => (axis === 'x' ? [box.left, box.right] : [box.bottom, box.top]));
		if (line === 3) others.push(path[0]![axis]);
		if (line === last - 2) others.push(path[last]![axis]);
		for (const other of places(others)) {
			if (isSame(other, at) || Math.abs(other - at) >= pad[axis] - EPSILON) continue;
			const moved = path.map((point, i) => (i === line - 1 || i === line ? { ...point, [axis]: other } : point));
			if (heading(moved, 1) !== heading(path, 1) || heading(moved, last) !== heading(path, last) || !isFree(moved, boxes, clear)) continue;
			const corners = cornersOf(moved);
			if (corners.length < path.length) shorter.push({ path: corners, line, by: Math.abs(other - at) });
			// With other spacing or other shapes it is not certain that the other lines stay. Those next to the ends never move farther out.
			else if (isDoubtful && ((line !== 2 && line !== last - 1) || lengthOf(moved) < lengthOf(path) + EPSILON)) return undefined;
		}
	}
	if (!shorter.length) return path;
	// With other spacing only short ones were measured.
	if (!(isSame(pad.x, VSD_MAZE_PAD) && isSame(pad.y, VSD_MAZE_PAD)) && shorter.some(({ by }) => by > CLEAR)) return undefined;
	// Between two sides that look at each other closely the line keeps the pad from the first shape.
	if (shorter.length === 2 && last === 5 && shorter[0]!.line === 2 && shorter[1]!.line === 4 && shorter[1]!.by < CLEAR - EPSILON) return shorter[1]!.path;
	return shorter.length === 1 ? shorter[0]!.path : undefined;
}

/** The path with the lines straight out of its ends as long as Visio draws them where the other shape lies ahead with
 * less than two pads between: some then end on the line at the pad of that shape. Undefined where samples differ. */
function shorten(path: readonly Point[], from: VsdMazeEnd, to: VsdMazeEnd, pad: Point): readonly Point[] | undefined {
	const last = path.length - 1;
	// Between the same sides of two shapes the line may come nearer to the one that stands out.
	if (last === 3 && from.side === to.side) {
		const apart = Math.abs(sideAt(from) - sideAt(to));
		if (apart > EPSILON && apart < 2 * CLEAR) return undefined;
	}
	// With other numbers of corners all lines keep their length.
	if (last !== 4) return path;
	const result = path.map(({ x, y }) => ({ x, y }));
	const isUp = from.side === 'T' || from.side === 'B';
	for (const [end, other, i, k] of [[from, to, 1, 2], [to, from, last - 1, last - 2]] as const) {
		const axis = end.side === 'T' || end.side === 'B' ? 'y' : 'x';
		const gap = gapAhead(end, other.box);
		if (gap < -EPSILON || gap >= 2 * pad[axis] - EPSILON) continue;
		const isWide = gap > SQUEEZED;
		if (gap <= LEAST_STEP + EPSILON || Math.abs(gap - SQUEEZED) < 2e-3) return undefined;
		if (!isWide && (from.side === 'T' || from.side + to.side === 'RT')) return undefined;
		// From a left or right towards a shape that looks at the first one samples differ.
		if (!isUp && isWide && isBeside(from.box, to.box, axis)) return undefined;
		if (isUp ? end === to && !isWide : end === to || isWide) continue;
		const here = end.point[axis];
		const way = end.side === 'T' || end.side === 'R' ? 1 : -1;
		if (!isSame(path[i]![axis], here + way * pad[axis])) return undefined;
		result[i]![axis] = result[k]![axis] = here + way * (gap - pad[axis]);
	}
	return result;
}

/** Path between two sides that look at each other closely: its line keeps a half, a quarter and so on of the pad from
 * the first shape. */
function squeeze(from: VsdMazeEnd, to: VsdMazeEnd, pad: Point, limit: number): Point[] | undefined {
	const gap = gapAhead(from, to.box);
	const [axis, across] = from.side === 'T' || from.side === 'B' ? ['y', 'x'] as const : ['x', 'y'] as const;
	if (gap < LEAST_SQUEEZE + 1e-3 || (from.side + to.side === 'RL' && gap > 0.18) || Math.abs(gap - SQUEEZED) < 2e-3) return undefined;
	// Between a top and a bottom of shapes that lie obliquely it is now and then the pad of the other shape.
	if (axis === 'y' && !isBeside(from.box, to.box, axis) && Math.max(to.box.left - from.box.right, from.box.left - to.box.right) < limit) return undefined;
	const at = from.point[axis] + (from.side === 'T' || from.side === 'R' ? 1 : -1) * pad[axis] / 2;
	const turn = (end: Point): Point => (axis === 'y' ? { x: end.x, y: at } : { x: at, y: end.y });
	return isSame(from.point[across], to.point[across]) ? undefined : [from.point, turn(from.point), turn(to.point), to.point];
}

/** Whether two shapes have something in common across an axis. */
const isBeside = (a: VsdBox, b: VsdBox, axis: 'x' | 'y'): boolean =>
	(axis === 'y' ? Math.min(a.right, b.right) - Math.max(a.left, b.left) : Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom)) > -EPSILON;

/** Where the side of an end lies. */
const sideAt = ({ side, box }: VsdMazeEnd): number => ({ L: box.left, R: box.right, B: box.bottom, T: box.top })[side];

/** Room between an end and the other shape, in the direction of the line that leaves it. */
function gapAhead({ side, box }: VsdMazeEnd, other: VsdBox): number {
	return { R: other.left - box.right, L: box.left - other.right, T: other.bottom - box.top, B: box.bottom - other.top }[side];
}

/** Whether the line straight out of an end passes a shape at less than the pad. Visio may let it. */
function isTight({ point, side }: VsdMazeEnd, boxes: readonly VsdBox[], pads: Point): boolean {
	const upright = side === 'T' || side === 'B';
	const [at, start] = upright ? [point.x, point.y] : [point.y, point.x];
	return boxes.some(({ left, right, bottom, top }) => {
		const [low, high, near, far] = upright ? [left, right, bottom, top] : [bottom, top, left, right];
		const beside = Math.max(low - at, at - high);
		const ahead = side === 'R' || side === 'T' ? far > start : near < start;
		return ahead && beside > -EPSILON && beside < (upright ? pads.x : pads.y) - EPSILON;
	});
}

const padAt = ({ side }: VsdMazeEnd, pad: Point): number => (side === 'T' || side === 'B' ? pad.y : pad.x);

/** The end of the line that leaves a side straight. */
function stubOf({ point, side }: VsdMazeEnd, pad: Point): Point {
	const [dx, dy] = STEPS[DIRECTION[side]];
	return { x: point.x + dx * pad.x, y: point.y + dy * pad.y };
}

/** The middle between two ranges, or of what they have in common. */
const gapBetween = (a: readonly [number, number], b: readonly [number, number]): number =>
	(Math.max(a[0], b[0]) + Math.min(a[1], b[1])) / 2;

const isStubIn = (end: VsdMazeEnd, box: VsdBox, pad: Point): boolean => {
	const { x, y } = stubOf(end, pad);
	return x > box.left - EPSILON && x < box.right + EPSILON && y > box.bottom - EPSILON && y < box.top + EPSILON;
};

/** Number of corners and length of the shortest path with the fewest corners between two shapes. */
export function vsdFewestCorners(from: VsdMazeEnd, to: VsdMazeEnd): Pick<Shortest, 'corners' | 'length'> | undefined {
	const pad = padOf(VSD_USUAL_SPACING);
	return shortestPaths(from, to, [from.box, to.box].map((box) => inflate(box, pad)), pad)[0];
}

/** Whether Visio may take another equally good path when there are other shapes, even where they are not in the way. */
export function mayVsdPathChange({ side }: Pick<VsdMazeEnd, 'side'>, to: Pick<VsdMazeEnd, 'side'>, corners: number): boolean {
	if (corners === 3) return side === 'T' || side === 'B';
	return corners === 4 && (side + to.side === 'LR' || side + to.side === 'TB');
}

/** Room between two shapes along an axis, less than nothing where they share a part of it. */
const roomAlong = (a: VsdBox, b: VsdBox, axis: 'x' | 'y'): number =>
	(axis === 'x' ? Math.max(b.left - a.right, a.left - b.right) : Math.max(b.bottom - a.top, a.bottom - b.top));

/** Whether a third shape can move the line of a way with three corners out of a top or bottom: to the pad of the other
 * shape that stands back a little there, or to one of two lines that nearly meet between the shapes. */
function isMovedByOthers(from: VsdMazeEnd, { box }: VsdMazeEnd, corners: number, pad: Point): boolean {
	if (corners !== 3 || (from.side !== 'T' && from.side !== 'B')) return false;
	const back = from.side === 'T' ? from.box.top - box.top : box.bottom - from.box.bottom;
	return (back > EPSILON && back < CLEAR) || (['x', 'y'] as const).some((axis) => {
		const left = 2 * pad[axis] - roomAlong(from.box, box, axis);
		return left > EPSILON && left < CLEAR / 2;
	});
}

/** Whether the free lane between two shapes is narrower than 1/16 inch, and they share too little across it to look at
 * each other. Of the two lines that border it Visio then does not always take the usual one. */
const isLaneNarrow = (a: VsdBox, b: VsdBox, pad: Point): boolean => ([['x', 'y'], ['y', 'x']] as const).some(([axis, across]) => {
	const [lane, shared] = [roomAlong(a, b, axis) - 2 * pad[axis], -roomAlong(a, b, across)];
	return lane > EPSILON && lane < CLEAR && shared > EPSILON && shared < 0.1 * (shorterOf(a) + shorterOf(b));
});

/** The path that the connector would take without the other shapes, if it takes that past them too. */
function pastOthers(from: VsdMazeEnd, to: VsdMazeEnd, others: readonly VsdBox[], spacing: VsdMazeSpacing): Point[] | undefined {
	const path = vsdMazeRoute(from, to, [], spacing);
	const pad = padOf(spacing);
	const all = [from.box, to.box, ...others];
	const isPast = (way: readonly Point[], share = 1): boolean => isFree(way, all, { x: pad.x * share, y: pad.y * share });
	if (!path || !isPast(path)) return undefined;
	const corners = path.length - 2;
	if (isMovedByOthers(from, to, corners, pad)) return undefined;
	// Between a right and a left one that is close to either shape turns the choice too.
	const isTurned = from.side + to.side === 'RL' && corners === 4 && others.some((box) =>
		[from.box, to.box].some((end) => roomAlong(box, end, 'x') < 2 * pad.x - EPSILON && roomAlong(box, end, 'y') < 2 * pad.y - EPSILON));
	if (corners < 5 && !isTurned && !mayVsdPathChange(from, to, corners)) return path;
	const pads = [from.box, to.box].map((box) => inflate(box, pad));
	const ways = shortestPaths(from, to, pads, pad).find((way) => way.corners === corners)?.paths ?? [];
	const isOther = (way: readonly Point[]): boolean =>
		way.some(({ x, y }, i) => !isSame(x, path[i]!.x) || !isSame(y, path[i]!.y));
	// With other spacing Visio also took one that comes nearer to another shape.
	const usual = isSame(pad.x, VSD_MAZE_PAD) && isSame(pad.y, VSD_MAZE_PAD);
	return ways.some((way) => isOther(way) && (!usual || isPast(way, NARROW))) ? undefined : path;
}

/** Path of the connector, if Visio is known to draw it that way. `obstacles` are the shapes that it leads
 * connectors around. */
export function vsdMazeRoute(
	from: VsdMazeEnd,
	to: VsdMazeEnd,
	obstacles: readonly VsdBox[],
	spacing: VsdMazeSpacing = VSD_USUAL_SPACING,
): Point[] | undefined {
	const [a, b] = [from.box, to.box];
	const pad = padOf(spacing);
	if (!(Math.min(pad.x, pad.y) > LEAST_PAD)) return undefined;
	const past = obstacles.length ? pastOthers(from, to, obstacles, spacing) : undefined;
	if (past) return past;
	const { avenueSize, blockSize } = spacing;
	const usual = isSame(pad.x, VSD_MAZE_PAD) && isSame(pad.y, VSD_MAZE_PAD);
	const whole: VsdBox = { left: Math.min(a.left, b.left), right: Math.max(a.right, b.right), bottom: Math.min(a.bottom, b.bottom), top: Math.max(a.top, b.top) };
	// Stubs that meet between two sides that look at each other are halved.
	const ahead = gapAhead(from, b);
	const stub = from.side === 'T' || from.side === 'B' ? pad.y : pad.x;
	if (OPPOSITE[from.side] === to.side && ahead > -EPSILON && ahead < (usual ? SQUEEZED : STUBS * stub)) {
		const axis = from.side === 'T' || from.side === 'B' ? 'x' : 'y';
		// With hardly any room between the sides of shapes that lie obliquely the connector goes around.
		const isAround = usual && ahead < LEAST_SQUEEZE - 1e-3 && isApart(a, b, axis, 2 * pad[axis]);
		if (!isAround) return usual && !obstacles.length ? squeeze(from, to, pad, avenueSize.x + blockSize.x) : undefined;
	}
	const touches = (box: VsdBox, other: VsdBox): boolean =>
		box.left < other.right && box.right > other.left && box.bottom < other.top && box.top > other.bottom;
	if (touches(inflate(a, { x: EPSILON, y: EPSILON }), b)) return undefined;
	const straight = Math.abs(from.point.x - to.point.x) + Math.abs(from.point.y - to.point.y);
	// Around close shapes with two sides exactly in line, some paths are much longer than others that are free.
	if (isInLine(a, b, pad)) return undefined;
	/** Shapes closer than two pads halve them. */
	const room = { x: 2 * pad.x - EPSILON, y: 2 * pad.y - EPSILON };
	const detour = DETOUR + 2 * (pad.x + pad.y);
	for (let area = AREA + detour; area < FARTHEST; area *= 2) {
		const near = obstacles.filter((box) => touches(box, inflate(whole, { x: area, y: area })));
		if (near.length + 2 > MOST_BOXES) return undefined;
		const boxes = [a, b, ...near];
		const pads = boxes.map((box) => inflate(box, pad));
		const [narrow, wide] = [NARROW, WIDE].map((share) => ({ x: pad.x * share, y: pad.y * share })) as [Point, Point];
		const waysPast = (clear: Point): Shortest[] => shortestPaths(from, to, pads, pad, boxes.map((box) => inflate(box, clear)));
		const ways = waysPast(narrow);
		// A shape farther away than this cannot matter: a path past it would be longer.
		const reached = !ways[0] || ways[0].length + detour > straight + 2 * area;
		if (reached && near.length < obstacles.length) continue;
		const crowded = near.some((box) => touches(box, inflate(whole, room)));
		const surroundings: Surroundings = { crowded, isBetween: near.length > 0, usual, limit: { x: avenueSize.x + blockSize.x, y: avenueSize.y + blockSize.y }, stubs: padAt(from, pad) + padAt(to, pad), pad };
		const path = choose(from, to, ways, surroundings);
		if (path && !isCertain(path, boxes, pad, wide, (clear) => choose(from, to, waysPast(clear), surroundings))) return undefined;
		const chosen = path && behind(from, to, path, pad);
		const even = chosen !== undefined && isFree(chosen, boxes, narrow) && straighten(chosen, boxes, pads, pad);
		const settled = even && (usual ? shorten(even, from, to, pad) : even);
		if (!settled || (settled.length === 6 && isLaneNarrow(a, b, pad))) return undefined;
		// Where a line passes the other shape nearer than usual, less than two pads from its own, Visio also halves a stub.
		const passes = (box: VsdBox, first: number, last: number): boolean =>
			settled.slice(first, last).some((point, i) => crosses(point, settled[first + i + 1]!, inflate(box, pad)));
		const across = roomAlong(a, b, isUpright(from.point, settled[1]!) ? 'y' : 'x');
		if (settled.length === 4 && from.side === to.side && across > EPSILON && across < 2 * stub - EPSILON && (passes(b, 0, 2) || passes(a, 1, 3))) return undefined;
		if (obstacles.length && isMovedByOthers(from, to, settled.length - 2, pad)) return undefined;
		if (near.some((box) => settled.some((point, i) => i > 0 && crosses(settled[i - 1]!, point, inflate(box, pad))))) return undefined;
		// At just this distance from a shape rounding decides whether a line is moved there.
		if (settled.length !== chosen!.length && !isFree(settled, boxes, { x: narrow.x + 1e-3, y: narrow.y + 1e-3 }) && isFree(settled, boxes, { x: narrow.x - 1e-3, y: narrow.y - 1e-3 })) return undefined;
		// With wider spacing Visio leads some ways from a side that points away in between the shapes.
		if (settled.length === 5 && Math.max(pad.x, pad.y) > VSD_MAZE_PAD + EPSILON && isLedBetween(from, b, pad)) return undefined;
		if (isTight(from, near, pad) || isTight(to, near, pad)) return undefined;
		// Between shapes that are closer than two pads the lines are halved where a stub ends in the pad of another shape.
		const isClose = boxes.some((box, i) => boxes.slice(i + 1).some((other) => touches(inflate(box, room), other)));
		if (isClose) {
			// Visio may squeeze a line through between them.
			const middle = { x: gapBetween([a.left, a.right], [b.left, b.right]), y: gapBetween([a.bottom, a.top], [b.bottom, b.top]) };
			const lane = { left: middle.x, right: middle.x, bottom: middle.y, top: middle.y };
			const tight = shortestPaths(from, to, [...pads, lane], pad, boxes);
			if (tight.some(({ length }) => length < lengthOf(chosen) - EPSILON)) return undefined;
		}
		if (usual && !near.length) return [...settled];
		return isClose && (near.length > 0 || isStubIn(from, pads[1]!, pad) || isStubIn(to, pads[0]!, pad)) ? undefined : [...settled];
	}
	return undefined;
}
