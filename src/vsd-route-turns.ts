/** Right-angled path between two shapes with others in between, through the widest gaps.
 *
 * Visio tries a straight line first, then the ways with one bend, and takes the first of which every line finds a
 * gap. About 4,300 connectors that Visio 16 drew among up to six other shapes gave the rules. Where no such way is
 * free it leads the line around the shapes, which is not done here. */
import { sharedLength, type VsdBox, type VsdRoutePoint, type VsdRouteSpacing } from './vsd-route-boxes.js';
import type { VsdLane, vsdLanes } from './vsd-route-lanes.js';

type Range = readonly [number, number];
type Axis = 'x' | 'y';
type Lanes = Pick<ReturnType<typeof vsdLanes>, 'widest'>;

const EPSILON = 1e-9;
/** Share of the shorter side of each box that two boxes face each other with at least. */
const FACING = 0.1;
/** The shortest line beside a shape with the spacing that pages have from the start. */
const USUAL_LEAST = 0.125;
const other = (axis: Axis): Axis => (axis === 'x' ? 'y' : 'x');
const mean = ([low, high]: Range): number => (low + high) / 2;
const range = (box: VsdBox, axis: Axis): Range => (axis === 'x' ? [box.left, box.right] : [box.bottom, box.top]);
const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
const point = (axis: Axis, along: number, across: number): VsdRoutePoint =>
	axis === 'x' ? { x: along, y: across } : { x: across, y: along };

export interface VsdTurnRoute {
	readonly path: readonly VsdRoutePoint[];
	readonly known: boolean;
}

/** The part of the side of `box` in the direction `sign` that the other box leaves free for a line that comes from
 * the side `towards`. */
function freePart(box: VsdBox, beside: VsdBox, axis: Axis, sign: number, towards: number): Range {
	const [low, high] = range(box, axis);
	const [from, to] = range(beside, axis);
	const [start, stop] = range(box, other(axis));
	const [first, last] = range(beside, other(axis));
	const covered = sign > 0 ? last > stop + EPSILON : first < start - EPSILON;
	if (!covered || to <= low || from >= high) return [low, high];
	return towards < 0 ? [low, from] : [to, high];
}

/** Undefined where no way with at most one bend is free. */
export function vsdTurnRoute(a: VsdBox, b: VsdBox, spacing: VsdRouteSpacing, { widest }: Lanes): VsdTurnRoute | undefined {
	const facing = FACING * (shorter(a) + shorter(b));
	const shared = (axis: Axis): Range => {
		const [p, q] = [range(a, axis), range(b, axis)];
		return [Math.max(p[0], q[0]), Math.min(p[1], q[1])];
	};
	/** How much of both lies side by side; for an end that is not glued, how far it lies from the corner. */
	const share = (axis: Axis): number => sharedLength(range(a, axis), range(b, axis));
	const faces = (axis: Axis): boolean => share(axis) >= facing - EPSILON;
	/** Double the way from the middle of the first box to that of the second. */
	const way = (axis: Axis): number => range(b, axis)[0] + range(b, axis)[1] - range(a, axis)[0] - range(a, axis)[1];
	const signOf = (axis: Axis): number => (way(axis) > -EPSILON ? 1 : -1);
	/** Where a line leaves a box in one direction. */
	const edge = (box: VsdBox, axis: Axis, sign: number): number => range(box, axis)[sign > 0 ? 1 : 0];

	for (const axis of ['x', 'y'] as const) {
		const across = other(axis);
		if (!faces(across) || share(axis) >= -EPSILON) continue;
		const sign = signOf(axis);
		const [from, to] = [edge(a, axis, sign), edge(b, axis, -sign)];
		const lane = widest(across, shared(across), [from, to]);
		if (lane) return { path: [point(axis, from, lane.at), point(axis, to, lane.at)], known: lane.known };
	}

	const least = (axis: Axis): number => Math.min(spacing.avenueSize[axis] / 3, spacing.lineToNode[axis]);
	const isFree = ({ left, right, bottom, top }: VsdBox): boolean => right - left < EPSILON && top - bottom < EPSILON;
	/** Whether a line is long enough to a place beside `end`; at the very limit rounding decides. An end that is not
	 * glued takes less with wide spacing, but how much less is not known. */
	const isLong = (axis: Axis, length: number, end: VsdBox): boolean | undefined => {
		if (isFree(end) && length > USUAL_LEAST && length < least(axis)) return undefined;
		return Math.abs(length - least(axis)) < 1e-6 ? undefined : length > least(axis);
	};
	interface Way {
		readonly length: number;
		readonly turn: Readonly<Record<Axis, number>>;
		route(): VsdTurnRoute | undefined;
	}
	/** The four ways that leave the first box along an axis. */
	const ways = (axis: Axis): Way[] =>
		[-1, 1].flatMap((out) =>
			[-1, 1].map((over): Way => {
				const across = other(axis);
				const [start, stop] = [edge(a, axis, out), edge(b, across, -over)];
				const leaves = freePart(a, b, across, out, -over);
				const enters = freePart(b, a, axis, -over, out);
				const cutOf = (box: VsdBox, along: Axis, [low, high]: Range): [boolean, boolean] => {
					const [first, last] = range(box, along);
					return [low > first + EPSILON, high < last - EPSILON];
				};
				return {
					length: (stop - mean(leaves)) * over + (mean(enters) - start) * out,
					turn: axis === 'x' ? { x: out, y: over } : { x: over, y: out },
					route: () => {
						const first = widest(across, leaves, [start, edge(b, axis, out)], { accepts: (at) => isLong(across, (stop - at) * over, b), towards: stop, cut: cutOf(a, across, leaves) });
						const second = first && widest(axis, enters, [edge(a, across, -over), stop], { accepts: (at) => isLong(axis, (at - start) * out, a), towards: start, cut: cutOf(b, axis, enters) });
						if (!first || !second) return undefined;
						const path = [point(axis, start, first.at), point(axis, second.at, first.at), point(axis, second.at, stop)];
						return { path, known: first.known && second.known };
					},
				};
			}),
		);
	const [apartX, apartY] = [facing - share('x'), facing - share('y')];
	const [limitX, limitY] = [spacing.avenueSize.x + spacing.blockSize.x, spacing.avenueSize.y + spacing.blockSize.y];
	const isFacing = apartX <= 0 || apartY <= 0;
	const prefersUpright = isFacing ? way('x') < 0 && way('y') > 0 : apartX < limitX - EPSILON || apartY >= limitY - EPSILON;
	/** Where rounding decides which way comes first, or which of two ways is shorter. */
	let known = isFacing || (Math.abs(apartX - limitX) >= 1e-6 && Math.abs(apartY - limitY) >= 1e-6);
	for (const upright of [prefersUpright, !prefersUpright]) {
		const turns = ways(upright ? 'y' : 'x');
		// Beside a box that lies across, the line turns to one side first, whichever way is shorter.
		const side = faces('x') ? { axis: 'x' as const, sign: upright ? -1 : 1 } : faces('y') ? { axis: 'y' as const, sign: upright ? 1 : -1 } : undefined;
		turns.sort((p, q) => (side ? (q.turn[side.axis] - p.turn[side.axis]) * side.sign : 0) || p.length - q.length);
		let found: { route: VsdTurnRoute; way: Way } | undefined;
		for (const turn of turns) {
			if (found && (side ? turn.turn[side.axis] !== found.way.turn[side.axis] : turn.length > found.way.length + 1e-6)) break;
			const route = turn.route();
			if (!route) continue;
			if (found) known = false;
			else found = { route, way: turn };
		}
		if (found) return { path: found.route.path, known: known && found.route.known };
	}
	return undefined;
}
