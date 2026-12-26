/** Where the line of a right-angled connector runs beside other shapes and other connectors, measured
 * with Visio 16 (test/fixtures/vsd/native-crossings.vsd). */
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';

type Side = keyof VsdBox;

/** A shape that Visio leads connectors around, with the places where connectors leave it. */
export interface VsdRouteObstacle extends VsdBox {
	readonly leaving?: readonly { readonly side: Side; readonly at: number }[];
}

export interface VsdLane {
	readonly at: number;
	readonly known: boolean;
}

/** More room that a shape takes on a side where a connector leaves it. */
const STUB = 1 / 32;
const EPSILON = 1e-6;
/** Least room beside a shape for a line. */
const LEAST = 0.025;
/** The same beside a shape that lies over an end of the line. With less Visio may lead it through the shape. */
const LEAST_COVERED = 0.2;

const mean = (a: number, b: number): number => (a + b) / 2;
const within = (value: number, low: number, high: number): boolean =>
	value >= low - EPSILON && value <= high + EPSILON;

/** The space from `low` to `high`: its middle, or beside what stands in it the middle of the wider
 * part that is left. */
function laneOf(low: number, high: number, taken: readonly (readonly [number, number])[], least: number): VsdLane {
	if (!taken.length) return { at: mean(low, high), known: true };
	const [[under, over]] = taken as [readonly [number, number]];
	const [below, above] = [under - low, high - over];
	// A line that runs through a shape takes no more room than the shape.
	const single = taken.every(([from, to]) => from >= under && to <= over);
	const known = single && Math.max(below, above) >= least && Math.abs(below - above) >= 0.01;
	if (Math.max(below, above) <= 0) return { at: mean(low, high), known: false };
	return { at: below > above ? mean(low, under) : mean(over, high), known };
}

/** Lanes among shapes and the lines of connectors that join other shapes. */
export function vsdLanes(
	obstacles: readonly VsdRouteObstacle[],
	lines: readonly VsdBox[],
	/** The two shapes that the connector joins. */
	joined: readonly VsdBox[],
) {
	const covers = (box: VsdBox): boolean => joined.some((end) =>
		box.left < end.right && box.right > end.left && box.bottom < end.top && box.top > end.bottom);
	const lane = (low: number, high: number, ends: readonly [number, number], names: readonly [Side, Side, Side, Side]) => {
		const [near, far, start, stop] = names;
		const [first, last] = [Math.min(...ends), Math.max(...ends)];
		const along = lines.filter((line) => line[far] - line[near] < EPSILON);
		const taken = [...obstacles, ...along].filter(
			(box) => box[far] > low && box[near] < high && box[stop] > first && box[start] < last,
		);
		return laneOf(low, high, taken.map((box: VsdRouteObstacle) => {
			const leaves = (side: Side): boolean =>
				!!box.leaving?.some((item) => item.side === side && within(item.at, first, last));
			return [box[near] - (leaves(near) ? STUB : 0), box[far] + (leaves(far) ? STUB : 0)];
		}), taken.some(covers) ? LEAST_COVERED : LEAST);
	};
	return {
		/** Lane of an upright line between two heights. */
		laneX: (low: number, high: number, ends: readonly [number, number]) =>
			lane(low, high, ends, ['left', 'right', 'bottom', 'top']),
		/** Lane of a level line between two sides. */
		laneY: (low: number, high: number, ends: readonly [number, number]) =>
			lane(low, high, ends, ['bottom', 'top', 'left', 'right']),
	};
}

/** Boxes of the straight pieces of a path. */
export function vsdPathBoxes(path: readonly VsdRoutePoint[]): VsdBox[] {
	return path.slice(1).map((to, i) => {
		const from = path[i]!;
		return {
			left: Math.min(from.x, to.x),
			right: Math.max(from.x, to.x),
			bottom: Math.min(from.y, to.y),
			top: Math.max(from.y, to.y),
		};
	});
}

/** A shape with the places where these connectors leave it. */
export function vsdObstacle(box: VsdBox, paths: readonly (readonly VsdRoutePoint[])[]): VsdRouteObstacle {
	const leaving: { side: Side; at: number }[] = [];
	for (const path of paths) {
		for (const [end, next] of [[path[0], path[1]], [path.at(-1), path.at(-2)]]) {
			if (!end || !next || !within(end.x, box.left, box.right) || !within(end.y, box.bottom, box.top)) continue;
			if (Math.abs(end.y - next.y) < EPSILON) {
				const side = next.x > end.x ? 'right' : 'left';
				if (Math.abs(end.x - box[side]) < EPSILON) leaving.push({ side, at: end.y });
			} else if (Math.abs(end.x - next.x) < EPSILON) {
				const side = next.y > end.y ? 'top' : 'bottom';
				if (Math.abs(end.y - box[side]) < EPSILON) leaving.push({ side, at: end.x });
			}
		}
	}
	return leaving.length ? { ...box, leaving } : box;
}
