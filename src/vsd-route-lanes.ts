/** Where the line of a right-angled connector runs beside other shapes and other connectors, measured
 * with Visio 16 (test/fixtures/vsd/native-crossings.vsd). */
import type { VsdBox, VsdRoutePoint, VsdRouteSpacing } from './vsd-route-boxes.js';

type Side = keyof VsdBox;

/** Box of a shape. */
export interface VsdShapeBox extends VsdBox {
	/** Sides where a connector that leaves takes no more room, if that is known. */
	readonly bare?: readonly Side[] | 'unsure';
}

/** Visio compares the end of a line with the size of the shape in single precision. Where that comes out
 * smaller than the size, the line seems to begin inside the shape and takes no more room beside it. */
export function bareVsdSides(width: number, height: number, isUpright: boolean): VsdShapeBox['bare'] {
	const bare: Side[] = [];
	if (Math.fround(width) < width) bare.push('right');
	if (Math.fround(height) < height) bare.push('top');
	return !bare.length ? undefined : isUpright ? bare : 'unsure';
}

/** A shape that Visio leads connectors around, with the places where connectors leave it. */
export interface VsdRouteObstacle extends VsdShapeBox {
	readonly leaving?: readonly { readonly side: Side; readonly at: number }[];
}

export interface VsdLane {
	readonly at: number;
	readonly known: boolean;
}

/** A shape takes more room on a side where a connector leaves it: the smaller of these shares of an avenue
 * and of the distance that lines keep from shapes. */
const AVENUE_SHARE = 1 / 12;
const NODE_SHARE = 1 / 4;
const EPSILON = 1e-6;
/** Least room beside a shape for a line. */
const LEAST = 0.025;
/** The same beside a shape that lies over an end of the line, and as a share of an avenue. With less Visio may
 * lead it through the shape. */
const LEAST_COVERED = 0.2;
const COVERED_SHARE = LEAST_COVERED / 0.375;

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
	{ avenueSize, lineToNode }: VsdRouteSpacing,
) {
	const covers = (box: VsdBox): boolean => joined.some((end) =>
		box.left < end.right && box.right > end.left && box.bottom < end.top && box.top > end.bottom);
	const lane = (low: number, high: number, ends: readonly [number, number], names: readonly [Side, Side, Side, Side], stub: number, avenue: number) => {
		const [near, far, start, stop] = names;
		const [first, last] = [Math.min(...ends), Math.max(...ends)];
		const along = lines.filter((line) => line[far] - line[near] < EPSILON);
		const taken = [...obstacles, ...along].filter(
			(box) => box[far] > low && box[near] < high && box[stop] > first && box[start] < last,
		);
		let unsure = false;
		const found = laneOf(low, high, taken.map((box: VsdRouteObstacle) => {
			const leaves = (side: Side): boolean => {
				if (!box.leaving?.some((item) => item.side === side && within(item.at, first, last))) return false;
				if (box.bare !== 'unsure') return !box.bare?.includes(side);
				unsure = true;
				return true;
			};
			return [box[near] - (leaves(near) ? stub : 0), box[far] + (leaves(far) ? stub : 0)];
		}), taken.some(covers) ? Math.max(LEAST_COVERED, avenue * COVERED_SHARE) : LEAST);
		return unsure ? { ...found, known: false } : found;
	};
	return {
		/** Whether a shape lies over one of the two. */
		isCovered: obstacles.some(covers),
		/** Lane of an upright line between two heights. */
		laneX: (low: number, high: number, ends: readonly [number, number]) =>
			lane(low, high, ends, ['left', 'right', 'bottom', 'top'], Math.min(avenueSize.x * AVENUE_SHARE, lineToNode.x * NODE_SHARE), avenueSize.x),
		/** Lane of a level line between two sides. */
		laneY: (low: number, high: number, ends: readonly [number, number]) =>
			lane(low, high, ends, ['bottom', 'top', 'left', 'right'], Math.min(avenueSize.y * AVENUE_SHARE, lineToNode.y * NODE_SHARE), avenueSize.y),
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
export function vsdObstacle(box: VsdShapeBox, paths: readonly (readonly VsdRoutePoint[])[]): VsdRouteObstacle {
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
