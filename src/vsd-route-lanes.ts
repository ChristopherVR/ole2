/** Where the line of a right-angled connector runs beside other shapes and other connectors, measured
 * with Visio 16 (test/fixtures/vsd/native-crossings.vsd). */
import type { VsdBox, VsdRoutePoint, VsdRouteSpacing } from './vsd-route-boxes.js';

type Side = keyof VsdBox;

/** Box of a shape. */
export interface VsdShapeBox extends VsdBox {
	/** Sides where a connector that leaves takes no more room, if that is known. */
	readonly bare?: readonly Side[] | 'unsure';
}

/** Differences below the first count as none for Visio, and those above the second count. */
const [NO_LOSS, LOSS] = [9.6e-10, 2.5e-9];

/** Visio compares the end of a line with the size of the shape in single precision. Where that comes out
 * smaller than the size, the line seems to begin inside the shape and takes no more room beside it. */
export function bareVsdSides(width: number, height: number, isUpright: boolean): VsdShapeBox['bare'] {
	const bare: Side[] = [];
	const losses = [width - Math.fround(width), height - Math.fround(height)] as const;
	if (losses.some((loss) => loss > NO_LOSS && loss < LOSS)) return 'unsure';
	if (losses[0] >= LOSS) bare.push('right');
	if (losses[1] >= LOSS) bare.push('top');
	return !bare.length ? undefined : isUpright ? bare : 'unsure';
}

/** A shape that Visio leads connectors around, with the places where connectors leave it. */
export interface VsdRouteObstacle extends VsdShapeBox {
	readonly leaving?: readonly { readonly side: Side; readonly at: number }[];
}

/** A straight piece of another connector. */
export interface VsdLineBox extends VsdBox {
	/** Room that it takes to either side of it from a connector that is one straight line. */
	readonly room?: number;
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

/** Narrowest gap that a line takes: a width of 0.016 inch was taken and one of 0.015 was not. */
const NARROWEST = 1 / 64;
/** Gaps whose widths, or whose distances from the middle, differ by less are as good as each other. Visio then
 * decides by rounding. */
const EQUAL = 1e-5;
/** Above this share of the area, a shape that lies over an end hides it and other rules apply. The highest share
 * that was seen to make no difference in every sample is 0.72. */
const HIDDEN = 2 / 3;

/** The middle of the widest gap between `low` and `high` that `accepts` it; of two equally wide ones that nearer
 * to the middle. Undefined where none will do. `accepts` gives undefined where rounding decides. */
function widestLane(
	low: number,
	high: number,
	taken: readonly (readonly [number, number])[],
	accepts: (at: number) => boolean | undefined,
	/** Which of two equally wide gaps Visio takes: that on this side, or that nearer to the middle. A side with
	 * `nearFirst` only counts for two that are equally near. */
	{ side, isSure, nearFirst }: { readonly side: 'higher' | 'lower' | 'nearer'; readonly isSure: boolean; readonly nearFirst?: boolean },
): (VsdLane & { readonly width: number }) | undefined {
	// An end that is not glued has no room to either side.
	if (high - low < EPSILON) return !taken.length && accepts(low) !== false ? { at: low, width: Infinity, known: accepts(low) === true } : undefined;
	let best: { at: number; width: number; off: number } | undefined;
	let level = false;
	/** Widest gap of which it is not known whether Visio takes it. */
	let doubtful: { at: number; width: number } | undefined;
	const add = (from: number, to: number): void => {
		const [at, width] = [mean(from, to), to - from];
		const accepted = width >= NARROWEST - 5e-4 && accepts(at);
		if (accepted === false) return;
		if (accepted === undefined || width < NARROWEST + 5e-4) {
			if (!doubtful || width > doubtful.width) doubtful = { at, width };
			return;
		}
		const off = Math.abs(at - mean(low, high));
		const wider = best ? width - best.width : 1;
		if (wider < -EQUAL) return;
		if (best && wider < EQUAL) {
			// The gaps come in order, so this one is the higher one.
			const nearer = best.off - off;
			if (nearFirst && Math.abs(nearer) >= EQUAL) {
				if (nearer > 0) [best, level] = [{ at, width, off }, false];
				return;
			}
			level = side === 'nearer' ? Math.abs(nearer) < EQUAL : !isSure;
			if (side === 'lower' || (side === 'nearer' && nearer < EQUAL)) return;
		} else level = false;
		best = { at, width, off };
	};
	let at = low;
	for (const [from, to] of [...taken].sort((p, q) => p[0] - q[0])) {
		if (at >= high) break;
		if (from > at) add(at, Math.min(from, high));
		at = Math.max(at, to);
	}
	if (at < high) add(at, high);
	if (doubtful && (!best || doubtful.width > best.width - EQUAL)) return { ...(best ?? doubtful), known: false };
	return best && { at: best.at, width: best.width, known: !level };
}

/** A line with a corner at one end. */
export interface VsdBend {
	/** Whether the line can turn there; undefined where rounding decides. */
	readonly accepts: (at: number) => boolean | undefined;
	/** The place that makes the connector shortest. */
	readonly towards: number;
	/** Whether the other shape takes a part of the side, at its lower and at its higher end. Of two equally wide gaps
	 * Visio then took either. */
	readonly cut: readonly [low: boolean, high: boolean];
}

/** Lanes among shapes and the lines of connectors that join other shapes. */
export function vsdLanes(
	obstacles: readonly VsdRouteObstacle[],
	lines: readonly VsdLineBox[],
	/** The two shapes that the connector joins. */
	joined: readonly VsdRouteObstacle[],
	{ avenueSize, lineToNode }: VsdRouteSpacing,
) {
	const covers = (box: VsdBox): boolean => joined.some((end) =>
		box.left < end.right && box.right > end.left && box.bottom < end.top && box.top > end.bottom);
	const hides = (box: VsdBox): boolean => joined.some((end) => {
		const width = Math.min(box.right, end.right) - Math.max(box.left, end.left);
		const height = Math.min(box.top, end.top) - Math.max(box.bottom, end.bottom);
		return width > 0 && height > 0 && width * height > HIDDEN * (end.right - end.left) * (end.top - end.bottom);
	});
	/** What stands between two lines across the way. */
	const between = (low: number, high: number, ends: readonly [number, number], names: readonly [Side, Side, Side, Side], stub: number, isStraight: boolean, cut: VsdBend['cut'] = [false, false]) => {
		const [near, far, start, stop] = names;
		const [first, last] = [Math.min(...ends), Math.max(...ends)];
		const isAcross = (box: VsdBox): boolean => box[stop] > first && box[start] < last;
		// What only touches the space counts with the room beside it. What lies outside does not, however near.
		// Where the other shape cuts the space, what touches that end does not count either.
		const touches = (box: VsdBox): boolean =>
			box[far] > low + (cut[0] ? EPSILON : -EPSILON) && box[near] < high - (cut[1] ? EPSILON : -EPSILON);
		const reaches = (from: number, to: number): boolean => to > low + EPSILON && from < high - EPSILON;
		const along = lines.filter((line) => line[far] - line[near] < EPSILON && isAcross(line) && touches(line))
			.map(({ room, ...line }) => {
				const aside = isStraight && room ? room : 0;
				return { ...line, [near]: line[near] - aside, [far]: line[far] + aside };
			}).filter((line) => reaches(line[near], line[far]));
		const taken: VsdBox[] = [];
		let unsure = false;
		/** Whether the room of a shape counts that only touches the space. */
		let isTouched = false;
		/** The room beside shapes that connectors leave there. */
		const rooms: [number, number][] = [];
		const parts: [number, number][] = [];
		for (const box of obstacles) {
			if (!isAcross(box) || !touches(box)) continue;
			let isBareUnsure = false;
			const leaves = (side: Side): boolean => {
				if (!box.leaving?.some((item) => item.side === side && within(item.at, first, last))) return false;
				if (box.bare !== 'unsure') return !box.bare?.includes(side);
				isBareUnsure = true;
				return true;
			};
			const [before, after] = [leaves(near) ? stub : 0, leaves(far) ? stub : 0];
			if (!reaches(box[near] - before, box[far] + after)) continue;
			if (isBareUnsure) unsure = true;
			if (!reaches(box[near], box[far])) isTouched = true;
			taken.push(box);
			if (before) rooms.push([box[near] - before, box[near]]);
			if (after) rooms.push([box[far], box[far] + after]);
			parts.push([box[near] - before, box[far] + after]);
		}
		const shapes = taken.length > 0;
		taken.push(...along);
		parts.push(...along.map((line): [number, number] => [line[near], line[far]]));
		// Another shape that ends in such a room decided against it once.
		if (rooms.some(([from, to]) => taken.some((box) => [box[near], box[far]].some((at) => at > from + EPSILON && at < to - EPSILON)))) unsure = true;
		return { parts, rooms, unsure, isTouched, covered: taken.some(covers), shapes };
	};
	const upright = ['left', 'right', 'bottom', 'top'] as const;
	const level = ['bottom', 'top', 'left', 'right'] as const;
	const stubs = {
		x: Math.min(avenueSize.x * AVENUE_SHARE, lineToNode.x * NODE_SHARE),
		y: Math.min(avenueSize.y * AVENUE_SHARE, lineToNode.y * NODE_SHARE),
	};
	const lane = (axis: 'x' | 'y', low: number, high: number, ends: readonly [number, number]): VsdLane => {
		const { parts, unsure, isTouched, covered } = between(low, high, ends, axis === 'x' ? upright : level, stubs[axis], false);
		const found = laneOf(low, high, parts, covered ? Math.max(LEAST_COVERED, avenueSize[axis] * COVERED_SHARE) : LEAST);
		// No sample had a shape there that only touches the space.
		return unsure || isTouched ? { ...found, known: false } : found;
	};
	return {
		/** Whether a shape hides one of the two nearly or altogether. */
		isHidden: obstacles.some(hides),
		/** The widest gap for a line along an axis that starts at a place that `accepts` it. */
		widest: (axis: 'x' | 'y', [low, high]: readonly [number, number], ends: readonly [number, number], bend?: VsdBend): VsdLane | undefined => {
			const isCut = !!bend?.cut.includes(true);
			// Only straight lines take any place.
			const { parts, rooms, unsure, shapes } = between(low, high, ends, axis === 'x' ? upright : level, stubs[axis], !bend, bend?.cut);
			// Another connector may leave the shape where the line ends just beside this range. It seems to take room
			// there too, but that was seen too seldom to be sure.
			const [near, far] = axis === 'x' ? upright : level;
			const [first, last] = [Math.min(...ends), Math.max(...ends)];
			const isBeside = !!bend && !isCut && joined.some((box) => box.leaving?.some(({ side, at }) => {
				if (!within(at, first, last)) return false;
				if (side === near) return box[near] > low + EPSILON && box[near] - stubs[axis] < high - EPSILON;
				return side === far && box[far] < high - EPSILON && box[far] + stubs[axis] > low + EPSILON;
			}));
			const isDoubtful = unsure || isBeside;
			// Beside the middle of the range, where another connector runs, straight lines take the right or lower place.
			const side = bend ? (bend.towards > mean(low, high) ? 'higher' : 'lower') : shapes ? 'nearer' : axis === 'x' ? 'higher' : 'lower';
			const found = widestLane(low, high, parts, bend?.accepts ?? (() => true), { side, isSure: !shapes && !isCut && (!!bend || parts.length < 2), nearFirst: !bend && !shapes });
			if (found && found.width >= stubs[axis] + EQUAL) return isDoubtful ? { ...found, known: false } : found;
			// Only a narrow gap is left, or none. Then some lines, not all, ran in the room that a connector takes
			// beside a shape.
			const free = rooms.map(([from, to]) => [Math.max(from, low), Math.min(to, high)] as const).find(([from, to]) =>
				to - from > EPSILON && (!bend || bend.accepts(mean(from, to)) !== false));
			if (free) return { at: mean(...free), known: false };
			return found && isDoubtful ? { ...found, known: false } : found;
		},
		/** Whether a shape lies over one of the two. */
		isCovered: obstacles.some(covers),
		/** Lane of an upright line between two heights. */
		laneX: (low: number, high: number, ends: readonly [number, number]) => lane('x', low, high, ends),
		/** Lane of a level line between two sides. */
		laneY: (low: number, high: number, ends: readonly [number, number]) => lane('y', low, high, ends),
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
			// A line that follows its shape can go back over it. Its side counts all the same.
			const sideOf = (ahead: Side, behind: Side, at: number): Side | undefined =>
				[ahead, behind].find((side) => Math.abs(at - box[side]) < EPSILON);
			if (Math.abs(end.y - next.y) < EPSILON) {
				const side = next.x > end.x ? sideOf('right', 'left', end.x) : sideOf('left', 'right', end.x);
				if (side) leaving.push({ side, at: end.y });
			} else if (Math.abs(end.x - next.x) < EPSILON) {
				const side = next.y > end.y ? sideOf('top', 'bottom', end.y) : sideOf('bottom', 'top', end.y);
				if (side) leaving.push({ side, at: end.x });
			}
		}
	}
	return leaving.length ? { ...box, leaving } : box;
}
