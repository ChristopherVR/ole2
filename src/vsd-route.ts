/** Path of Visio's dynamic connector between two shapes.
 *
 * The rules come from about 7,600 connectors drawn by Visio 16. Where its choice followed no rule
 * a route is not `known`. */
import {
	f64,
	joinBytes,
	vsdCellBlock,
	vsdDependent,
	vsdFormula,
	vsdFormulaCode as code,
} from './vsd-records.js';
import type { VsdArc } from './vsd-path.js';
import {
	VSD_USUAL_SPACING,
	isUsualVsdSpacing,
	vsdBoxRoute,
	type VsdBox,
	type VsdRoutePoint,
	type VsdRouteSpacing,
} from './vsd-route-boxes.js';

import { vsdObliqueLine, vsdOverlapPath } from './vsd-route-overlap.js';
import { vsdLanes, type VsdLineBox, type VsdRouteObstacle } from './vsd-route-lanes.js';
import { vsdTurnRoute } from './vsd-route-turns.js';
import { isVsdWayDoubtful } from './vsd-route-doubt.js';
import { isVsdPointOutside, vsdPointDetour, vsdPointPast, vsdPointRoute, vsdPointToFree, vsdPointToShape, type VsdGluedPoint, type VsdSide } from './vsd-route-points.js';
import { isVsdWayAroundEven, VSD_MAZE_PAD } from './vsd-route-maze.js';
export type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';
type Point = VsdRoutePoint;

/** What a connector joins, in coordinates of the page. */
export interface VsdRouteTarget {
	/** Upright box around the shape as it is turned. */
	readonly box: VsdRouteObstacle;
	/** Corners of the outline, with the arcs that some sides are, or the centre and two conjugate half
	 * axes of an ellipse. */
	readonly outline:
		| { readonly corners: readonly Point[]; readonly arcs?: readonly (VsdArc | undefined)[] }
		| { readonly centre: Point; readonly axes: readonly [Point, Point] };
	/** The outline is the box itself. */
	readonly upright: boolean;
	readonly group: boolean;
	/** What is in a group that draws nothing itself. A line goes on to the first of these that it meets. */
	readonly parts?: readonly VsdRoutePart[];
	/** Lines end at the connection point in the middle of each side of the box. */
	readonly pinned?: boolean;
	/** The connector is glued to this point of a shape; `box` is the point alone. */
	readonly at?: VsdGluedPoint;
	/** An end that is not glued: `box` is the place where it lies. */
	readonly free?: boolean;
	/** False where the outline is only a stand-in for one that Visio computes otherwise. */
	readonly exact: boolean;
}

/** A shape in a group that a connector is glued to. */
export interface VsdRoutePart {
	readonly box: VsdBox;
	/** Whether its outline is the box. */
	readonly upright: boolean;
}

export interface VsdRoute {
	/** Corners of the path on the page, both ends included. */
	readonly path: readonly Point[];
	/** Whether Visio is known to draw the same path. */
	readonly known: boolean;
	/** The route is not known because another shape is in the way. */
	readonly obstructed?: true;
}

const EPSILON = 1e-9;
/** Distance to other shapes below which the paths of most styles change. */
const ROOM = 0.25;
/** Room that a connector has across its direction. */
const THICKNESS = 0.25;
/** Farthest that the middle of the narrower of two shapes lies outside the other. */
const OPPOSITE = 0.24;
const GUARD = 0x41;
const TRANSFORM_ROW = 1;
const OBJECT = 1;

const RIGHT_ANGLE = new Set([0, 1, 9]);
export const isRightAngledVsdStyle = (style: number): boolean => RIGHT_ANGLE.has(style);
/** Styles whose lines run across other shapes. */
const HEEDLESS = new Set([16, 17, 18, 19, 20]);
export const isHeedlessVsdStyle = (style: number): boolean => HEEDLESS.has(style);
const NETWORK = 9;
const STRAIGHT = 2;
const CENTRE_TO_CENTRE = 16;
const HORIZONTAL_FIRST = 21;
type Turn = 'begin' | 'middle' | 'end' | 'none';
/** Styles that leave through the top or bottom, and those that leave through a side. */
const UPRIGHT_STYLES: Readonly<Record<number, Turn>> = {
	3: 'end', 10: 'end', 5: 'begin', 12: 'begin', 7: 'none', 14: 'none', 17: 'middle', 19: 'middle',
};
const SIDEWAYS_STYLES: Readonly<Record<number, Turn>> = {
	4: 'end', 11: 'end', 6: 'begin', 13: 'begin', 8: 'none', 15: 'none', 18: 'middle', 20: 'middle',
};

const mean = (a: number, b: number): number => (a + b) / 2;
const centreOf = (box: VsdBox): Point => ({ x: mean(box.left, box.right), y: mean(box.bottom, box.top) });

/** First place at which the line from `outside` towards `inside` meets an outline. */
function meet({ outline }: VsdRouteTarget, outside: Point, inside: Point) {
	const [dx, dy] = [inside.x - outside.x, inside.y - outside.y];
	let best: number | undefined;
	let corner = false;
	const add = (at: number, isCorner = false): void => {
		if (at < -EPSILON || (best !== undefined && at > best + EPSILON)) return;
		corner = isCorner || (corner && best !== undefined && at > best - EPSILON);
		best = best === undefined ? at : Math.min(best, at);
	};
	/** Meetings with an ellipse, with the place on it. In the coordinates of its two half axes it is the
	 * unit circle. */
	const round = (centre: Point, u: Point, v: Point): { at: number; angle: number }[] => {
		const area = u.x * v.y - u.y * v.x;
		const map = (x: number, y: number): [number, number] => [
			(x * v.y - y * v.x) / area,
			(y * u.x - x * u.y) / area,
		];
		const [ox, oy] = map(outside.x - centre.x, outside.y - centre.y);
		const [ex, ey] = map(dx, dy);
		const a = ex * ex + ey * ey;
		const b = 2 * (ox * ex + oy * ey);
		const root = b * b - 4 * a * (ox * ox + oy * oy - 1);
		if (!a || root < 0) return [];
		return [-1, 1].map((sign) => {
			const at = (-b + sign * Math.sqrt(root)) / (2 * a);
			return { at, angle: Math.atan2(oy + ey * at, ox + ex * at) };
		});
	};
	if ('centre' in outline) {
		for (const { at } of round(outline.centre, ...outline.axes)) add(at);
	} else {
		const { corners } = outline;
		corners.forEach((from, i) => {
			const to = corners[(i + 1) % corners.length]!;
			const arc = outline.arcs?.[i];
			if (arc) {
				for (const { at, angle } of round(arc.centre, arc.u, arc.v)) {
					const full = 2 * Math.PI;
					const along = (arc.sweep < 0 ? arc.start - angle : angle - arc.start) + full;
					const share = (((along + 1e-9) % full) - 1e-9) / Math.abs(arc.sweep);
					if (share <= 1 + 1e-9) add(at, share < 1e-6 || share > 1 - 1e-6);
				}
				return;
			}
			const [ux, uy] = [to.x - from.x, to.y - from.y];
			const cross = dx * uy - dy * ux;
			if (Math.abs(cross) < 1e-12) return;
			const at = ((from.x - outside.x) * uy - (from.y - outside.y) * ux) / cross;
			const along = ((from.x - outside.x) * dy - (from.y - outside.y) * dx) / cross;
			if (along < -EPSILON || along > 1 + EPSILON) return;
			add(at, along < 1e-6 || along > 1 - 1e-6);
		});
	}
	return best === undefined ? undefined : { corner, point: { x: outside.x + dx * best, y: outside.y + dy * best } };
}

/** How near to a corner of a part it is not known whether a line meets it. */
const GRAZE = 0.002;

/** Where a line that comes to the middle of a side of a group from `outside` ends: at the first part, or at the box
 * where it meets none. Undefined where that is not known. */
function meetPart(parts: readonly VsdRoutePart[], end: Point, outside: Point): Point | undefined {
	const upright = Math.abs(end.x - outside.x) < 1e-6;
	if (!upright && Math.abs(end.y - outside.y) >= 1e-6) return undefined;
	const [across, along] = upright ? [end.x, end.y] : [end.y, end.x];
	const way = Math.sign(along - (upright ? outside.y : outside.x));
	const met = parts.flatMap((part) => {
		const { left, right, bottom, top } = part.box;
		const [low, high, near] = upright ? [left, right, way > 0 ? bottom : top] : [bottom, top, way > 0 ? left : right];
		return across > low - GRAZE && across < high + GRAZE
			? [{ near, depth: (near - along) * way, sure: part.upright && across > low + GRAZE && across < high - GRAZE }] : [];
	}).sort((a, b) => a.depth - b.depth);
	const [first] = met;
	if (!first) return end;
	if (!first.sure) return undefined;
	return upright ? { x: end.x, y: first.near } : { x: first.near, y: end.y };
}

/** Ends of the line through the centres of two shapes that overlap. It leaves the first shape, and ends at
 * the near side of the other, or at its far side if it begins in the box around that. If the centre of the
 * other lies in the box around the first shape, it begins at the back of the first. */
function overlappingEnds(from: VsdRouteTarget, to: VsdRouteTarget, ca: Point, cb: Point): readonly [Point, Point] | undefined {
	const [dx, dy] = [cb.x - ca.x, cb.y - ca.y];
	const length = Math.hypot(dx, dy);
	if (length < 1e-6) return undefined;
	const far = 1 + [from.box, to.box].reduce((sum, box) => sum + box.right - box.left + box.top - box.bottom, 0) / length;
	const at = (share: number): Point => ({ x: ca.x + dx * share, y: ca.y + dy * share });
	const share = (hit: ReturnType<typeof meet>): number | undefined =>
		hit && ((hit.point.x - ca.x) * dx + (hit.point.y - ca.y) * dy) / length ** 2;
	const [enterA, leaveA] = [share(meet(from, at(-far), at(far))), share(meet(from, at(far), at(-far)))];
	const [enterB, leaveB] = [share(meet(to, at(-far), at(far))), share(meet(to, at(far), at(-far)))];
	if (enterA === undefined || leaveA === undefined || enterB === undefined || leaveB === undefined) return undefined;
	const inside = ({ left, right, bottom, top }: VsdBox, { x, y }: Point): boolean =>
		x > left - 1e-6 && x < right + 1e-6 && y > bottom - 1e-6 && y < top + 1e-6;
	const begin = at(inside(from.box, cb) ? enterA : leaveA);
	return [begin, at(inside(to.box, begin) ? leaveB : enterB)];
}

/** A shape that looks the same after half a turn, so that every side stands for the opposite one. */
function isSymmetric({ outline }: VsdRouteTarget): boolean {
	if ('centre' in outline) return true;
	const { corners, arcs } = outline;
	if (arcs?.some(Boolean)) return false;
	const half = corners.length / 2;
	if (!Number.isInteger(half)) return false;
	const sum = (i: number): Point => ({
		x: corners[i]!.x + corners[i + half]!.x,
		y: corners[i]!.y + corners[i + half]!.y,
	});
	const first = sum(0);
	return corners.slice(0, half).every((_, i) => {
		const other = sum(i);
		return Math.abs(first.x - other.x) < 1e-6 && Math.abs(first.y - other.y) < 1e-6;
	});
}

const boxesOf = (path: readonly Point[]): VsdBox[] => path.map(({ x, y }) => ({ left: x, right: x, bottom: y, top: y }));

/** Whether one of the others reaches the box around all parts or the room around that. */
function isNear(parts: readonly VsdBox[], others: readonly VsdBox[], room = ROOM): boolean {
	const left = Math.min(...parts.map((box) => box.left)) - room;
	const right = Math.max(...parts.map((box) => box.right)) + room;
	const bottom = Math.min(...parts.map((box) => box.bottom)) - room;
	const top = Math.max(...parts.map((box) => box.top)) + room;
	return others.some((box) => box.left < right && box.right > left && box.bottom < top && box.top > bottom);
}

/** Twice the distance that lines keep from shapes. */
const TWO_PADS = 0.375;

/** Whether another shape comes that close to the box around both shapes. It then turns the choice between
 * equally good ways, also where it is not in the way. */
function isBesideBoth(ends: readonly VsdBox[], obstacles: readonly VsdBox[]): boolean {
	const left = Math.min(...ends.map((box) => box.left)) - TWO_PADS;
	const right = Math.max(...ends.map((box) => box.right)) + TWO_PADS;
	const bottom = Math.min(...ends.map((box) => box.bottom)) - TWO_PADS;
	const top = Math.max(...ends.map((box) => box.top)) + TWO_PADS;
	return obstacles.some((box) => box.left < right && box.right > left && box.bottom < top && box.top > bottom);
}

function shortPointRoute(from: VsdGluedPoint, to: VsdGluedPoint): VsdRoutePoint[] | undefined {
	const path = vsdPointRoute(from, to);
	if (!path || !isVsdPointOutside(from) || !isVsdPointOutside(to)) return path;
	return path.length <= 5 && !isEvenAround(from, to, path) ? path : undefined;
}

/** Whether the way around the other side of one of the shapes is as good as the path. */
function isEvenAround(from: VsdGluedPoint, to: VsdGluedPoint, path: readonly VsdRoutePoint[]): boolean {
	const sideTowards = (at: Point, next: Point): VsdSide =>
		Math.abs(next.x - at.x) > EPSILON ? (next.x > at.x ? 'R' : 'L') : next.y > at.y ? 'T' : 'B';
	return path.length === 5 &&
		isVsdWayAroundEven({ ...from, side: sideTowards(path[0]!, path[1]!) }, { ...to, side: sideTowards(path[4]!, path[3]!) }, path, USUAL_PAD);
}
/** Distance of a line from the shapes with the spacing that pages have from the start. */
const USUAL_PAD = { x: VSD_MAZE_PAD, y: VSD_MAZE_PAD };

/** Whether another shape or line comes so near to a route, or lies so between its ends, that Visio may lead it
 * otherwise. */
export const isVsdRouteBeside = (path: readonly VsdRoutePoint[], ends: readonly VsdBox[], others: readonly VsdBox[]): boolean =>
	isNear([...boxesOf(path), ...ends], others, 3 * ROOM);

/** Whether another line lies in front of the side of a whole shape at which a route with a loose end begins or ends. In
 * two of five samples such a line moved the end by an amount for which no rule was found. */
export function isVsdSideCrossed(path: readonly VsdRoutePoint[], box: VsdBox, isBegin: boolean, lines: readonly VsdBox[]): boolean {
	const [end, next] = isBegin ? [path[0]!, path[1]!] : [path.at(-1)!, path.at(-2)!];
	const front = path.reduce((area, { x, y }) => Math.abs(next.x - end.x) < EPSILON
		? { ...area, bottom: next.y > end.y ? end.y : Math.min(area.bottom, y), top: next.y > end.y ? Math.max(area.top, y) : end.y }
		: { ...area, left: next.x > end.x ? end.x : Math.min(area.left, x), right: next.x > end.x ? Math.max(area.right, x) : end.x }, box);
	return isNear([front], lines, 0.1);
}

/** Whether a style joins two places with one straight line. */
export const isPlainVsdLine = (style: number): boolean =>
	style === STRAIGHT || style === CENTRE_TO_CENTRE || UPRIGHT_STYLES[style] === 'none' || SIDEWAYS_STYLES[style] === 'none';

/** Where a line from outside to a place on a box reaches the box. */
function enterBox(box: VsdBox, from: Point, to: Point): Point {
	const part = (['x', 'y'] as const).map((axis) => {
		const [low, high] = axis === 'x' ? [box.left, box.right] : [box.bottom, box.top];
		const edge = from[axis] < low ? low : from[axis] > high ? high : from[axis];
		return edge === from[axis] || to[axis] === from[axis] ? 0 : (edge - from[axis]) / (to[axis] - from[axis]);
	});
	const share = Math.max(...part);
	return { x: from.x + share * (to.x - from.x), y: from.y + share * (to.y - from.y) };
}

const isInside = ({ x, y }: Point, box: VsdBox): boolean =>
	x > box.left - EPSILON && x < box.right + EPSILON && y > box.bottom - EPSILON && y < box.top + EPSILON;

/** Route between two shapes; undefined where they overlap and no rule is known. `obstacles` are the
 * boxes of the shapes that Visio leads connectors around, `lines` those of the lines of connectors
 * that join other shapes. */
function leadVsdRoute(
	from: VsdRouteTarget,
	to: VsdRouteTarget,
	style = 0,
	obstacles: readonly VsdRouteObstacle[] = [],
	spacing: VsdRouteSpacing = VSD_USUAL_SPACING,
	lines: readonly VsdLineBox[] = [],
): VsdRoute | undefined {
	const [a, b] = [from.box, to.box];
	// Other shapes are only known to matter this way with the spacing that pages have from the start.
	const usual = isUsualVsdSpacing(spacing);
	const gapX = Math.max(b.left - a.right, a.left - b.right);
	const gapY = Math.max(b.bottom - a.top, a.bottom - b.top);
	const [ca, cb] = [centreOf(from.box), centreOf(to.box)];
	const right = cb.x > ca.x;
	const up = cb.y > ca.y;
	// Middles of the sides that face each other.
	const topA = { x: ca.x, y: up ? a.top : a.bottom };
	const topB = { x: cb.x, y: up ? b.bottom : b.top };
	const sideA = { x: right ? a.right : a.left, y: ca.y };
	const sideB = { x: right ? b.left : b.right, y: cb.y };
	/** Share of the longer side that the shapes have in common. */
	const shareX = -gapX / Math.max(a.right - a.left, b.right - b.left);
	const shareY = -gapY / Math.max(a.top - a.bottom, b.top - b.bottom);
	const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
	const isLoose = !!from.free || !!to.free;
	// Shapes look at each other from this share on, an end that is not glued only above it.
	const facing = 0.1 * (shorter(a) + shorter(b)) + (isLoose ? EPSILON : -EPSILON);
	const reached = (gap: number, least: number): boolean => gap >= least - EPSILON;
	if (from.at && to.at && isRightAngledVsdStyle(style)) {
		const ends = [from.at.box, to.at.box];
		const detour = vsdPointDetour(from.at, to.at, obstacles, spacing);
		// Past shapes that are not near, the path is the one without them. Of those with more corners `vsdPointDetour` knows more.
		const past = detour || !usual ? undefined
			: (obstacles.length && vsdPointPast(from.at, to.at, spacing)) || shortPointRoute(from.at, to.at);
		// What `vsdPointDetour` refuses because of a shape close to both stays refused.
		const direct = past && past.length >= 5 && isVsdPointOutside(from.at) && isVsdPointOutside(to.at) && isBesideBoth(ends, obstacles) ? undefined : past;
		const isAlone = !!direct && !isNear([...boxesOf(direct), ...ends], obstacles);
		const path = detour ?? direct;
		if (path) {
			const clear = (isAlone || path !== direct) && !isNear([...boxesOf(path), ...ends], lines);
			return { path, known: clear, ...(clear ? {} : { obstructed: true }) };
		}
	}
	const point = from.at ?? to.at;
	if (isLoose && point && isPlainVsdLine(style)) {
		const path = [centreOf(a), centreOf(b)];
		return { path, known: !isInside(path[from.at ? 1 : 0]!, point.box) };
	}
	/** Towards an end that is not glued and lies close to the shape some lines take another side. */
	const isTooClose = isLoose && !(from.free && to.free) && !isRightAngledVsdStyle(style) && !isPlainVsdLine(style) &&
		(gapX > EPSILON && gapY > EPSILON ? Math.min(gapX, gapY) : Math.max(gapX, gapY)) < Math.max(spacing.avenueSize.x / 2 + spacing.lineToNode.x, spacing.avenueSize.y / 2 + spacing.lineToNode.y);
	/** Between two loose ends that are exactly level Visio does not draw a straight line. */
	const isLevel = !!from.free && !!to.free && (Math.abs(ca.x - cb.x) < EPSILON || Math.abs(ca.y - cb.y) < EPSILON);
	const lanes = vsdLanes(obstacles, lines, [a, b], spacing);
	const { laneX, laneY, isCovered } = lanes;

	const finish = (path: readonly Point[], known: boolean, clear = true, exact = from.exact && to.exact): VsdRoute => {
		let sure = known && exact && !isLevel && !isTooClose;
		const clip = (target: VsdRouteTarget, end: Point, next: Point): Point => {
			const length = Math.hypot(next.x - end.x, next.y - end.y);
			if (target.parts && length) {
				const point = meetPart(target.parts, end, next);
				const isMoved = !point || Math.abs(point.x - end.x) + Math.abs(point.y - end.y) > 1e-6;
				// Beside glue to a point, a loose end or another shape this was not measured.
				if (!point || (isMoved && (from.at || to.at || from.free || to.free || !isRightAngledVsdStyle(style)))) sure = false;
				return point ?? end;
			}
			if (target.upright || target.pinned || !length) return end;
			const depth = target.box.right - target.box.left + target.box.top - target.box.bottom;
			const inside = {
				x: end.x + ((end.x - next.x) / length) * depth,
				y: end.y + ((end.y - next.y) / length) * depth,
			};
			const hit = meet(target, end, inside);
			// Through a corner of a lopsided shape Visio may leave at the other side.
			if (!hit || (hit.corner && !isSymmetric(target))) sure = false;
			return hit?.point ?? end;
		};
		const output = [...path];
		output[0] = clip(from, path[0]!, path[1]!);
		output[path.length - 1] = clip(to, path.at(-1)!, path.at(-2)!);
		return { path: output, known: sure && clear, ...(clear ? {} : { obstructed: true }) };
	};
	if (!from.at !== !to.at && isRightAngledVsdStyle(style) && usual) {
		const fixed = (from.at ?? to.at)!;
		const whole = from.at ? to : from;
		if (whole.free) {
			const path = vsdPointToFree(fixed, centreOf(whole.box), !!from.at);
			if (path) {
				const clear = !isNear([...boxesOf(path), fixed.box], [...obstacles, ...lines]);
				return { path: from.at ? path : path.reverse(), known: clear, ...(clear ? {} : { obstructed: true }) };
			}
		}
		const bend = whole.free ? undefined : vsdPointToShape(fixed, whole.box, !!from.at);
		if (bend) {
			const path = from.at ? bend : bend.reverse();
			return finish(path, true, !isNear([...boxesOf(path), fixed.box, whole.box], [...obstacles, ...lines]), whole.exact);
		}
	}
	const free = (path: readonly Point[]): boolean =>
		HEEDLESS.has(style) || !obstacles.some((box) => vsdRouteTouches({ path }, box, ROOM));
	/** Whether no other shape is near any path that Visio could think of. */
	const alone = (path: readonly Point[]): boolean =>
		!isNear([a, b, ...boxesOf(path)], [...obstacles, ...lines]);
	// These share a side, which connection points do not do.
	const pinned = !!from.pinned || !!to.pinned;
	const vertical = (known: boolean): VsdRoute => {
		const lane = laneX(Math.max(a.left, b.left), Math.min(a.right, b.right), [topA.y, topB.y]);
		return finish([{ x: lane.at, y: topA.y }, { x: lane.at, y: topB.y }], known && !pinned, lane.known);
	};
	const horizontal = (known: boolean): VsdRoute => {
		const lane = laneY(Math.max(a.bottom, b.bottom), Math.min(a.top, b.top), [sideA.x, sideB.x]);
		return finish([{ x: sideA.x, y: lane.at }, { x: sideB.x, y: lane.at }], known && !pinned, lane.known);
	};
	/** The part of a side that the other shape leaves free, which lies to the right of it or above it. */
	const besideX = (box: VsdBox, other: VsdBox, isRight: boolean): [number, number] =>
		isRight ? [box.left, Math.min(box.right, other.left)] : [Math.max(box.left, other.right), box.right];
	const besideY = (box: VsdBox, other: VsdBox, isAbove: boolean): [number, number] =>
		isAbove ? [box.bottom, Math.min(box.top, other.bottom)] : [Math.max(box.bottom, other.top), box.top];
	/** Visio takes the other way where a line beside another shape gets shorter than this. */
	const hasRoom = (x: number, y: number): boolean =>
		Math.abs(x) >= spacing.avenueSize.x / 3 + EPSILON && Math.abs(y) >= spacing.avenueSize.y / 3 + EPSILON;
	/** One bend: each line keeps to the side that it starts from. */
	const upThenAcross = (known: boolean): VsdRoute => {
		const x = laneX(...besideX(a, b, right), [topA.y, up ? b.top : b.bottom]);
		const y = laneY(...besideY(b, a, !up), [right ? a.left : a.right, sideB.x]);
		const clear = x.known && y.known;
		return finish([{ x: x.at, y: topA.y }, { x: x.at, y: y.at }, { x: sideB.x, y: y.at }], known && hasRoom(x.at - sideB.x, y.at - topA.y), clear);
	};
	const acrossThenUp = (known: boolean): VsdRoute => {
		const y = laneY(...besideY(a, b, up), [sideA.x, right ? b.right : b.left]);
		const x = laneX(...besideX(b, a, !right), [up ? a.bottom : a.top, topB.y]);
		const clear = x.known && y.known;
		return finish([{ x: sideA.x, y: y.at }, { x: x.at, y: y.at }, { x: x.at, y: topB.y }], known && hasRoom(x.at - sideA.x, y.at - topB.y), clear);
	};

	if (style === CENTRE_TO_CENTRE) {
		const apart = gapX > EPSILON || gapY > EPSILON;
		const ends = apart
			? ([meet(from, cb, ca)?.point ?? ca, meet(to, ca, cb)?.point ?? cb] as const)
			: overlappingEnds(from, to, ca, cb);
		return ends && { path: ends, known: from.exact && to.exact };
	}
	if (RIGHT_ANGLE.has(style)) {
		const apart = gapX >= -EPSILON && gapY >= -EPSILON;
		// Networks join close shapes with a slanted line.
		const wide = style !== NETWORK || (usual && reached(gapX, 0.5) && reached(gapY, 0.5));
		// Lines of networks to ends that are not glued were not measured.
		const measured = style !== NETWORK || (!from.free && !to.free);
		const plain = vsdBoxRoute(a, b, spacing, { from: !!from.pinned, to: !!to.pinned });
		if (plain && alone(plain.path)) {
			return finish(plain.path, plain.known && measured && (wide || plain.path.length !== 3));
		}
		if (gapX <= EPSILON && gapY <= EPSILON) {
			return plain && finish(plain.path, false, false);
		}
		if (plain && !pinned && !from.at && !to.at) {
			const turned = vsdTurnRoute(a, b, spacing, lanes);
			const sure = !!turned?.known && !lanes.isHidden;
			return finish(turned?.path ?? plain.path, sure && measured && (wide || turned.path.length !== 3), sure);
		}
		// What follows is for shapes with connection points. With other spacing the shapes alone tell which way the
		// line takes.
		if (plain && !usual) {
			const [first, second] = plain.path;
			const sure = plain.known && wide;
			const upright = Math.abs(first!.x - second!.x) < EPSILON;
			if (plain.path.length === 2) return upright ? vertical(sure) : horizontal(sure);
			// A shape over an end that lies partly beside the other one can turn the line around.
			const free = apart || !isCovered;
			if (plain.path.length === 3) {
				const ways = [upThenAcross, acrossThenUp];
				return ways[upright ? 0 : 1]!(sure && free);
			}
			return finish(plain.path, false, false);
		}
		if (gapY < 0 && shareY >= 0.1) return horizontal(shareY >= 0.2 && reached(gapX, 0.25));
		if (gapX < 0 && shareX >= 0.1) return vertical(shareX >= 0.2 && reached(gapY, 0.25));
		if (gapY >= 0.45 || gapX <= 0.5) {
			return upThenAcross(apart && wide && (reached(gapY, 0.55) || gapX <= 0.4));
		}
		return acrossThenUp(apart && wide && reached(gapX, 0.6) && gapY <= 0.25 + EPSILON);
	}
	if (gapX <= EPSILON && gapY <= EPSILON) {
		// Of an end in the shape that is not glued only the rules for right-angled lines were found.
		if (isLoose && !isRightAngledVsdStyle(style)) return undefined;
		const path = vsdOverlapPath(a, b, style, spacing);
		return path && finish(path, !pinned && from.upright && to.upright, alone(path));
	}

	const facingX = -gapX >= facing;
	const facingY = -gapY >= facing;
	// Room for a line to leave one shape, turn, and reach the other. Between closer shapes Visio halves it.
	const shrink = (gap: number, room: number): number => {
		let share = 1;
		while (share > 1 / 64 && !reached(gap, share * room)) share /= 2;
		return share;
	};
	const shareOfX = shrink(gapX, spacing.avenueSize.x / 2 + spacing.lineToNode.x);
	const shareOfY = shrink(gapY, spacing.avenueSize.y / 2 + spacing.lineToNode.y);
	const jog = { x: (shareOfX * spacing.avenueSize.x) / 2, y: (shareOfY * spacing.avenueSize.y) / 2 };
	// Close shapes whose middles lie farther apart than this get other paths.
	const beyond = (low: number, high: number, gap: number): number => Math.min(low, high) / 2 + gap;
	const oppositeX = usual && beyond(a.right - a.left, b.right - b.left, gapX) <= shareOfY * OPPOSITE;
	const oppositeY = usual && beyond(a.top - a.bottom, b.top - b.bottom, gapY) <= shareOfX * OPPOSITE;
	const turnsX = shareOfX === 1 || (shareOfX >= 1 / 32 && oppositeY);
	const turnsY = shareOfY === 1 || (shareOfY >= 1 / 32 && oppositeX);
	const along = (path: readonly Point[], known: boolean): VsdRoute => finish(path, known, free(path));
	/** Too little apart for two bends; how little Visio takes for nothing was not measured. */
	const level = (from: number, to: number): boolean => Math.abs(from - to) < 0.004;
	/** Lines that leave through top and bottom, and turn twice on the way. */
	const upright = (turn: Turn, known: boolean): VsdRoute => {
		if (turn === 'none') return along([topA, topB], known && from.upright && to.upright);
		if (level(ca.x, cb.x)) return along([topA, topB], ca.x === cb.x && known);
		const sign = up ? 1 : -1;
		const y =
			turn === 'middle' ? mean(topA.y, topB.y) : turn === 'begin' ? topA.y + sign * jog.y : topB.y - sign * jog.y;
		return along([topA, { x: ca.x, y }, { x: cb.x, y }, topB], known);
	};
	const sideways = (turn: Turn, known: boolean): VsdRoute => {
		if (turn === 'none') return along([sideA, sideB], known && from.upright && to.upright);
		if (level(ca.y, cb.y)) return along([sideA, sideB], ca.y === cb.y && known);
		const sign = right ? 1 : -1;
		const x =
			turn === 'middle' ? mean(sideA.x, sideB.x) : turn === 'begin' ? sideA.x + sign * jog.x : sideB.x - sign * jog.x;
		return along([sideA, { x, y: ca.y }, { x, y: cb.y }, sideB], known);
	};
	const straightens = (turn: Turn): boolean => turn === 'begin' || turn === 'end';
	const roomy = (turn: Turn, gap: number, turns: boolean, opposite: boolean): boolean =>
		turn === 'none' || (turn === 'middle' ? reached(gap, opposite ? 0.08 : 0.125) : turns);
	/** A line between the middle of a side and an end that is not glued. Only what lies outside of the shape is drawn. */
	const looseLine = (sides: readonly [Point, Point] | undefined): VsdRoute => {
		const [box, end] = from.free ? [b, ca] : [a, cb];
		const middles = [{ x: box.left, y: mean(box.bottom, box.top) }, { x: box.right, y: mean(box.bottom, box.top) }, { x: mean(box.left, box.right), y: box.bottom }, { x: mean(box.left, box.right), y: box.top }];
		const [near, next] = middles.map((at) => ({ at, length: Math.hypot(at.x - end.x, at.y - end.y) })).sort((p, q) => p.length - q.length);
		const at = sides ? sides[from.free ? 1 : 0] : near!.at;
		const start = enterBox(box, end, at);
		// To an end beside no side the line starts at a corner, or a little beside it: rounding in Visio decides that.
		const isBeside = gapX <= EPSILON || gapY <= EPSILON;
		return along(from.free ? [end, start] : [start, end], isBeside && !isInside(end, box) && (!!sides || next!.length - near!.length > 1e-4));
	};
	const tall = UPRIGHT_STYLES[style];
	if (tall) {
		if (isLoose && tall === 'none' && gapY <= EPSILON && !facingY) return looseLine([topA, topB]);
		if (gapY > EPSILON) return upright(tall, roomy(tall, gapY, turnsY, oppositeX));
		return straightens(tall) ? horizontal(facingY) : sideways(tall, facingY && roomy(tall, gapX, true, oppositeY));
	}
	const flat = SIDEWAYS_STYLES[style];
	if (flat) {
		if (isLoose && flat === 'none' && gapX <= EPSILON && !facingX) return looseLine([sideA, sideB]);
		if (gapX > EPSILON) return sideways(flat, roomy(flat, gapX, turnsX, oppositeY));
		return straightens(flat) ? vertical(facingX) : upright(flat, facingX && roomy(flat, gapY, true, oppositeX));
	}
	if (style === STRAIGHT) {
		if (facingY) return horizontal(true);
		if (facingX) return vertical(true);
		if (isLoose && !(from.free && to.free)) return looseLine(undefined);
		const line = vsdObliqueLine(a, b);
		const corners = [{ x: sideA.x, y: topA.y }, { x: sideB.x, y: topB.y }];
		// At points only the line between corners was measured.
		const known = !!line && from.upright && to.upright && (!(pinned || from.free || to.free) || line.every(({ x, y }, i) => x === corners[i]!.x && y === corners[i]!.y));
		return along(line ?? corners, known);
	}
	if (gapX > EPSILON && gapY > EPSILON) {
		if (style === HORIZONTAL_FIRST) return along([sideA, { x: cb.x, y: ca.y }, topB], true);
		return along([topA, { x: ca.x, y: cb.y }, sideB], style === HORIZONTAL_FIRST + 1);
	}
	const known = style === HORIZONTAL_FIRST || style === HORIZONTAL_FIRST + 1;
	return gapX > 0
		? sideways('begin', known && facingY && turnsX && shareOfX >= 0.25)
		: upright('end', known && facingX && turnsY && shareOfY >= 0.25);
}

/** A line that any two shapes can have, between the places where it meets their outlines. */
export function vsdSimpleRoute(from: VsdRouteTarget, to: VsdRouteTarget): VsdRoute {
	const [a, b] = [centreOf(from.box), centreOf(to.box)];
	const begin = meet(from, b, a)?.point ?? a;
	const end = meet(to, a, b)?.point ?? b;
	return { path: [begin, end], known: false };
}

/** The path that Visio leads between two places. `known` is false where samples did not all agree. */
export function vsdRoute(...args: Parameters<typeof leadVsdRoute>): VsdRoute | undefined {
	const [from, to, style = 0, , spacing = VSD_USUAL_SPACING] = args;
	const route = leadVsdRoute(...args);
	return route?.known && isRightAngledVsdStyle(style) && (style === NETWORK || isUsualVsdSpacing(spacing)) && isVsdWayDoubtful(route.path, from, to, style) ? { ...route, known: false } : route;
}

/** Whether a path comes within `room` of a box. */
export function vsdRouteTouches({ path }: Pick<VsdRoute, 'path'>, box: VsdBox, room: number): boolean {
	return path.slice(1).some((to, i) => {
		const from = path[i]!;
		return (
			Math.min(from.x, to.x) - room < box.right &&
			Math.max(from.x, to.x) + room > box.left &&
			Math.min(from.y, to.y) - room < box.top &&
			Math.max(from.y, to.y) + room > box.bottom
		);
	});
}

/** Stored values of a connector with this path. `glued` holds the formulas of ends that stay where
 * they are glued to a connection point, and null for ends that are not glued. */
export function vsdRouteRecords(
	connectorId: number,
	path: readonly Point[],
	glued: readonly (Uint8Array | null | undefined)[] = [],
) {
	const begin = path[0]!;
	const end = path.at(-1)!;
	const inches = (...values: number[]): Uint8Array[] =>
		values.flatMap((value) => [Uint8Array.of(0x40), f64(value)]);
	// A connector that has nearly no width or height gets room to be selected.
	const thinX = Math.abs(end.x - begin.x) < THICKNESS - EPSILON;
	const thinY = Math.abs(end.y - begin.y) < THICKNESS - EPSILON;
	const roomFor = (step: number): number => (step < -EPSILON ? -THICKNESS : THICKNESS);
	const width = thinX ? roomFor(end.x - begin.x) : end.x - begin.x;
	const height = thinY ? roomFor(end.y - begin.y) : end.y - begin.y;
	const guarded = (cell: number, thick: boolean): Uint8Array =>
		thick
			? vsdFormula(cell, Uint8Array.of(0x40), f64(cell === 2 ? width : height), code.call(GUARD))
			: vsdFormula(cell, code.cell(cell + 10), code.cell(cell + 8), code.subtract, code.call(GUARD));
	const transform = joinBytes([
		...inches(
			mean(begin.x, end.x),
			mean(begin.y, end.y),
			width,
			height,
			width / 2,
			height / 2,
		),
		Uint8Array.of(0x50),
		f64(0),
		Uint8Array.of(0, 0, 0, 1, 0, 0),
		guarded(2, thinX),
		guarded(3, thinY),
	]);
	const at = (row: number, cell: number) => ({ section: OBJECT, row, cell });
	const readers = (cell: number, size: number): Uint8Array =>
		vsdCellBlock(3, cell, vsdDependent(connectorId, at(TRANSFORM_ROW, size)));
	const glue = (cell: number): Uint8Array => {
		const kept = glued[cell];
		if (kept === null) return new Uint8Array();
		if (kept) return vsdCellBlock(2, cell, kept);
		const [own, other] = cell < 2 ? [0x66, 0x67] : [0x67, 0x66];
		return vsdFormula(
			cell,
			code.cell(own),
			code.cell(other),
			code.cell(0x65),
			Uint8Array.of(0x7a, 0x70, 0, 0, 0x40),
		);
	};
	const endpoints = joinBytes([
		...inches(begin.x, begin.y, end.x, end.y),
		Uint8Array.of(1, 0),
		...(thinX ? [] : [readers(2, 2), readers(0, 2)]),
		...(thinY ? [] : [readers(3, 3), readers(1, 3)]),
		...[0, 1, 2, 3].map(glue),
	]);
	// A path without a width runs through the middle of its room.
	const shift = {
		x: width / 2 - mean(begin.x, end.x),
		y: height / 2 - mean(begin.y, end.y),
	};
	const points = path.map(({ x, y }) => ({ x: x + shift.x, y: y + shift.y }));
	return { transform, endpoints, points, size: { x: width, y: height }, label: middle(points), middle: middle(path) };
}

/** Point half way along a path, where Visio puts the text. */
function middle(points: readonly Point[]): Point {
	const lengths = points.slice(1).map((to, i) => Math.hypot(to.x - points[i]!.x, to.y - points[i]!.y));
	let rest = lengths.reduce((a, b) => a + b, 0) / 2;
	for (let i = 0; i < lengths.length; i++) {
		const [from, to] = [points[i]!, points[i + 1]!];
		if (rest <= lengths[i]! && lengths[i]) {
			const share = rest / lengths[i]!;
			return { x: from.x + (to.x - from.x) * share, y: from.y + (to.y - from.y) * share };
		}
		rest -= lengths[i]!;
	}
	return points[0]!;
}

/** Whether a path is straight or has a single bend. */
function hasOneVsdBend(path: readonly VsdRoutePoint[]): boolean {
	const isLevel = (axis: 'x' | 'y', i: number): boolean =>
		Math.abs(path[i - 1]![axis] - path[i]![axis]) < 1e-6 && Math.abs(path[i]![axis] - path[i + 1]![axis]) < 1e-6;
	return path.filter((_, i) => i > 0 && i < path.length - 1 && !isLevel('x', i) && !isLevel('y', i)).length < 2;
}

/** Path of a connector where some shapes only count once it takes more than one bend: those with `ObjType` 0 that no
 * connector is glued to. */
export function vsdRoutePast(
	from: VsdRouteTarget,
	to: VsdRouteTarget,
	style: number,
	obstacles: readonly VsdRouteObstacle[],
	passed: readonly VsdRouteObstacle[],
	spacing: VsdRouteSpacing,
	pieces: readonly VsdRouteObstacle[] = [],
): VsdRoute | undefined {
	const direct = vsdRoute(from, to, style, obstacles, spacing, pieces);
	if (!passed.length || !direct || hasOneVsdBend(direct.path)) return direct;
	return vsdRoute(from, to, style, [...obstacles, ...passed], spacing, pieces);
}
