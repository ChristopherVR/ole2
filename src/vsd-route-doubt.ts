/** Lines between right angles for which no rule holds in every sample.
 *
 * They were found where two shapes hardly face each other, where two sides are nearly level and where two shapes lie
 * close together: about 1 of 100 samples drawn for this had another way there. Networks (`RouteStyle` 9) differ from the other right-angled styles in some
 * places. All of these are refused. */
import type { VsdBox } from './vsd-route-boxes.js';

const EPSILON = 1e-6;
/** Half an avenue: the room that lines keep from shapes. */
const PAD = 0.1875;
/** Between shapes nearer than this the room of one reaches that of the other. */
const CLOSE = 2 * PAD;
/** A line out of a side that runs as near as this beside the other shape may turn at once. */
const BESIDE = 0.17;
const NETWORK = 9;

interface Point {
	readonly x: number;
	readonly y: number;
}

/** An end of a line. `at` tells the shape of a point; `box` is then only the point. */
export interface VsdDoubtEnd {
	readonly box: VsdBox;
	readonly at?: { readonly box: VsdBox } | undefined;
	readonly free?: boolean | undefined;
}

const shorterOf = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
const isUpright = (a: Point, b: Point): boolean => Math.abs(a.x - b.x) < EPSILON;

/** Whether a box lies on the side to which a line leaves. */
const isTowards = (start: Point, next: Point, box: VsdBox): boolean => isUpright(start, next)
	? (next.y > start.y ? box.bottom >= start.y - EPSILON : box.top <= start.y + EPSILON)
	: (next.x > start.x ? box.left >= start.x - EPSILON : box.right <= start.x + EPSILON);

/** Whether a line that leaves a point runs through or close beside the other shape. */
function runsBeside([start, next]: readonly [Point, Point], box: VsdBox): boolean {
	const [ray, low, high] = isUpright(start, next) ? [start.x, box.left, box.right] : [start.y, box.bottom, box.top];
	return isTowards(start, next, box) && Math.max(low - ray, ray - high) < BESIDE;
}

/** Whether a line first runs far along the other shape, although it could turn between the two. Of the
 * lines at the end only the shorter ones took another way. */
function passesGap([start, next]: readonly [Point, Point], gapX: number, gapY: number, longest: number): boolean {
	const upright = isUpright(start, next);
	const length = Math.abs(upright ? next.y - start.y : next.x - start.x);
	const gap = upright ? gapX : gapY;
	return gap >= PAD - EPSILON && Math.max(gapX, gapY) < CLOSE - EPSILON && length > 3 * PAD - EPSILON && length < longest;
}

/** Whether a line first runs along the other shape near a side of it that is nearly level with the one it leaves. Two
 * of 60 such lines kept the room from the other shape. */
function isNearlyLevel([start, next]: readonly [Point, Point], box: VsdBox, gapX: number, gapY: number): boolean {
	const upright = isUpright(start, next);
	const gap = upright ? gapX : gapY;
	if (gap < -EPSILON || gap > 4 * PAD - EPSILON) return false;
	const [at, isUp] = upright ? [start.y, next.y > start.y] : [start.x, next.x > start.x];
	const side = upright ? (isUp ? box.top : box.bottom) : isUp ? box.right : box.left;
	const above = isUp ? at - side : side - at;
	return above > (gap < CLOSE ? -1 / 16 : EPSILON) && above < 1 / 16 - EPSILON && Math.abs(above) > EPSILON;
}

/** Whether a line runs down out of one shape, up between the two and down into the other, where they are nearly on a
 * level and less than half an inch apart. There Visio kept the room from the other shape than expected. */
function isDownTwice(path: readonly Point[], gapX: number, gapY: number, facing: number): boolean {
	return path.length === 6 && isUpright(path[0]!, path[1]!) && path[1]!.y < path[0]!.y && path[5]!.y < path[4]!.y &&
		gapX > EPSILON && gapX < 0.5 - EPSILON && gapY > -facing + EPSILON && gapY < 0.2;
}

/** Whether a line goes back past its own shape to one that faces it from behind, on a side where both are nearly level,
 * and then turns three times more. It can cross the gap at the room of either shape. */
function turnsBehind(path: readonly Point[], [start, next, third]: readonly [Point, Point, Point], own: VsdBox, box: VsdBox): boolean {
	if (path.length !== 7 || isTowards(start, next, box)) return false;
	const upright = isUpright(start, next);
	const isHigh = upright ? third.x > next.x : third.y > next.y;
	const side = ({ left, right, bottom, top }: VsdBox): number => upright ? (isHigh ? right : left) : isHigh ? top : bottom;
	const apart = Math.abs(side(own) - side(box));
	return apart > EPSILON && apart < 1 / 16 - EPSILON;
}

/** Whether the longest line of a path runs outside both shapes and keeps less than the usual room from one of them. */
function isShortOutside(path: readonly Point[], boxes: readonly VsdBox[]): boolean {
	return path.slice(2, -1).some((to, i) => {
		const from = path[i + 1]!;
		const upright = isUpright(from, to);
		const at = upright ? to.x : to.y;
		const [low, high] = upright ? [Math.min(from.y, to.y), Math.max(from.y, to.y)] : [Math.min(from.x, to.x), Math.max(from.x, to.x)];
		const sides = boxes.map((box) => upright ? [box.left, box.right, box.bottom, box.top] as const : [box.bottom, box.top, box.left, box.right] as const);
		if (!sides.every(([near]) => at < near) && !sides.every(([, far]) => at > far)) return false;
		return sides.some(([near, far, start, end]) => start < high - EPSILON && end > low + EPSILON && Math.max(near - at, at - far) < PAD - EPSILON);
	});
}

function isNetworkDoubtful(path: readonly Point[], from: VsdDoubtEnd, to: VsdDoubtEnd, [first, last]: readonly [VsdBox, VsdBox], gapX: number, gapY: number, facing: number): boolean {
	const upright = isUpright(path[0]!, path[1]!);
	const along = upright ? gapY : gapX;
	if (from.at && to.at) {
		if ((path.length === 4 || path.length === 5) && along > EPSILON && along < CLOSE - EPSILON && isTowards(path[0]!, path[1]!, last)) return true;
		// Out of the bottom and into the top, or the other way.
		if (path.length !== 4 || !upright || (path[1]!.y > path[0]!.y) !== (path[3]!.y > path[2]!.y)) return false;
		const turn = path[1]!.y;
		return Math.abs(Math.max(last.bottom - turn, turn - last.top) - PAD) > EPSILON && -gapX < facing;
	}
	if (from.free || to.free) return path.length === 4 && along < EPSILON;
	// Around its own shape the line may take the other way.
	const [start, next, other] = from.at ? [path[0]!, path[1]!, last] : [path.at(-1)!, path.at(-2)!, first];
	if (path.length > 4 && !isTowards(start, next, other)) return true;
	return path.length === 4 ? -along >= facing - EPSILON
		: path.length === 3 && Math.max(gapX, gapY) < CLOSE + 0.05;
}

/** Whether a line leaves a point at the top and goes back down around a wider whole shape. It takes the left side in
 * most samples and the right one in others. */
function isAroundWider([start, next]: readonly [Point, Point], own: VsdBox, whole: VsdBox): boolean {
	return isUpright(start, next) && next.y > start.y && whole.top < own.bottom && whole.left < own.left - EPSILON && whole.right > own.right + EPSILON;
}

/** Whether a line that leaves a point away from a whole shape turns around the farther end of its own shape. Visio takes
 * the shorter way, to the middle of the side of the whole shape that it meets first. */
function isLongWayBack([start, next, turn]: readonly Point[], length: number, own: VsdBox, whole: VsdBox): boolean {
	const upright = isUpright(start!, next!);
	// Seen as if the line left to the right or to the left.
	const flat = ({ left, right, bottom, top }: VsdBox) => upright ? { near: bottom, far: top, low: left, high: right } : { near: left, far: right, low: bottom, high: top };
	const [out, across] = upright ? [next!.y, next!.x] : [next!.x, next!.y];
	const [mine, other] = [flat(own), flat(whole)];
	const isHigh = (upright ? turn!.x : turn!.y) > across;
	const level = isHigh ? mine.low - PAD : mine.high + PAD;
	const isInside = level > other.low && level < other.high;
	const goal = isInside ? (out > other.far ? other.far : other.near) : (other.near + other.far) / 2;
	const rest = isInside ? 0 : Math.min(Math.abs(level - other.low), Math.abs(level - other.high));
	const usual = Math.abs(upright ? next!.y - start!.y : next!.x - start!.x);
	return usual + Math.abs(level - across) + Math.abs(out - goal) + rest < length + EPSILON;
}

const lengthOf = (path: readonly Point[]): number =>
	path.slice(1).reduce((sum, { x, y }, i) => sum + Math.abs(x - path[i]!.x) + Math.abs(y - path[i]!.y), 0);

/** Whether Visio may take another way than this path between right angles. */
export function isVsdWayDoubtful(path: readonly Point[], from: VsdDoubtEnd, to: VsdDoubtEnd, style: number): boolean {
	const [a, b] = [from.at?.box ?? from.box, to.at?.box ?? to.box];
	const gapX = Math.max(b.left - a.right, a.left - b.right);
	const gapY = Math.max(b.bottom - a.top, a.bottom - b.top);
	const facing = 0.1 * (shorterOf(a) + shorterOf(b));
	if (from.at && to.at) {
		const hardly = (over: number, apart: number): boolean => apart > EPSILON && over < -EPSILON && over > -facing + EPSILON;
		const [first, last] = [[path[0]!, path[1]!], [path.at(-1)!, path.at(-2)!]] as const;
		if (path.length === 5 && (hardly(gapX, gapY) || hardly(gapY, gapX)) && (runsBeside(first, b) || runsBeside(last, a))) return true;
		if (path.length === 5 && (isNearlyLevel(first, b, gapX, gapY) || isNearlyLevel(last, a, gapX, gapY))) return true;
		if (path.length === 5 && (passesGap(first, gapX, gapY, Infinity) || passesGap(last, gapX, gapY, 4 * PAD))) return true;
		if (turnsBehind(path, [path[0]!, path[1]!, path[2]!], a, b) || turnsBehind(path, [path.at(-1)!, path.at(-2)!, path.at(-3)!], b, a)) return true;
		if (isDownTwice(path, gapX, gapY, facing)) return true;
		if (path.length > 5 && Math.max(gapX, gapY) < CLOSE - EPSILON && isShortOutside(path, [a, b])) return true;
	}
	if (path.length === 5 && !from.free && !to.free && !!from.at !== !!to.at &&
		(from.at ? isAroundWider([path[0]!, path[1]!], a, b) : isAroundWider([path.at(-1)!, path.at(-2)!], b, a))) return true;
	if (path.length >= 5 && !from.free && !to.free && !!from.at !== !!to.at) {
		const [out, own, whole] = from.at ? [path, a, b] : [[...path].reverse(), b, a];
		if (!isTowards(out[0]!, out[1]!, whole) && (path.length > 6 || isLongWayBack(out, lengthOf(path), own, whole))) return true;
	}
	return style === NETWORK && !!(from.at || to.at) && isNetworkDoubtful(path, from, to, [a, b], gapX, gapY, facing);
}
