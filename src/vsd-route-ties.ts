/** Which of several equally good paths between two connection points Visio takes, and when it takes one with more
 * corners because it is shorter.
 *
 * Visio seems to find the paths one after another and to keep the first one unless a later one is better. More than
 * four corners cost a tenth of the length for each corner. The rules were found on about 14,000 connectors that
 * Visio 16 drew between two shapes. */
import type { VsdBox } from './vsd-route-boxes.js';
import type { VsdMazeEnd } from './vsd-route-maze.js';

const EPSILON = 1e-6;
/** Share of the shorter side of each box that two boxes face each other with at least. */
const FACING = 0.1;
/** What each corner after the fourth costs, as a share of the length. */
const CORNER = 0.1;
const FREE_CORNERS = 4;
/** Lengths that come so close to a limit are left to rounding. */
const ROUNDING = 1e-3;

/** How two boxes lie to each other: whether they face each other along an axis, and if not whether they are nearer
 * than an avenue and a block. */
export interface VsdBoxPlace {
	readonly facesX: boolean;
	readonly facesY: boolean;
	readonly nearX: boolean;
	readonly nearY: boolean;
	/** Where the middle of the second box lies: -1, 0 or 1. */
	readonly dx: number;
	readonly dy: number;
	/** The numbers are at a limit, so that rounding decides. */
	readonly isEdge: boolean;
}

export function vsdBoxPlace(a: VsdBox, b: VsdBox, limit: { readonly x: number; readonly y: number }): VsdBoxPlace {
	const shorter = (box: VsdBox): number => Math.min(box.right - box.left, box.top - box.bottom);
	const facing = FACING * (shorter(a) + shorter(b));
	const [apartX, apartY] = [
		facing - Math.min(a.right, b.right) + Math.max(a.left, b.left),
		facing - Math.min(a.top, b.top) + Math.max(a.bottom, b.bottom),
	];
	const [facesX, facesY] = [apartX <= EPSILON, apartY <= EPSILON];
	const sign = (value: number): number => (Math.abs(value) < EPSILON ? 0 : Math.sign(value));
	return {
		facesX, facesY, nearX: apartX < limit.x - EPSILON, nearY: apartY < limit.y - EPSILON,
		dx: sign(b.left + b.right - a.left - a.right), dy: sign(b.bottom + b.top - a.bottom - a.top),
		isEdge: !facesX && !facesY && (Math.abs(apartX - limit.x) < EPSILON || Math.abs(apartY - limit.y) < EPSILON),
	};
}

/** What a path costs: lengths are those without the lines straight out of both sides. */
export interface VsdPathCost {
	readonly corners: number;
	readonly length: number;
}

const extra = (fewer: number, more: number): number =>
	CORNER * (Math.max(0, more - FREE_CORNERS) - Math.max(0, fewer - FREE_CORNERS));

/** Whether a path with more corners is taken instead of one with fewer; undefined where that is not known. */
export function takesVsdCorners(from: VsdMazeEnd, to: VsdMazeEnd, { dx, dy }: VsdBoxPlace, fewer: VsdPathCost, more: VsdPathCost, isAround = false): boolean | undefined {
	if (isAround) {
		// Here the corners cost nothing.
		return more.length < fewer.length * (1 - ROUNDING) || undefined;
	}
	const cost = extra(fewer.corners, more.corners);
	// Found after the one with fewer corners, it must beat that with its costs. Found before, the other one must beat it.
	const [after, before] = [more.length * (1 + cost) - fewer.length, more.length - fewer.length * (1 - cost)];
	const sides = from.side + to.side;
	const isLater = fewer.corners === 3 ? !(sides === 'BR' || sides === 'RB' || ((sides === 'BL' || sides === 'TR') && dx < 0 && dy < 0))
		: fewer.corners !== 4 ? undefined
			: sides === 'LR' || (sides === 'BT' && dx > 0) || (sides === 'TB' && dx > 0) ? true
				: sides === 'RL' && dy > 0 ? false : undefined;
	const answers = [...(isLater === false ? [] : [after]), ...(isLater ? [] : [before])]
		.map((value) => (Math.abs(value) < ROUNDING ? undefined : value < 0));
	return answers.every((answer) => answer === answers[0]) ? answers[0] : undefined;
}

/** Whether a way with five corners around a shape, longer by `longer` than one of `length` with three, is so nearly as short
 * that it is not known which one is taken. For some sides that has only been seen where they are equal. */
export function isVsdRoundTie(from: VsdMazeEnd, to: VsdMazeEnd, longer: number, length: number): boolean {
	return longer < length * (['BR', 'TR', 'RT'].includes(from.side + to.side) ? ROUNDING : 0.01);
}

/** Sides and lines where a second path as good as the first one is found after one with fewer corners. */
const TURNED = new Set(['BL53', 'LB53', 'LT53', 'TL52', 'TL53', 'TR52', 'TB63', 'LR63']);

/** Whether Visio takes the other one of two equally good paths because one with fewer corners came between them: that
 * beats the first, and is beaten by the second. Undefined where rounding decides. */
export function isVsdTieTurned(from: VsdMazeEnd, to: VsdMazeEnd, line: number, { dx }: VsdBoxPlace, fewer: VsdPathCost, more: VsdPathCost): boolean | undefined {
	const sides = from.side + to.side;
	if (!TURNED.has(`${sides}${more.corners}${line}`) || (sides === 'TB' && dx <= 0)) return false;
	const past = fewer.length * (1 - extra(fewer.corners, more.corners)) - more.length;
	return Math.abs(past) < ROUNDING ? undefined : past < 0;
}

/** Side of the first shape on which the connector goes, of two ways with four corners that mirror each other; of no use
 * where the pads of the two just touch. */
export function vsdMirrorSide(from: VsdMazeEnd, to: VsdMazeEnd, { dx, dy }: VsdBoxPlace): 'R' | 'L' | 'T' | 'B' {
	const [a, b] = [from.box, to.box];
	switch (from.side + to.side) {
		case 'BB': return dy > 0 ? 'R' : 'L';
		case 'LL': return dx > 0 ? 'B' : 'T';
		case 'BT': return dx > 0 ? 'L' : 'R';
		case 'TB': return dx === 0 && b.right - b.left > a.right - a.left + EPSILON ? 'L' : 'R';
		case 'LR': return dy < 0 || (dy === 0 && a.top - a.bottom > b.top - b.bottom + EPSILON) ? 'B' : 'T';
		case 'RL': return dy < 0 ? 'B' : 'T';
		default: return from.side === 'T' ? 'R' : 'T';
	}
}

/** Room between two shapes up to which a line between them was not always where the rules say. */
const LEAST_LANE = 0.5;

/** Whether the first of two equally good lines is taken on a way with five corners around a shape that sticks out, where
 * the other end lies far enough on the other side for the corners to cost nothing. */
export function isVsdRoundTurnEarly({ side: start, box: a }: VsdMazeEnd, { side: goal, box: b }: VsdMazeEnd, line: number): boolean | undefined {
	const sides = start + goal;
	// With the shapes even on the side that is passed, or hardly any room, some lines differ.
	if (['left', 'right', 'bottom', 'top'].some((edge) => isLevel(a[edge as keyof VsdBox], b[edge as keyof VsdBox]))) return undefined;
	if (line === 3) {
		if (sides !== 'LB' && sides !== 'RT') return false;
		return Math.max(b.left - a.right, a.left - b.right) > LEAST_LANE + EPSILON || undefined;
	}
	if (line !== 2) return undefined;
	// Here it depends on whether the second shape sticks out on the far side too.
	const [far, own] = sides === 'LT' ? [b.right, a.right] : [a.bottom, b.bottom];
	if (sides === 'LT' || sides === 'TL') return Math.abs(far - own) < 0.065 ? undefined : far > own;
	return start === 'B' || start === 'T';
}

/** Differences around a limit within which no samples were taken. */
const DOUBT = 0.008;
const isBelow = (value: number, limit: number): boolean | undefined => (Math.abs(value - limit) < DOUBT ? undefined : value < limit);
const isLevel = (a: number, b: number): boolean => Math.abs(a - b) < EPSILON;
/** Near to zero, but not zero. */
const isBarely = (a: number, b: number): boolean => !isLevel(a, b) && Math.abs(a - b) < DOUBT;

/** The same for the second line of four corners between sides that look apart. The limits are in 1/16 inch. */
function isSecondLineEarly(from: VsdMazeEnd, to: VsdMazeEnd, { facesX, facesY, nearX, nearY, dx, dy }: VsdBoxPlace): boolean | undefined {
	const [a, b] = [from.box, to.box];
	switch (from.side + to.side) {
		case 'RL': return false;
		case 'BT':
			if (!facesY || dx >= 0) return true;
			return isBarely(a.bottom, b.bottom) ? undefined : !isLevel(a.bottom, b.bottom);
		case 'LR':
			if (dy > 0 && facesX && isLevel(a.right, b.right)) return true;
			if (dy > 0) return facesX ? not(isBelow(b.right - a.right, 1 / 16)) : dx <= 0 ? false : isBelow(b.left - a.right, 5 / 16);
			if (facesX || facesY || !nearX || nearY || dx >= 0 || dy === 0) return false;
			return isBarely(a.left, b.right) ? undefined : isLevel(a.left, b.right);
		case 'TB':
			if (dx > 0) {
				if (facesY || !nearY || dy <= 0) return true;
				return nearX || isBarely(a.top, b.bottom) ? undefined : !isLevel(a.top, b.bottom);
			}
			if (dx === 0) return undefined;
			if (facesY && isLevel(a.top, b.top)) return false;
			if (facesY) return dy > 0 ? isBelow(b.bottom - a.bottom, 1 / 16) : dy < 0 ? not(isBelow(b.top - a.top, -1 / 16)) : isBarely(a.bottom, b.bottom) ? undefined : b.bottom < a.bottom - EPSILON;
			// Close above and near beside, samples differ.
			if (dy > 0 && nearX && b.bottom > a.top + EPSILON && b.bottom < a.top + 0.17) return undefined;
			if (dy > 0) return isBarely(a.top, b.bottom) ? undefined : b.bottom > a.top - EPSILON;
			return isBelow(b.top - a.bottom, -5 / 16);
		default: return undefined;
	}
}

const not = (value: boolean | undefined): boolean | undefined => (value === undefined ? undefined : !value);

/** Whether the path turns at the first of the places where line `line` of equally good paths could end; undefined
 * where no rule was found. */
export function isVsdTurnEarly(from: VsdMazeEnd, to: VsdMazeEnd, corners: number, line: number, place: VsdBoxPlace): boolean | undefined {
	const { facesX, facesY, nearX, nearY, dy } = place;
	const isUpright = from.side === 'T' || from.side === 'B';
	switch (corners * 10 + line) {
		case 21: return !isUpright || facesX || !nearX || nearY;
		case 31: return !isUpright && !facesY;
		case 32: return isUpright || facesX;
		case 41: return from.side === to.side || undefined;
		case 43: return from.side === to.side ? false : undefined;
		case 42: return isSecondLineEarly(from, to, place);
		case 52: return ['BR', 'TL'].includes(from.side + to.side);
		// One sample of eight between close shapes went the other way.
		case 53: if (from.side + to.side === 'RB' && facesY && from.box.left - to.box.right < 0.5625) return undefined;
			return ['BL', 'LB', 'RT', 'TR'].includes(from.side + to.side);
		case 63: return { LR: dy > 0, RL: dy < 0, BT: false, TB: false }[from.side + to.side];
		default: return undefined;
	}
}
