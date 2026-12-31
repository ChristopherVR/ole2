/** Where Visio ends a connector at a whole shape when its other end is glued to a point on the side of
 * another shape. The path between both ends is then the one between two points.
 *
 * The end lies in the middle of a side, or in the middle of the part of a side that reaches past the other
 * shape, or straight ahead of the point. Which side is taken was found on 6,600 connectors that Visio 16
 * drew. The tables hold the places in which all of them agree; for the others there is no answer. */
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';
import { vsdFewestCorners, type VsdMazeEnd } from './vsd-route-maze.js';

type Side = VsdMazeEnd['side'];

/** For the side of the point: the sides that come into question where the whole shape lies to the lower left, upper
 * left, lower right and upper right. Of two, the one with the shorter way is taken, or the first. */
const FROM_POINT: Readonly<Record<Side, readonly [string, string, string, string]>> = {
	B: ['R', 'RB', 'L', 'LB'], L: ['T', 'B', 'L', 'LB'], R: ['RT', 'RB', 'T', 'B'], T: ['RT', 'R', 'L', 'L'],
};
const TO_POINT: Readonly<Record<Side, readonly [string, string, string, string]>> = {
	B: ['R', 'B', 'L', 'B'], L: ['T', 'B', 'TL', 'B'], R: ['T', 'B', 'T', 'B'], T: ['T', 'R', 'TL', 'L'],
};

/** The same places for shapes closer than `APART`, down to those that touch in a corner: whether these sides hold
 * where the shapes are closer beside each other (`x`), above each other (`y`), both (`b`) or neither (`-`), or whether no other
 * rule holds there (`n`). */
const CLOSE_FROM: Readonly<Record<Side, string>> = { B: 'b-b-', L: 'bbb-', R: 'xxbb', T: '-b-b' };
const CLOSE_TO: Readonly<Record<Side, string>> = { B: 'bbbb', L: 'bbn-', R: '--bb', T: 'bbyb' };

/** Shapes that lie beside, above or below one another. The key says whether the connector begins or ends at
 * the point (`B`, `E`), the side of the point and where the whole shape lies (`l`, `r`, `d`, `u`).
 *
 * An entry begins with the place of the point against the whole shape (0 before it, 1 at its start, 2 within, 3 at
 * its end, 4 past it) and with that of the middle of the whole shape against the other one (`-` before it, `0`
 * within, `+` past it). The side follows and the place on it: `m` for its middle, `v` and `^` for the middle of
 * the part that lies before or past the other shape, `|` for straight ahead. */
const FACING: Readonly<Record<string, string>> = {
	BBd: '0+Lm 00Lm 3-T| 30T| 4-Rm 40Rm',
	BBl: '0+Bm 00Bm 10Bm 20Rv',
	BBr: '0+Bm 00Bm 10Bm',
	BBu: '0+B^ 4-Bv',
	BLd: '10Lm 20Tv',
	BLl: '0+Bm 00Bm 4-Tm 40Tm',
	BLr: '0+L^ 3-Lv 4-Lv',
	BLu: '00Lm 10Lm 20Bv',
	BRd: '30Rm',
	BRl: '00Tm 1+R^ 10Tm 3-Rv 4-Rv 40Bm',
	BRr: '0+Bm 00Bm 4-Tm 40Tm',
	BRu: '20B^ 40Rm',
	BTd: '2+Lm 30Lm',
	BTl: '30Tm 4-Tm 40Tm',
	BTr: '20L^ 30Tm 40Tm',
	BTu: '0+Lm 00Lm 4-Rm 40Rm',
	EBd: '0+Lm 00Lm 10T| 4-Rm 40Rm',
	EBl: '00Rm 10Bm',
	EBr: '00Lm 10Bm 20Lv',
	EBu: '0+B^ 00Bm 10Bm 4-Bv',
	ELd: '00Tm 10Lm 20Tv',
	ELl: '0+Bm 00Bm 4-Tm 40Tm',
	ELr: '1+L^',
	ELu: '00Bm 10Lm 2-Bv',
	ERd: '30Rm 40Tm',
	ERl: '40Bm',
	ERr: '0+Bm 00Bm 4-Tm 40Tm',
	ERu: '30Rm 40Bm',
	ETd: '10Tm 30Lm 4-Tv',
	ETl: '30Tm',
	ETr: '20L^ 30Tm 40Lm',
	ETu: '0+Lm 00Lm 20B| 30B| 4-Rm 40Rm',
};

type Measure = 'gap' | 'before' | 'savedB' | 'savedT';
/** Entries that hold only from or up to some measure: the gap between the shapes, how far the whole shape begins
 * before the other one, or how much longer the way to its bottom or top is than that to the side in the entry; that one says nothing
 * of shapes closer than `SURE_GAP`. */
const SURE_GAP = 0.52;
const LIMITED: Readonly<Record<string, readonly (readonly [entry: string, measure: Measure, least: number, most: number])[]>> = {
	BLr: [['20Bm', 'before', 0.2, Infinity], ['40Bm', 'before', -0.1, Infinity]],
	BTd: [['20Lm', 'before', 0.36, Infinity], ['20Tm', 'before', -Infinity, -0.25], ['40Lm', 'before', 0, Infinity]],
	ELr: [['20Bm', 'before', 0.1, Infinity]],
	ETd: [['20Lm', 'before', 0.2, Infinity], ['40Lm', 'before', 0, Infinity]],
	BBu: [['20Bm', 'before', -Infinity, -0.19]],
	BLd: [['00Lm', 'gap', 0.5, Infinity], ['0+Lm', 'before', -Infinity, -0.3], ['0+Lm', 'gap', 0.52, Infinity]],
	BRd: [['4-Rm', 'savedT', 0, Infinity], ['40Rm', 'gap', 0.5, Infinity]],
	ETl: [['40Rm', 'gap', 0.45, Infinity]],
	BLu: [['0+Lm', 'savedB', -0.1, Infinity]],
	BRl: [['0+R^', 'savedB', 0.8, Infinity]],
	BRu: [['4-Rm', 'savedB', 0, Infinity]],
};

const EPSILON = 1e-6;
/** Shapes closer than this take other sides. */
const APART = 0.375;
/** Ways that are nearly equally long are left to rounding. */
const ROUNDING = 1e-3;
const SIDES: readonly Side[] = ['B', 'R', 'T', 'L'];
/** Next to an end of a shape the choice changes, somewhere in these widths. */
const PAST = 0.126;
const WITHIN = 0.249;
const MIDDLE = 0.06;
/** Shapes that have less of a range in common are nearly oblique: a part of a side is not taken for sure. */
const LEAST_COMMON = 0.06;
/** Where the other shape reaches past both ends equally far, either way was seen. */
const UNEVEN = 0.01;
const MIDDLE_PAST = 0.187;

/** Middle of a side. */
const middleOf = (box: VsdBox, side: Side): VsdRoutePoint => ({
	x: side === 'L' ? box.left : side === 'R' ? box.right : (box.left + box.right) / 2,
	y: side === 'B' ? box.bottom : side === 'T' ? box.top : (box.bottom + box.top) / 2,
});

const isUpright = (side: Side): boolean => side === 'L' || side === 'R';
const rangeOf = (box: VsdBox, upright: boolean): readonly [number, number] => (upright ? [box.bottom, box.top] : [box.left, box.right]);

/** Place of the point against the range of the whole shape. */
function placeOf(point: number, low: number, high: number): number | undefined {
	const [before, past] = [low - point, point - high];
	if (Math.abs(before) < EPSILON) return 1;
	if (Math.abs(past) < EPSILON) return 3;
	if (before >= PAST) return 0;
	if (past >= PAST) return 4;
	return before <= -WITHIN && past <= -WITHIN ? 2 : undefined;
}

/** Place of a middle against a range. */
function placeOfMiddle(middle: number, low: number, high: number): string | undefined {
	if (low - middle >= MIDDLE_PAST) return '-';
	if (middle - high >= MIDDLE_PAST) return '+';
	return low - middle < MIDDLE && middle - high < MIDDLE ? '0' : undefined;
}

/** The end at `to` of a connector whose other end is `from`; undefined where no rule was found, and
 * `null` where Visio is known to take different sides. `isBegin` tells whether the connector begins at the point. */
export function vsdEndAtWhole(from: VsdMazeEnd, to: VsdBox, isBegin: boolean): VsdMazeEnd | null | undefined {
	const { box, point } = from;
	const gapX = Math.max(to.left - box.right, box.left - to.right);
	const gapY = Math.max(to.bottom - box.top, box.bottom - to.top);
	const lengthTo = (side: Side): number => {
		const end = { box: to, point: middleOf(to, side), side };
		return (isBegin ? vsdFewestCorners(from, end) : vsdFewestCorners(end, from))?.length ?? Infinity;
	};
	const endAt = (side: Side): VsdMazeEnd => ({ box: to, point: middleOf(to, side), side });
	if (gapX > -EPSILON && gapY > -EPSILON) {
		const place = (to.left > box.left ? 2 : 0) + (to.bottom > box.bottom ? 1 : 0);
		if (Math.min(gapX, gapY) < APART - EPSILON) {
			const close = (isBegin ? CLOSE_FROM : CLOSE_TO)[from.side][place]!;
			// Where they are equally close both ways, neither was seen to hold.
			const closer = Math.abs(gapX - gapY) < EPSILON ? '' : gapX < gapY ? 'x' : 'y';
			if (close !== 'b' && close !== closer) return close === 'n' ? null : undefined;
		}
		const [first, second] = [...(isBegin ? FROM_POINT : TO_POINT)[from.side][place]!] as [Side, Side?];
		if (!second) return endAt(first);
		const more = lengthTo(first) - lengthTo(second);
		if (Math.abs(more) > EPSILON && Math.abs(more) < ROUNDING) return undefined;
		return endAt(more < ROUNDING ? first : second);
	}
	const gap = Math.max(gapX, gapY);
	if (gap < APART - EPSILON) return undefined;
	const upright = gapX > gapY;
	const [[low, high], [first, last]] = [rangeOf(box, upright), rangeOf(to, upright)];
	const place = placeOf(upright ? point.y : point.x, first, last);
	const middle = placeOfMiddle((first + last) / 2, low, high);
	const common = Math.min(high, last) - Math.max(low, first);
	const key = (isBegin ? 'B' : 'E') + from.side + (upright ? (to.left > box.left ? 'r' : 'l') : to.bottom > box.bottom ? 'u' : 'd');
	const isUnsure = common < LEAST_COMMON || (gap < 0.5 - EPSILON && (key === 'BRd' || key === 'BLd'));
	if (place === undefined || !middle) return isUnsure ? null : undefined;
	const start = `${place}${middle}`;
	const [before, past] = [low - first, last - high];
	// An end nearly in line with that of the other shape can turn the way to the next side.
	if (place === 2 && before < 0 && past > -0.1 && past < 0.19) return undefined;
	if (place === 2 && before > -EPSILON && Math.abs(before - past) < UNEVEN) return undefined;
	const limited = LIMITED[key]?.filter(([text]) => text.startsWith(start));
	const entry = limited?.length
		? limited.find(([text, measure, least, most]) => {
			// Where the middle lies just outside, the entries with a measure do not hold.
			if (middle === '0' && ((first + last) / 2 < low - EPSILON || (first + last) / 2 > high + EPSILON)) return false;
			const isShorter = measure === 'savedB' || measure === 'savedT';
			if (isShorter && gap < (measure === 'savedB' ? 0.5 - EPSILON : SURE_GAP)) return false;
			const value = measure === 'gap' ? gap : measure === 'before' ? before
				: lengthTo(measure === 'savedB' ? 'B' : 'T') - lengthTo(text[2] as Side);
			return value >= least - EPSILON && value <= most + EPSILON;
		})?.[0]
		: FACING[key]?.split(' ').find((text) => text.startsWith(start));
	if (!entry) return limited?.length || isUnsure ? null : undefined;
	const [side, spot] = [entry[2] as Side, entry[3]!];
	const end = endAt(side);
	if (spot === 'm') {
		// All the way around a shape that is not in line, either of two equally long ways was seen.
		if (side !== from.side || isUpright(side) !== upright || Math.abs(before - past) < EPSILON) return end;
		const length = lengthTo(side);
		const isTied = SIDES.some((other) => other !== side && Math.abs(lengthTo(other) - length) < ROUNDING);
		return isTied ? undefined : end;
	}
	if (isBegin && isUpright(from.side) && common < LEAST_COMMON) return null;
	const across = isUpright(side);
	const [[a, b], [c, d]] = [rangeOf(box, across), rangeOf(to, across)];
	const at = spot === '|' ? (across ? point.y : point.x) : spot === '^' ? (b + d) / 2 : (a + c) / 2;
	return { ...end, point: across ? { x: end.point.x, y: at } : { x: at, y: end.point.y } };
}
