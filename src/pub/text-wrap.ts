/**
 * Room that shapes in front of a text frame leave for its lines.
 *
 * @module pub/text-wrap
 */
import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { presetName } from '../ppt/edit/shape-presets.js';
import { presetOutline } from '../object-picture/preset-path.js';
import { readLine } from '../ppt/edit/shape-format.js';
import { objectOwner, objectType, PO } from './contents.js';
import { pathOf } from './drawn-shapes.js';
import { numberOf } from './fields.js';
import { frameOf, pageTurn, shapeType, shownAngle, turnedPoint, type Rect } from './geometry.js';
import { refusePub } from './refusal.js';
import { isGroup, type PubSession, type ShapeRecord } from './session.js';
import { readWrapDistances } from './shape-effects.js';
import { SHAPE } from './shape-fields.js';
import type { Span, TextArea } from './text-flow.js';

/** Publisher puts no text in a gap beside a line or a shape that is less wide than this. */
export const NARROWEST = 9;
/** Where a shape is in the way of a line, counted from the corner of the first column. */
export interface Obstacle {
	/** Which part of a line the shape covers; undefined where it is not in the way. */
	readonly cover: (top: number, bottom: number) => Span | undefined;
	/** Sides on which text goes on; `none` leaves the whole line free. */
	readonly side: 'both' | 'left' | 'right' | 'largest' | 'none';
	/** Only the side with most room, by the rule for text that goes through a shape. */
	readonly through?: { readonly round: boolean; /** Height of a point at the lower end. */ readonly tip: number | undefined };
}

/** Parts of a line from `left` to `right` that the shapes leave free. */
function freeParts(left: number, right: number, top: number, bottom: number, obstacles: readonly Obstacle[]): Span[] {
	let parts: Span[] = [{ left, right }];
	for (const { cover, side, through } of obstacles) {
		const covered = cover(top, bottom);
		if (!covered || covered.right <= left || covered.left >= right) continue;
		let [from, to] = [covered.left, covered.right];
		let only = side === 'largest' ? (from - left >= right - to ? 'left' : 'right') : side;
		// Beside a round shape a line stays empty when no side has half of the column; beside a point at the lower end of a straight one it uses both.
		if (through?.round && Math.max(from - left, right - to) < (right - left - NARROWEST) / 2) only = 'none';
		if (through?.tip !== undefined && through.tip <= bottom) only = 'both';
		if (only === 'left' || only === 'none') to = right;
		if (only === 'right' || only === 'none') from = left;
		parts = parts.flatMap((part) => (to <= part.left || from >= part.right ? [part] : [{ left: part.left, right: from }, { left: to, right: part.right }].filter((item) => item.right > item.left)));
	}
	return parts;
}
const wide = ({ left, right }: Span): boolean => right - left >= NARROWEST;
/** A column at `across` whose text runs around the obstacles. */
export function areaAround(across: number, width: number, height: number, obstacles: readonly Obstacle[]): TextArea {
	const parts = (top: number, tall: number): Span[] => freeParts(across, across + width, top, top + tall, obstacles);
	return {
		height,
		width,
		spans: (top, tall) => (Number.isFinite(top) ? parts(top, tall).filter((part) => wide(part) || part.right - part.left === width).map(({ left, right }) => ({ left: left - across, right: right - across })) : [{ left: 0, right: width }]),
		// A line without room is left empty.
		below: (top, _tall, step) => (top < height ? top + step : undefined),
	};
}

const EMU = 12700;
/** Room beside a shape whose outline the text follows, and beside one with automatic distances. */
const AUTOMATIC = 36576 / EMU;
const WRAP = { none: 0, square: 1, tight: 2, through: 3 } as const;
const SIDES = ['both', 'left', 'right', 'largest', 'none'] as const;
const ROUND_STEPS = 360;
const CURVE_STEPS = 32;
/** Corners reach up to 8 times as far as the sides of the line. */
const LONGEST_CORNER = 8;
/** Sides are level or upright when their ends are less than this far apart, in points. */
const SLANT = 0.01;
/** Groups in groups; owners in a damaged file could form a circle. */
const MAX_DEPTH = 64;
type Point = readonly [x: number, y: number];
type Outline = readonly Point[];
/** Part of a form. Lines without an area keep text away only where they are drawn. */
interface Contour {
	readonly points: Outline;
	readonly open?: boolean;
	readonly hollow?: boolean;
	readonly unlined?: boolean;
}
const areas = (outlines: readonly Outline[]): Contour[] => outlines.map((points) => ({ points }));

/** Outlines in parts of the frame. */
const FORMS: Readonly<Record<number, Outline>> = {
	1: [[0, 0], [1, 0], [1, 1], [0, 1]],
	3: Array.from({ length: ROUND_STEPS }, (_, i): Point => [0.5 + Math.cos((i * 2 * Math.PI) / ROUND_STEPS) / 2, 0.5 + Math.sin((i * 2 * Math.PI) / ROUND_STEPS) / 2]),
	4: [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	6: [[0, 0], [1, 1], [0, 1]],
	75: [[0, 0], [1, 0], [1, 1], [0, 1]],
	201: [[0, 0], [1, 0], [1, 1], [0, 1]],
	202: [[0, 0], [1, 0], [1, 1], [0, 1]],
};
const [RECTANGLE, ROUNDED, ELLIPSE, TRIANGLE] = [1, 2, 3, 5];
/** The flowchart form with round corners has the outline of a rounded rectangle with another radius. */
const [ALTERNATE, ROUNDING] = [176, 3600];
/** An old form that looks like another one. */
const SAME: Readonly<Record<number, number>> = { 100: 99 };
/** The first of the numbers that adjust a form; for a triangle, where its top is. */
const [TOP, ADJUSTMENTS] = [327, 8];
/** Outlines of a shape on the page, before it is turned. */
function knownOutlines({ shape, unit }: ShapeRecord, frame: Rect): readonly Contour[] | undefined {
	const at = ([x, y]: Point): Point => [frame.x + x * frame.width, frame.y + y * frame.height];
	const type = isGroup(unit) ? RECTANGLE : shapeType(shape);
	if (type === TRIANGLE) return areas([[at([(getProp(shape, TOP) ?? 10800) / 21600, 0]), at([1, 1]), at([0, 1])]]);
	if (FORMS[type]) return areas([FORMS[type].map(at)]);
	const path = pathOf(shape, frame);
	if (!path) {
		// WordArt only has lines that its letters follow.
		if (!presetName(type)) return undefined;
		const adjustments = Array.from({ length: ADJUSTMENTS }, (_, i) => getProp(shape, TOP + i));
		const same = SAME[type];
		const preset = type === ROUNDED ? presetOutline(ALTERNATE, frame.width, frame.height, [adjustments[0] ?? ROUNDING]) : presetOutline(same ?? type, frame.width, frame.height, same ? undefined : adjustments);
		if (!preset) return undefined;
		const hasArea = preset.parts.some(({ fill }) => fill);
		return preset.parts.flatMap(({ contours, fill, stroke }) => contours.map(({ points, closed }) => ({ points: points.map(([x, y]): Point => [frame.x + x, frame.y + y]), open: !closed, hollow: !fill && hasArea, unlined: !stroke })));
	}
	const outlines: Point[][] = [];
	for (const command of path) {
		if (command.type === 'move') outlines.push([[command.x, command.y]]);
		else if (command.type === 'line') outlines.at(-1)?.push([command.x, command.y]);
		else if (command.type === 'curve') {
			const [x, y] = outlines.at(-1)?.at(-1) ?? [command.x1, command.y1];
			for (let i = 1; i <= CURVE_STEPS; i++) {
				const t = i / CURVE_STEPS, u = 1 - t;
				const mix = (a: number, b: number, c: number, d: number): number => u ** 3 * a + 3 * u * u * t * b + 3 * u * t * t * c + t ** 3 * d;
				outlines.at(-1)?.push([mix(x, command.x1, command.x2, command.x), mix(y, command.y1, command.y2, command.y)]);
			}
		}
	}
	return areas(outlines);
}
const isRound = ({ shape }: ShapeRecord, frame: Rect): boolean => shapeType(shape) === ELLIPSE || !!pathOf(shape, frame)?.some((command) => command.type === 'curve');
function throughOf(round: boolean, outlines: readonly Outline[]): Obstacle['through'] {
	const lowest = limitOf(outlines, 1, Math.max);
	const level = outlines.some((outline) => outline.some(([, y], i) => lowest - y < SLANT && lowest - outline[(i + 1) % outline.length]![1] < SLANT));
	return { round, tip: round || level ? undefined : lowest };
}
const unknownForm = (): never =>
	refusePub('Text around the outline of this form cannot be measured; use square wrapping and no slant');
/** An outline and what a line of twice this width along it covers: a strip for every side, and a point at every corner. */
function widened({ points: outline, open, hollow, unlined }: Contour, by: number): readonly Outline[] {
	// With a line, an open outline such as a bracket has no area either.
	const own = hollow || (open && by) ? [] : [outline];
	if (!by || unlined || outline.length < 2) return own;
	const points = outline.filter(([x, y], i) => {
		const [nextX, nextY] = outline[(i + 1) % outline.length]!;
		return Math.hypot(nextX - x, nextY - y) > 1e-6 || (open && i === outline.length - 1);
	});
	if (points.length < 2) return own;
	const across = points.map(([x, y], i): Point => {
		const [nextX, nextY] = points[(i + 1) % points.length]!;
		const length = Math.hypot(nextX - x, nextY - y);
		return [((nextY - y) / length) * by, ((x - nextX) / length) * by];
	});
	const moved = ([x, y]: Point, [a, b]: Point, times: number): Point => [x + a * times, y + b * times];
	return [
		...own,
		...points.flatMap((point, i) => {
			if (open && i === points.length - 1) return [];
			const next = points[(i + 1) % points.length]!;
			const [side, after] = [across[i]!, across[(i + 1) % points.length]!];
			const turn = side[0] * after[1] - side[1] * after[0] < 0 ? -1 : 1;
			const [from, to] = [moved(next, side, turn), moved(next, after, turn)];
			const round = 1 + (side[0] * after[0] + side[1] * after[1]) / (by * by);
			const middle: Point = [side[0] + after[0], side[1] + after[1]];
			// A longer point is cut off across.
			const cut = ([x, y]: Point, way: Point, back: 1 | -1): Point => moved([x, y], [-way[1], way[0]], (back * (LONGEST_CORNER - Math.sqrt(round / 2))) / Math.sqrt(1 - round / 2));
			const tip = round >= 2 / LONGEST_CORNER ** 2 ? [moved(next, middle, turn / round)] : [cut(from, side, 1), cut(to, after, -1)];
			const strip = [moved(point, side, 1), moved(next, side, 1), moved(next, side, -1), moved(point, side, -1)];
			return open && i === points.length - 2 ? [strip] : [strip, [next, from, ...tip, to]];
		}),
	];
}
/** Smallest or largest place of outlines along an axis; they can have more points than a call takes. */
const limitOf = (outlines: readonly Outline[], axis: 0 | 1, pick: (a: number, b: number) => number): number =>
	outlines.reduce((all, outline) => outline.reduce((best, point) => pick(best, point[axis]), all), pick(1, 2) === 1 ? Number.POSITIVE_INFINITY : Number.NEGATIVE_INFINITY);
/** Widest part of the outlines between two heights. */
function widest(outlines: readonly Outline[], top: number, bottom: number): Span | undefined {
	let [left, right] = [Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY];
	const add = (x: number): void => {
		left = Math.min(left, x);
		right = Math.max(right, x);
	};
	for (const outline of outlines)
		outline.forEach(([x, y], i) => {
			const [nextX, nextY] = outline[(i + 1) % outline.length]!;
			if (y > top && y < bottom) add(x);
			for (const level of [top, bottom]) if (y !== nextY && Math.min(y, nextY) <= level && Math.max(y, nextY) >= level) add(x + ((nextX - x) * (level - y)) / (nextY - y));
		});
	return right < left || top >= limitOf(outlines, 1, Math.max) || bottom <= limitOf(outlines, 1, Math.min) ? undefined : { left, right };
}
const wrapOf = (session: PubSession, { handle }: ShapeRecord): number => (numberOf(session.fields(handle), SHAPE.wrap) ?? WRAP.square) & 255;
/** Text runs around the shapes of a group one by one. */
const parts = (session: PubSession, record: ShapeRecord): ShapeRecord[] =>
	isGroup(record.unit) ? session.shapesOf(record.handle).flatMap((shape) => parts(session, shape)) : [record];
/** Shapes in front of a frame, in its group and in front of that. */
function inFrontOf(session: PubSession, handle: number): ShapeRecord[] {
	const found: ShapeRecord[] = [];
	for (let at = handle, depth = 0; depth < MAX_DEPTH; depth++) {
		const owner = objectOwner(session.object(at));
		if (owner === undefined || !session.contents.objects.has(owner)) break;
		const all = session.shapesOf(owner);
		found.push(...all.slice(all.findIndex((shape) => shape.handle === at) + 1).flatMap((shape) => parts(session, shape)));
		if (objectType(session.object(owner)) === PO.page) break;
		at = owner;
	}
	return found;
}
/** Shapes in front of a frame that its text runs around. `inner` is the room for the text in the frame, in points. */
export function obstaclesOf(session: PubSession, handle: number, inner: { readonly left: number; readonly top: number; readonly width: number; readonly height: number }, vertical: boolean): Obstacle[] {
	const holder = session.shape(handle);
	const around = frameOf(session, holder);
	if (!around) return [];
	const turned = pageTurn(session, holder);
	// Letters are never mirrored; in a frame that is flipped upside down they stand on their heads.
	const upright = { angle: -shownAngle(turned) - (turned.vertical ? 180 : 0), horizontal: false, vertical: false };
	const center = { x: around.x + around.width / 2, y: around.y + around.height / 2 };
	/** A place on the page, seen from the frame before it was turned. */
	const seen = (x: number, y: number): Point => {
		const back = turnedPoint(upright, { x: x - center.x, y: y - center.y });
		return [(around.width / 2 + back.x) / EMU - inner.left, (around.height / 2 + back.y) / EMU - inner.top];
	};
	// Lines of vertical text run down the frame, the first one on its right side.
	const [across, down] = vertical ? [inner.height, inner.width] : [inner.width, inner.height];
	const found: Obstacle[] = [];
	for (const record of inFrontOf(session, handle)) {
		const fields = session.fields(record.handle);
		const kind = wrapOf(session, record);
		const side = SIDES[(numberOf(fields, SHAPE.wrapSide) ?? 0) & 255] ?? 'both';
		const frame = frameOf(session, record);
		if (kind === WRAP.none || !frame) continue;
		const drawn = isGroup(record.unit) ? undefined : readLine([record.shape], []);
		const line = drawn?.visible ? (drawn.widthPoints ?? 0) / 2 : 0;
		const own = readWrapDistances(session, record);
		const follows = (kind === WRAP.tight || kind === WRAP.through) && side !== 'none';
		// In vertical text these sides, too, go with the direction of the lines.
		const room = follows || own === 'automatic' ? { left: AUTOMATIC, top: follows ? 0 : AUTOMATIC, right: AUTOMATIC, bottom: follows ? 0 : AUTOMATIC } : own;
		const turn = pageTurn(session, record);
		const middle = { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 };
		const place = ([x, y]: Point): Point => {
			const moved = turnedPoint(turn, { x: x - middle.x, y: y - middle.y });
			const [atX, atY] = seen(middle.x + moved.x, middle.y + moved.y);
			return vertical ? [atY, inner.width - atX] : [atX, atY];
		};
		const box = [[frame.x, frame.y], [frame.x + frame.width, frame.y], [frame.x + frame.width, frame.y + frame.height], [frame.x, frame.y + frame.height]].map((corner) => place(corner as unknown as Point));
		// Seen at a slant, the room of a round shape is smaller than that of its frame.
		const [first, second] = [box[0]!, box[1]!];
		const slanted = Math.min(Math.abs(first[0] - second[0]), Math.abs(first[1] - second[1])) > SLANT;
		const known = follows || slanted || line ? knownOutlines(record, frame) : [];
		// A form without a known outline is not in the way when its box, with the longest point of its line, is not.
		const most = (axis: 0 | 1): readonly [number, number] => {
			const far = Math.max(room.left, room.top, room.right, room.bottom) + line * LONGEST_CORNER;
			return [limitOf([box], axis, Math.min) - far, limitOf([box], axis, Math.max) + far];
		};
		if (!known && (most(0)[0] >= across || most(0)[1] <= 0 || most(1)[0] >= down || most(1)[1] <= 0)) continue;
		if (!known && (follows || slanted)) unknownForm();
		const outlines = (known ?? []).map((contour) => ({ ...contour, points: contour.points.map(place) }));
		const drawnOutlines = outlines.flatMap((outline) => widened(outline, line));
		// The line ends in points at the corners of a shape, so it can reach further than half its width.
		const pointed = !follows && line > 0 && drawnOutlines.length > 0;
		const reach = pointed ? drawnOutlines : !follows && slanted ? outlines.map(({ points }) => points) : [box];
		const half = pointed ? 0 : line;
		const edge = (axis: 0 | 1, pick: (a: number, b: number) => number): number => limitOf(reach, axis, pick);
		const [left, right, top, bottom] = [edge(0, Math.min) - room.left - half, edge(0, Math.max) + room.right + half, edge(1, Math.min) - room.top - half, edge(1, Math.max) + room.bottom + half];
		if (left >= across || right <= 0 || top >= down || bottom <= 0) continue;
		if (!follows) {
			found.push({ side, cover: (from, to) => (from < bottom && to > top ? { left, right } : undefined) });
			continue;
		}
		found.push({
			side,
			...(kind === WRAP.through && side === 'largest' && { through: throughOf(isRound(record, frame), drawnOutlines) }),
			cover: (from, to) => {
				const part = widest(drawnOutlines, from, to);
				return part && { left: part.left - AUTOMATIC, right: part.right + AUTOMATIC };
			},
		});
	}
	return found;
}
