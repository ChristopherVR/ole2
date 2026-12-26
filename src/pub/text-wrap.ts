/**
 * Room that shapes in front of a text frame leave for its lines.
 *
 * @module pub/text-wrap
 */
import { getProp, PROP } from '../ppt/edit/shape-props.js';
import { readLine } from '../ppt/edit/shape-format.js';
import { objectOwner, objectType, PO } from './contents.js';
import { pathOf } from './drawn-shapes.js';
import { numberOf } from './fields.js';
import { frameOf, pageTurn, shapeType, turnedPoint, type Rect } from './geometry.js';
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
}

/** Parts of a line from `left` to `right` that the shapes leave free. */
function freeParts(left: number, right: number, top: number, bottom: number, obstacles: readonly Obstacle[]): Span[] {
	let parts: Span[] = [{ left, right }];
	for (const { cover, side } of obstacles) {
		const covered = cover(top, bottom);
		if (!covered || covered.right <= left || covered.left >= right) continue;
		let [from, to] = [covered.left, covered.right];
		const only = side === 'largest' ? (from - left >= right - to ? 'left' : 'right') : side;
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
		spans: (top, tall) => (Number.isFinite(top) ? parts(top, tall).filter((part) => wide(part) || part.right - part.left === width).map(({ left, right }) => ({ left: left - across, right: right - across })) : [{ left: 0, right: width }]),
		// A line without room is left empty.
		below: (top, tall) => (top < height ? top + tall : undefined),
	};
}

const EMU = 12700;
/** Room beside a shape whose outline the text follows, and beside one with automatic distances. */
const AUTOMATIC = 36576 / EMU;
const WRAP = { none: 0, square: 1, tight: 2, through: 3 } as const;
const SIDES = ['both', 'left', 'right', 'largest', 'none'] as const;
const ROUND_STEPS = 360;
const CURVE_STEPS = 32;
type Point = readonly [x: number, y: number];
type Outline = readonly Point[];

/** Outlines in parts of the frame. */
const FORMS: Readonly<Record<number, Outline>> = {
	1: [[0, 0], [1, 0], [1, 1], [0, 1]],
	3: Array.from({ length: ROUND_STEPS }, (_, i): Point => [0.5 + Math.cos((i * 2 * Math.PI) / ROUND_STEPS) / 2, 0.5 + Math.sin((i * 2 * Math.PI) / ROUND_STEPS) / 2]),
	4: [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]],
	6: [[0, 0], [1, 1], [0, 1]],
	75: [[0, 0], [1, 0], [1, 1], [0, 1]],
	202: [[0, 0], [1, 0], [1, 1], [0, 1]],
};
const TRIANGLE = 5;
const TOP = 327;
/** Outlines of a shape on the page, before it is turned. */
function outlinesOf({ shape, unit }: ShapeRecord, frame: Rect): readonly Outline[] {
	const at = ([x, y]: Point): Point => [frame.x + x * frame.width, frame.y + y * frame.height];
	const type = isGroup(unit) ? 1 : shapeType(shape);
	if (type === TRIANGLE) return [[at([(getProp(shape, TOP) ?? 10800) / 21600, 0]), at([1, 1]), at([0, 1])]];
	if (FORMS[type]) return [FORMS[type].map(at)];
	const path = pathOf(shape, frame);
	if (!path) return refusePub('Text around the outline of this form cannot be measured; use square wrapping');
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
	return outlines;
}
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
	const all = outlines.flatMap((outline) => outline.map(([, y]) => y));
	return right < left || top >= Math.max(...all) || bottom <= Math.min(...all) ? undefined : { left, right };
}
/** Shapes in front of a frame that its text runs around. Heights and widths count from (x, y) on the page, in points. */
export function obstaclesOf(session: PubSession, handle: number, inner: { readonly x: number; readonly y: number; readonly width: number; readonly height: number }): Obstacle[] {
	const owner = objectOwner(session.object(handle));
	const all = owner === undefined || objectType(session.object(owner)) !== PO.page ? [] : session.shapesOf(owner);
	const found: Obstacle[] = [];
	for (const record of all.slice(all.findIndex((shape) => shape.handle === handle) + 1)) {
		const fields = session.fields(record.handle);
		const kind = (numberOf(fields, SHAPE.wrap) ?? WRAP.square) & 255;
		const side = SIDES[(numberOf(fields, SHAPE.wrapSide) ?? 0) & 255] ?? 'both';
		const frame = frameOf(session, record);
		if (kind === WRAP.none || !frame) continue;
		const drawn = isGroup(record.unit) ? undefined : readLine([record.shape], []);
		const line = drawn?.visible ? (drawn.widthPoints ?? 0) / 2 : 0;
		const own = readWrapDistances(session, record);
		const follows = (kind === WRAP.tight || kind === WRAP.through) && side !== 'none';
		const room = follows || own === 'automatic' ? { left: AUTOMATIC, top: follows ? 0 : AUTOMATIC, right: AUTOMATIC, bottom: follows ? 0 : AUTOMATIC } : own;
		const turn = pageTurn(session, record);
		const middle = { x: frame.x + frame.width / 2, y: frame.y + frame.height / 2 };
		const place = ([x, y]: Point): Point => {
			const moved = turnedPoint(turn, { x: x - middle.x, y: y - middle.y });
			return [(middle.x + moved.x) / EMU - inner.x, (middle.y + moved.y) / EMU - inner.y];
		};
		const box = [[frame.x, frame.y], [frame.x + frame.width, frame.y], [frame.x + frame.width, frame.y + frame.height], [frame.x, frame.y + frame.height]].map((corner) => place(corner as unknown as Point));
		const edge = (axis: 0 | 1, pick: (...values: number[]) => number): number => pick(...box.map((corner) => corner[axis]));
		const [left, right, top, bottom] = [edge(0, Math.min) - room.left - line, edge(0, Math.max) + room.right + line, edge(1, Math.min) - room.top - line, edge(1, Math.max) + room.bottom + line];
		if (left >= inner.width || right <= 0 || top >= inner.height || bottom <= 0) continue;
		if (!follows) {
			found.push({ side, cover: (from, to) => (from < bottom && to > top ? { left, right } : undefined) });
			continue;
		}
		const outlines = outlinesOf(record, frame).map((outline) => outline.map(place));
		found.push({
			side,
			cover: (from, to) => {
				const part = widest(outlines, from, to);
				return part && { left: part.left - AUTOMATIC - line, right: part.right + AUTOMATIC + line };
			},
		});
	}
	return found;
}
