/**
 * Shape frames. A shape on a page is stored relative to the centre of the
 * page, one in a group in the coordinates of that group, which may itself be
 * turned and flipped. Frames are given in EMU from the top left corner of the
 * page.
 *
 * @module pub/geometry
 */

import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { objectOwner, objectType, PO } from './contents.js';
import { ART, clientFields, clientRecord, type ArtNode } from './escher.js';
import { numberOf, FT, joinBytes, longField, signedOf, u32, viewOf, withField, type PubField } from './fields.js';
import { refusePub } from './refusal.js';
import { isGroup, type PubSession, type ShapeRecord } from './session.js';

export interface Rect {
	readonly x: number;
	readonly y: number;
	readonly width: number;
	readonly height: number;
}
/** Largest page size and distance Publisher works with: 240 inches. */
const LIMIT = 240 * 914400;
/** Groups in groups; owners in a damaged file could form a circle. */
const MAX_DEPTH = 64;
const FLIP = { horizontal: 0x40, vertical: 0x80 } as const;

const record = (node: ArtNode, type: number): ArtNode | undefined => node.children?.find((child) => child.type === type);

/** 0 up to 360. */
const wrapped = (angle: number): number => Math.round((((angle % 360) + 360) % 360) * 10000) / 10000 % 360;
/** Rotation as stored: the shape is turned first and flipped afterwards. */
export const rotationOf = (shape: ArtNode): number => wrapped(((getProp(shape, PROP.rotation) ?? 0) | 0) / 65536);

/** What happens to a shape: it is turned clockwise and then flipped. */
interface Turn {
	readonly angle: number;
	readonly horizontal: boolean;
	readonly vertical: boolean;
}
const UPRIGHT: Turn = { angle: 0, horizontal: false, vertical: false };
/** A single flip reverses the direction of a turn. */
const isMirrored = (turn: Turn): boolean => turn.horizontal !== turn.vertical;
/** The turn of something inside a turned group. */
const combined = (outer: Turn, inner: Turn): Turn => ({
	angle: wrapped(inner.angle + (isMirrored(inner) ? -outer.angle : outer.angle)),
	horizontal: outer.horizontal !== inner.horizontal,
	vertical: outer.vertical !== inner.vertical,
});
/** The turn that gives `total` inside `outer`. */
const inside = (outer: Turn, total: Turn): Turn => {
	const flips = { horizontal: outer.horizontal !== total.horizontal, vertical: outer.vertical !== total.vertical };
	return { ...flips, angle: wrapped(total.angle - (flips.horizontal !== flips.vertical ? -outer.angle : outer.angle)) };
};
interface Point {
	readonly x: number;
	readonly y: number;
}
export const turnedPoint = (turn: Turn, { x, y }: Point): Point => {
	const radians = (turn.angle * Math.PI) / 180;
	const [sin, cos] = [Math.sin(radians), Math.cos(radians)];
	return { x: (x * cos - y * sin) * (turn.horizontal ? -1 : 1), y: (x * sin + y * cos) * (turn.vertical ? -1 : 1) };
};
const turnedBack = (turn: Turn, point: Point): Point =>
	turnedPoint({ ...UPRIGHT, angle: -turn.angle }, { x: point.x * (turn.horizontal ? -1 : 1), y: point.y * (turn.vertical ? -1 : 1) });
const middleOf = (rect: Rect): Point => ({ x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 });
const around = (middle: Point, width: number, height: number): Rect => ({ x: middle.x - width / 2, y: middle.y - height / 2, width, height });
/** A shape turned onto its side is stored with width and height exchanged. */
export const isSideways = (angle: number): boolean => (angle >= 45 && angle < 135) || (angle >= 225 && angle < 315);
const exchanged = (rect: Rect): Rect => ({
	x: rect.x + (rect.width - rect.height) / 2,
	y: rect.y + (rect.height - rect.width) / 2,
	width: rect.height,
	height: rect.width,
});

const fromSides = (left: number, top: number, right: number, bottom: number): Rect => ({
	x: left,
	y: top,
	width: right - left,
	height: bottom - top,
});
const sides = (data: Uint8Array): Rect | undefined => {
	if (data.length < 16) return undefined;
	const view = viewOf(data);
	return fromSides(view.getInt32(0, true), view.getInt32(4, true), view.getInt32(8, true), view.getInt32(12, true));
};
/** Frame as stored: turned shapes still have their sides exchanged. */
function storedRect(shape: ArtNode): Rect | undefined {
	const child = record(shape, ART.childAnchor);
	if (child?.data) return sides(child.data);
	const fields = clientFields(record(shape, ART.anchor));
	if (!fields.length) return undefined;
	const [left, top, right, bottom] = [1, 2, 3, 4].map((id) => signedOf(fields, id) ?? 0);
	return fromSides(left!, top!, right!, bottom!);
}
function storeRect(shape: ArtNode, rect: Rect): void {
	const values = [rect.x, rect.y, rect.x + rect.width, rect.y + rect.height].map(Math.round);
	const child = record(shape, ART.childAnchor);
	if (child) {
		child.data = joinBytes(values.map(u32));
		return;
	}
	const anchor = record(shape, ART.anchor);
	if (!anchor) refusePub('The shape has no position');
	let fields: PubField[] = [...clientFields(anchor)];
	values.forEach((value, i) => (fields = withField(fields, i + 1, longField(i + 1, value, FT.long))));
	anchor.data = clientRecord(ART.anchor, fields).data!;
}
/** Coordinates that the children of a group are given in. */
export const groupSpace = (group: ArtNode): Rect | undefined => {
	const bounds = group.children?.[0] && record(group.children[0], ART.bounds);
	return bounds?.data && sides(bounds.data);
};

const unturned = (shape: ArtNode, rect: Rect): Rect => (isSideways(rotationOf(shape)) ? exchanged(rect) : rect);
const turnOf = (shape: ArtNode): Turn => ({ angle: rotationOf(shape), horizontal: isFlipped(shape, 'horizontal'), vertical: isFlipped(shape, 'vertical') });

/** The coordinates a shape is stored in: where their middle lies on the page, and their scale and turn. */
interface Space {
	readonly middle: Point;
	readonly target: Point;
	readonly scaleX: number;
	readonly scaleY: number;
	readonly turn: Turn;
}
/** Boxes are scaled as stored, so sides are exchanged only after scaling. */
const outOf = (space: Space, stored: Rect): Rect => {
	const { x, y } = middleOf(stored);
	const moved = turnedPoint(space.turn, { x: (x - space.middle.x) * space.scaleX, y: (y - space.middle.y) * space.scaleY });
	return around({ x: space.target.x + moved.x, y: space.target.y + moved.y }, stored.width * space.scaleX, stored.height * space.scaleY);
};
const into = (space: Space, rect: Rect): Rect => {
	const { x, y } = middleOf(rect);
	const moved = turnedBack(space.turn, { x: x - space.target.x, y: y - space.target.y });
	const middle = { x: space.middle.x + moved.x / space.scaleX, y: space.middle.y + moved.y / space.scaleY };
	return around(middle, rect.width / space.scaleX, rect.height / space.scaleY);
};
const spaceOf = (group: Rect, frame: Rect, turn: Turn): Space => ({
	middle: middleOf(group),
	target: middleOf(frame),
	scaleX: group.width && frame.width ? frame.width / group.width : 1,
	scaleY: group.height && frame.height ? frame.height / group.height : 1,
	turn,
});

/** Field of an anchor of a shape beside the pages: whether it counts from the right and the bottom of the page. */
const FAR = { field: 5, right: 1, bottom: 2 } as const;
/** Where the shapes of a page are stored from. Those beside the pages are stored from the nearest corner of the page. */
export function originOf(session: PubSession, handle: number): Point {
	const { objects } = session.contents;
	let object = objects.get(handle);
	let outer = handle;
	for (let depth = 0; object && objectType(object) !== PO.page && depth < MAX_DEPTH; depth++) {
		outer = object.handle;
		object = objects.get(objectOwner(object) ?? 0);
	}
	const { width, height } = session.pageSize;
	if (session.pages.find((page) => page.handle === object?.handle)?.kind === 'other') {
		const shape = session.shapes.get(outer)?.shape;
		const far = (shape && numberOf(clientFields(record(shape, ART.anchor)), FAR.field)) ?? 0;
		return { x: far & FAR.right ? width : 0, y: far & FAR.bottom ? height : 0 };
	}
	return { x: width / 2, y: height / 2 };
}
function placeOf(session: PubSession, { handle, groups }: ShapeRecord): Space | undefined {
	let space: Space = { middle: { x: 0, y: 0 }, target: originOf(session, handle), scaleX: 1, scaleY: 1, turn: UPRIGHT };
	for (const group of groups) {
		const holder = group.children![0]!;
		const own = groupSpace(group);
		const stored = storedRect(holder);
		if (!own || !stored) return undefined;
		space = spaceOf(own, unturned(holder, outOf(space, stored)), combined(space.turn, turnOf(holder)));
	}
	return space;
}
/** Unrotated frame on the page. */
export function frameOf(session: PubSession, found: ShapeRecord): Rect | undefined {
	const stored = storedRect(found.shape);
	const place = placeOf(session, found);
	return stored && place && unturned(found.shape, outOf(place, stored));
}
export function checkRect(rect: Rect): Rect {
	for (const key of ['x', 'y', 'width', 'height'] as const)
		if (!Number.isFinite(rect[key]) || Math.abs(rect[key]) > LIMIT) refusePub('Position and size must be finite and at most 240 inches');
	if (rect.width < 0 || rect.height < 0) refusePub('Width and height must not be negative');
	return rect;
}
export function setFrame(session: PubSession, found: ShapeRecord, frame: Rect): void {
	checkRect(frame);
	const place = placeOf(session, found);
	if (!place || !storedRect(found.shape)) refusePub('The shape has no position');
	storeRect(found.shape, into(place, unturned(found.shape, frame)));
	widenGroups(found);
}
/** Make a shape larger or smaller. The corner that is its top left one before turning and flipping stays. */
export function resize(session: PubSession, found: ShapeRecord, scaleX: number, scaleY: number): void {
	const old = frameOf(session, found);
	if (!old) refusePub('The shape has no position');
	const [width, height] = [old.width * scaleX, old.height * scaleY];
	const { x, y } = middleOf(old);
	const moved = turnedPoint(pageTurn(session, found), { x: (width - old.width) / 2, y: (height - old.height) / 2 });
	setFrame(session, found, around({ x: x + moved.x, y: y + moved.y }, width, height));
}
/** A group is as large as its contents, which stay where they are. */
export function widenGroups(found: ShapeRecord): void {
	for (let depth = found.groups.length - 1; depth >= 0; depth--) {
		const group = found.groups[depth]!;
		const holder = group.children![0]!;
		const own = groupSpace(group);
		const old = storedRect(holder);
		if (!own || !old) refusePub('The group has no position');
		const boxes = group.children!.slice(1).flatMap((unit) => {
			const shape = isGroup(unit) ? unit.children![0]! : unit;
			const rect = storedRect(shape);
			return rect ? [turnedBox(unturned(shape, rect), rotationOf(shape))] : [];
		});
		if (!boxes.length) continue;
		const left = Math.min(...boxes.map((box) => box.x));
		const top = Math.min(...boxes.map((box) => box.y));
		const next = fromSides(left, top, Math.max(...boxes.map((box) => box.x + box.width)), Math.max(...boxes.map((box) => box.y + box.height)));
		const bounds = [next.x, next.y, next.x + next.width, next.y + next.height].map(Math.round);
		const space = spaceOf(own, unturned(holder, old), turnOf(holder));
		record(holder, ART.bounds)!.data = joinBytes(bounds.map(u32));
		storeRect(holder, unturned(holder, outOf(space, next)));
	}
}
/**
 * Give the inside of a group a scale: how many points of the page one of its own is wide and
 * high. Nothing moves on the page. Tables in a stretched group keep the sizes of their cells.
 */
export function scaleGroup(found: ShapeRecord, scaleX: number, scaleY: number): void {
	const [holder, ...units] = found.unit.children!;
	const own = groupSpace(found.unit);
	const shown = storedRect(holder!);
	if (!own || !shown || !own.width || !own.height || found.groups.length) refusePub('The group has no position');
	const [across, down] = [shown.width / own.width / scaleX, shown.height / own.height / scaleY];
	const scaled = ({ x, y, width, height }: Rect): Rect => ({ x: own.x + (x - own.x) * across, y: own.y + (y - own.y) * down, width: width * across, height: height * down });
	for (const unit of units) {
		const shape = isGroup(unit) ? unit.children![0]! : unit;
		const rect = storedRect(shape);
		if (rect) storeRect(shape, scaled(rect));
	}
	const bounds = scaled(own);
	record(holder!, ART.bounds)!.data = joinBytes([bounds.x, bounds.y, bounds.x + bounds.width, bounds.y + bounds.height].map((side) => u32(Math.round(side))));
}
/** Box of a shape in the coordinates of its group. */
export function storedBox({ shape }: ShapeRecord): Rect {
	const rect = storedRect(shape);
	if (!rect) refusePub('The shape has no position');
	return turnedBox(unturned(shape, rect), rotationOf(shape));
}
/** Box that a turned shape takes up in its group: its frame, with the sides exchanged for one that lies on its side, as in Publisher. */
export const turnedBox = (rect: Rect, angle: number): Rect => (isSideways(wrapped(angle)) ? exchanged(rect) : rect);
/** Rotation and flips on the page, which those of the groups are part of. */
export function pageTurn(session: PubSession, found: ShapeRecord): Turn {
	return combined(placeOf(session, found)?.turn ?? UPRIGHT, turnOf(found.shape));
}
/** Clockwise angle the shape is seen at when it is flipped first and turned afterwards, as Publisher shows it. */
export const shownAngle = (turn: Turn): number => (isMirrored(turn) ? wrapped(-turn.angle) : turn.angle);

/** Give a shape a rotation and flips on the page. Its frame stays. */
export function setTurn(session: PubSession, found: ShapeRecord, total: Turn, frame = frameOf(session, found)): void {
	if (!frame) refusePub('The shape has no position');
	const own = inside(placeOf(session, found)?.turn ?? UPRIGHT, total);
	setProps(found.shape, new Map([[PROP.rotation, own.angle ? Math.round(own.angle * 65536) : undefined]]));
	setFlipped(found.shape, 'horizontal', own.horizontal);
	setFlipped(found.shape, 'vertical', own.vertical);
	setFrame(session, found, frame);
}
export function setRotation(session: PubSession, found: ShapeRecord, angle: number): void {
	if (!Number.isFinite(angle) || Math.abs(angle) > 32767) refusePub('Rotation must be a finite angle');
	const old = pageTurn(session, found);
	setTurn(session, found, { ...old, angle: wrapped(isMirrored(old) ? -angle : angle) });
}

const infoOf = (shape: ArtNode): ArtNode => {
	const info = record(shape, ART.info);
	if (!info?.data || info.data.length < 8) refusePub('The shape has no shape record');
	return info;
};
export const shapeFlags = (shape: ArtNode): number => viewOf(infoOf(shape).data!).getUint32(4, true);
export const shapeType = (shape: ArtNode): number => infoOf(shape).instance;
const isFlipped = (shape: ArtNode, axis: keyof typeof FLIP): boolean => (shapeFlags(shape) & FLIP[axis]) !== 0;
function setFlipped(shape: ArtNode, axis: keyof typeof FLIP, on: boolean): void {
	const info = infoOf(shape);
	const data = new Uint8Array(info.data!);
	const flags = viewOf(data).getUint32(4, true);
	viewOf(data).setUint32(4, on ? flags | FLIP[axis] : flags & ~FLIP[axis], true);
	info.data = data;
}
