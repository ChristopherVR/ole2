/**
 * Shape frames. A shape on a page is stored relative to the centre of the
 * page, one in a group in the coordinates of that group. Frames are given in
 * EMU from the top left corner of the page.
 *
 * @module pub/geometry
 */

import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { ART, clientFields, clientRecord, type ArtNode } from './escher.js';
import { FT, joinBytes, longField, signedOf, u32, viewOf, withField, type PubField } from './fields.js';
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
const FLIP = { horizontal: 0x40, vertical: 0x80 } as const;

const record = (node: ArtNode, type: number): ArtNode | undefined => node.children?.find((child) => child.type === type);

export const rotationOf = (shape: ArtNode): number => {
	const turned = (((getProp(shape, PROP.rotation) ?? 0) | 0) / 65536) % 360;
	return Math.round((turned < 0 ? turned + 360 : turned) * 10000) / 10000;
};
/** A shape turned onto its side is stored with width and height exchanged. */
const isSideways = (angle: number): boolean => (angle >= 45 && angle < 135) || (angle >= 225 && angle < 315);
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

const scaled = (rect: Rect, from: Rect, to: Rect): Rect => {
	const sx = from.width ? to.width / from.width : 1;
	const sy = from.height ? to.height / from.height : 1;
	return { x: to.x + (rect.x - from.x) * sx, y: to.y + (rect.y - from.y) * sy, width: rect.width * sx, height: rect.height * sy };
};
const unturned = (shape: ArtNode, rect: Rect): Rect => (isSideways(rotationOf(shape)) ? exchanged(rect) : rect);

/**
 * The coordinates a shape is stored in and where they lie on the page. Boxes
 * are scaled as stored, so a side is exchanged only after scaling.
 */
function placeOf(session: PubSession, found: ShapeRecord): { from: Rect; to: Rect } | undefined {
	const { width, height } = session.pageSize;
	let from: Rect = { x: -width / 2, y: -height / 2, width, height };
	let to: Rect = { x: 0, y: 0, width, height };
	for (const group of found.groups) {
		const holder = group.children![0]!;
		const space = groupSpace(group);
		const stored = storedRect(holder);
		if (!space || !stored) return undefined;
		to = unturned(holder, scaled(stored, from, to));
		from = space;
	}
	return { from, to };
}
/** Unrotated frame on the page. */
export function frameOf(session: PubSession, found: ShapeRecord): Rect | undefined {
	const stored = storedRect(found.shape);
	const place = placeOf(session, found);
	return stored && place && unturned(found.shape, scaled(stored, place.from, place.to));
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
	storeRect(found.shape, scaled(unturned(found.shape, frame), place.to, place.from));
	if (isGroup(found.unit)) return;
	widenGroups(session, found);
}
/** A group is as large as its contents. */
export function widenGroups(session: PubSession, found: ShapeRecord): void {
	for (let depth = found.groups.length - 1; depth >= 0; depth--) {
		const group = found.groups[depth]!;
		const from = groupSpace(group);
		const holder = group.children![0]!;
		if (!from || rotationOf(holder)) refusePub('A shape in a turned group cannot be moved or resized');
		const boxes = group.children!.slice(1).flatMap((unit) => {
			const shape = isGroup(unit) ? unit.children![0]! : unit;
			const rect = storedRect(shape);
			return rect ? [turnedBox(unturned(shape, rect), rotationOf(shape))] : [];
		});
		if (!boxes.length) continue;
		const left = Math.min(...boxes.map((box) => box.x));
		const top = Math.min(...boxes.map((box) => box.y));
		const next = fromSides(left, top, Math.max(...boxes.map((box) => box.x + box.width)), Math.max(...boxes.map((box) => box.y + box.height)));
		const old = storedRect(holder)!;
		const bounds = [next.x, next.y, next.x + next.width, next.y + next.height].map(Math.round);
		record(holder, ART.bounds)!.data = joinBytes(bounds.map(u32));
		storeRect(holder, scaled(next, from, old));
	}
}
/** Upright box around a turned frame. */
export function turnedBox(rect: Rect, angle: number): Rect {
	const radians = (angle * Math.PI) / 180;
	const [sin, cos] = [Math.abs(Math.sin(radians)), Math.abs(Math.cos(radians))];
	const width = rect.width * cos + rect.height * sin;
	const height = rect.width * sin + rect.height * cos;
	return { x: rect.x + (rect.width - width) / 2, y: rect.y + (rect.height - height) / 2, width, height };
}
export function setRotation(session: PubSession, found: ShapeRecord, angle: number): void {
	if (!Number.isFinite(angle) || Math.abs(angle) > 32767) refusePub('Rotation must be a finite angle');
	const frame = frameOf(session, found);
	if (!frame) refusePub('The shape has no position');
	const turned = ((angle % 360) + 360) % 360;
	setProps(found.shape, new Map([[PROP.rotation, turned ? Math.round(turned * 65536) : undefined]]));
	setFrame(session, found, frame);
}

const infoOf = (shape: ArtNode): ArtNode => {
	const info = record(shape, ART.info);
	if (!info?.data || info.data.length < 8) refusePub('The shape has no shape record');
	return info;
};
export const shapeFlags = (shape: ArtNode): number => viewOf(infoOf(shape).data!).getUint32(4, true);
export const shapeType = (shape: ArtNode): number => infoOf(shape).instance;
export const isFlipped = (shape: ArtNode, axis: keyof typeof FLIP): boolean => (shapeFlags(shape) & FLIP[axis]) !== 0;
export function setFlipped(shape: ArtNode, axis: keyof typeof FLIP, on: boolean): void {
	if (typeof on !== 'boolean') refusePub('Flip must be true or false');
	const info = infoOf(shape);
	const data = new Uint8Array(info.data!);
	const flags = viewOf(data).getUint32(4, true);
	viewOf(data).setUint32(4, on ? flags | FLIP[axis] : flags & ~FLIP[axis], true);
	info.data = data;
}
