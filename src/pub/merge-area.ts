/**
 * Pictures from a merge list, and the area of a page that a catalogue merge
 * repeats. The area is stored as a group with a mark; the first shape in it is
 * an invisible rectangle that keeps its size.
 *
 * @module pub/merge-area
 */

import { newShapeId } from '../ppt/edit/drawing-ids.js';
import { addStoredPicture } from '../ppt/edit/pictures.js';
import { atom, container } from '../ppt/edit/record-node.js';
import { PROP, setProps, setTextProp } from '../ppt/edit/shape-props.js';
import { objectOwner, objectType, PO, withChildren } from './contents.js';
import { bare, baseFields, deleteShape, drawingSheet, entryOf, extent, insertShape, isMergeArea, moveToGroup, nextHandle, putObjects, setFields, TYPE, ungroup } from './edit-shapes.js';
import { ART, clientRecord, type ArtNode } from './escher.js';
import { fieldOf, FT, joinBytes, longField, numberOf, trueField, u16, u32, withField, wordField } from './fields.js';
import { frameOf, originOf, pageTurn, setFrame, turnedBox, type Rect } from './geometry.js';
import { readLayoutGuides } from './layout-guides.js';
import { columnIndex, mergeColumns, readMailMerge } from './merge-source.js';
import { PAGE, type PubSession, type ShapeRecord } from './session.js';
import { refusePub } from './refusal.js';
import { SHAPE } from './shape-fields.js';
import { setTertiary } from './shape-look.js';

const FSP_GROUP = 0x201;
const FSP_CHILD = 0xa02;
const MERGE_AREA = 0x500;
const GROUP_FLAGS = 0x7f;
const PICTURE_NAME = 0x105;
/** Name Publisher gives the picture of a frame that shows none. */
const NO_PICTURE = '<EMPTY>';

/** A metafile that draws nothing. */
export function emptyMetafile(): Uint8Array {
	const end = [14, 20, 0, 16, 20];
	const header = [1, 108, 0, 0, -1, -1, 0, 0, 0, 0, 0x464d4520, 0x10000, 128, 2, 1, 0, 0, 0, 1024, 768, 270, 203, 0, 0, 0, 270000, 203000];
	return joinBytes([...header, ...end].map(u32));
}

/** A picture that shows another file for each record. */
export function addMergePicture(session: PubSession, page: number, column: string, frame: Rect): number {
	const index = pictureColumn(session, column);
	const picture = addStoredPicture(session.store, emptyMetafile());
	const handle = insertShape(session, page, {
		type: TYPE.picture,
		object: PO.shape,
		frame,
		properties: [...bare, [PROP.protection, 0x800000], [PROP.pictureIndex, picture]],
		fields: [
			...baseFields(undefined), trueField(SHAPE.placed), longField(SHAPE.orientation, 0), wordField(0x3e, 1, FT.short), wordField(0x3f, 1, FT.short),
			longField(SHAPE.mergeColumn, index + 1), ...extent(frame), trueField(0xb6), longField(0xb7, 0x4b),
		],
	});
	setTextProp(session.shape(handle).shape, PICTURE_NAME, NO_PICTURE);
	return handle;
}
function pictureColumn(session: PubSession, name: string): number {
	const columns = mergeColumns(session);
	const index = columnIndex(columns, name);
	if (columns[index]!.type !== 'picture') refusePub(`The merge column ${columns[index]!.name} does not hold pictures`);
	return index;
}
/** Let a picture show a column, or with undefined keep what it shows. */
export function setMergeColumn(session: PubSession, handle: number, column: string | undefined): void {
	const value = column === undefined ? undefined : longField(SHAPE.mergeColumn, pictureColumn(session, column) + 1);
	setFields(session, handle, (fields) => withField(fields, SHAPE.mergeColumn, value));
}

export const mergeAreas = (session: PubSession): ShapeRecord[] => [...session.shapes.values()].filter(isMergeArea);
/** The rectangle that keeps the size of an area. */
const backing = (session: PubSession, area: number): ShapeRecord | undefined => session.shapesOf(area)[0];
export const areaItems = (session: PubSession, area: number): ShapeRecord[] => session.shapesOf(area).slice(1);

/** A publication has one area, so on a copied page Publisher leaves a plain group. */
export function areaToGroup(session: PubSession, page: number): void {
	for (const found of session.shapesOf(page)) if (isMergeArea(found)) setTertiary(found.shape, new Map([[MERGE_AREA, undefined]]));
}
/** Mark a part of a page to be repeated. */
export function addMergeArea(session: PubSession, page: number, frame: Rect): number {
	if (readMailMerge(session)?.kind !== 'catalog') refusePub('Describe the merge list of a catalogue first');
	session.publicationPage(page);
	if (mergeAreas(session).length) refusePub('The publication already has a merge area');
	if (!frame.width || !frame.height) refusePub('A merge area needs a width and a height');
	const origin = originOf(session, page);
	const place = fieldOf(session.fields(page), 0x11)?.fields;
	const x = Math.round(frame.x - origin.x + (numberOf(place, 1) ?? 0));
	const y = Math.round(frame.y - origin.y + (numberOf(place, 2) ?? 0));
	const bounds = joinBytes([x, y, x + Math.round(frame.width), y + Math.round(frame.height)].map(u32));
	const [group, inner] = [nextHandle(session), nextHandle(session, 1)];
	const sheet = drawingSheet(session);
	const info = (flags: number): Uint8Array => joinBytes([u32(newShapeId(session.store.document, sheet)), u32(flags)]);
	const properties = (type: number, values: readonly (readonly [number, number])[]): ArtNode => atom(type, joinBytes(values.flatMap(([id, value]) => [u16(id), u32(value)])), values.length, 3);
	const holder = container(ART.shape, [
		{ version: 1, instance: 0, type: ART.bounds, data: bounds },
		{ version: 2, instance: 0, type: ART.info, data: info(FSP_GROUP) },
		properties(ART.properties, [[GROUP_FLAGS, 0x800000]]),
		properties(ART.tertiary, [[MERGE_AREA, 0], [0x6ff, 0x20002]]),
		clientRecord(ART.anchor, [1, 2, 3, 4].map((side) => longField(side, 0))),
		clientRecord(ART.data, [longField(1, group, FT.link)]),
	]);
	const rectangle = container(ART.shape, [
		{ version: 2, instance: 75, type: ART.info, data: info(FSP_CHILD) },
		properties(ART.properties, [[GROUP_FLAGS, 0x40004], [0x158, 0], [0x17f, 0x390039], [PROP.fillFlags, 0x110001], [PROP.lineFlags, 0x80000], [0x33f, 0x100000]]),
		properties(ART.tertiary, [[PROP.lineFlags, 0x400040], [0x6ff, 0x20002]]),
		atom(ART.childAnchor, bounds),
		clientRecord(ART.data, [longField(1, inner, FT.link)]),
	]);
	session.canvas.children!.push(container(ART.shapes, [holder, rectangle]));
	putObjects(session, [
		{ handle: group, entry: entryOf(PO.group, page, 258, 22), fields: withChildren([...baseFields(256), longField(0xb7, 0)], [inner], SHAPE.groupCount, SHAPE.group) },
		{ handle: inner, entry: entryOf(PO.shape, group, 258, 22), fields: [...baseFields(259), longField(SHAPE.orientation, 0), ...extent(frame), longField(0xb7, 0)] },
	]);
	session.shapesChanged();
	setFields(session, page, (fields) => withChildren(fields, session.shapesOf(page).map((shape) => shape.handle)));
	setFrame(session, session.shape(group), frame);
	return group;
}

/** Put a shape of the page into the area, so that it is repeated. */
export function addToArea(session: PubSession, area: number, handle: number): void {
	const page = objectOwner(session.object(area))!;
	const found = session.shape(handle);
	if (handle === area || objectOwner(session.object(handle)) !== page) refusePub('The shape is not on the page of the merge area');
	const frame = frameOf(session, found)!;
	const box = turnedBox(frame, pageTurn(session, found).angle);
	const room = frameOf(session, session.shape(area))!;
	const slack = 2;
	if (box.x < room.x - slack || box.y < room.y - slack || box.x + box.width > room.x + room.width + slack || box.y + box.height > room.y + room.height + slack)
		refusePub('The shape reaches beyond the merge area');
	moveToGroup(session, handle, area);
	setFrame(session, session.shape(handle), frame);
}
/** Take a shape out of the area; it stays where it is. */
export function takeFromArea(session: PubSession, area: number, handle: number): void {
	if (!areaItems(session, area).some((shape) => shape.handle === handle)) refusePub('The shape is not in the merge area');
	moveToGroup(session, handle, undefined);
}
/** Remove the area; its shapes stay on the page. */
export function removeArea(session: PubSession, area: number): number[] {
	const first = backing(session, area);
	const members = ungroup(session, area, true);
	if (first) deleteShape(session, first.handle);
	return members.filter((handle) => handle !== first?.handle);
}

/** How often the area fits side by side and one below the other, up to the margin guides. */
export function areaRepeat(session: PubSession, area: number): { readonly columns: number; readonly rows: number } {
	const page = objectOwner(session.object(area))!;
	const frame = frameOf(session, session.shape(area))!;
	const { width, height } = session.pageSize;
	const master = numberOf(session.fields(page), PAGE.master);
	const margins = master === undefined ? undefined : readLayoutGuides(session, master)?.margins;
	const fit = (room: number, size: number): number => Math.max(1, Math.floor((room + 1) / size));
	return Object.freeze({
		columns: fit(width - (margins?.right ?? 0) * 12700 - frame.x, frame.width),
		rows: fit(height - (margins?.bottom ?? 0) * 12700 - frame.y, frame.height),
	});
}
