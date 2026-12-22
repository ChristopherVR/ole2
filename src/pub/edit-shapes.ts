/**
 * Adding, removing and arranging shapes and pages. A shape is an OfficeArt
 * record in the page drawing and an object in the Contents stream that point
 * at each other; text adds a story.
 *
 * @module pub/edit-shapes
 */

import { forgetShapes, newShapeId } from '../ppt/edit/drawing-ids.js';
import { addStoredPicture, packPictures, releasePictures } from '../ppt/edit/pictures.js';
import { atom, container } from '../ppt/edit/record-node.js';
import { presetType } from '../ppt/edit/shape-presets.js';
import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { RT } from '../ppt/record-types.js';
import { editObjects, childHandles, objectOwner, objectType, PO, withChildren, withFields, type PubObject } from './contents.js';
import { ART, clientFields, clientRecord, PAGE_DRAWING, type ArtNode } from './escher.js';
import { addStory, deleteStory } from './edit-text.js';
import { fieldOf, FT, joinBytes, longField, numberOf, structField, textField, trueField, u32, viewOf, withField, wordField, type PubField } from './fields.js';
import { checkRect, frameOf, groupSpace, setFrame, turnedBox, rotationOf, widenGroups, type Rect } from './geometry.js';
import { withoutLayout } from './layout.js';
import { refusePub } from './refusal.js';
import { DOC, handleOf, isGroup, PAGE, type PubSession, type ShapeRecord } from './session.js';
import { SHAPE } from './shape-fields.js';

const MARGIN = 36576;
const DECORATIONS = 2;
/** Shape types without a preset name that this module creates. */
const TYPE = { line: 20, picture: 1, table: 201, textBox: 202 } as const;
const FSP = { group: 0x01, child: 0x02, anchored: 0x200, typed: 0x800 } as const;
const MAX_HANDLE = 0xffff;

const drawingSheet = (session: PubSession, number = PAGE_DRAWING): ArtNode =>
	container(RT.Slide, [container(RT.Drawing, [session.escher.drawings.find((item) => item.number === number)!.node])]);

/** Next free object number. Numbers are never used twice. */
function nextHandle(session: PubSession, offset = 0): number {
	const handle = session.contents.slots + offset;
	if (handle > MAX_HANDLE) refusePub('The publication has no free object numbers');
	return handle;
}
/** Directory fields of an object as Publisher writes them. */
const entryOf = (type: number, owner: number, flags: number, revision?: number, marked = false): PubField[] => [
	wordField(2, type),
	longField(5, owner, FT.link),
	wordField(6, flags, FT.short),
	...(marked ? [trueField(8)] : []),
	...(revision === undefined ? [] : [wordField(0x0b, revision)]),
];
const putObjects = (session: PubSession, objects: readonly PubObject[]): void => {
	session.contents = editObjects(session.contents, (map) => objects.forEach((object) => map.set(object.handle, object)));
};
export function setFields(session: PubSession, handle: number, change: (fields: readonly PubField[]) => readonly PubField[]): void {
	putObjects(session, [withFields(session.object(handle), change(session.fields(handle)))]);
}

/** Children of a page or group in the Contents stream. */
function childList(session: PubSession, owner: number): { count: number; list: number } {
	return objectType(session.object(owner)) === PO.group
		? { count: SHAPE.groupCount, list: SHAPE.group }
		: { count: PAGE.count, list: PAGE.shapes };
}
function editChildren(session: PubSession, owner: number, change: (handles: number[]) => number[]): void {
	const { count, list } = childList(session, owner);
	setFields(session, owner, (fields) => withChildren(fields, change(childHandles(fields, list)), count, list));
}

export type ArtProperty = readonly [id: number, value: number];
interface NewShape {
	readonly type: number;
	readonly object: number;
	readonly frame: Rect;
	readonly properties: readonly ArtProperty[];
	readonly fields: readonly PubField[];
	readonly storyId?: number;
	/** Pictures use another revision number than shapes. */
	readonly revision?: number;
	readonly flags?: number;
}

const inks: readonly ArtProperty[] = [
	[PROP.marginLeft, MARGIN],
	[PROP.marginTop, MARGIN],
	[PROP.marginRight, MARGIN],
	[PROP.marginBottom, MARGIN],
	[448, 0x08000000],
	[450, 0x08000007],
	[PROP.lineWidth, 0x6338],
	[513, 0x08000000],
	...[900, 901, 902, 903].map((id): ArtProperty => [id, MARGIN]),
];
const filled: readonly ArtProperty[] = [
	[PROP.fillColor, 0x08000001],
	[PROP.fillBackColor, 0x08000007],
	[PROP.fillFlags, 0x100010],
	[PROP.lineFlags, 0x80008],
];
const bare: readonly ArtProperty[] = [
	[PROP.fillColor, 0x08000001],
	[PROP.fillBackColor, 0x08000007],
	[PROP.fillFlags, 0x100000],
	[PROP.lineFlags, 0x80000],
];
const EMPTY_PAIR = new Uint8Array(8);
/** Fields that every shape object starts with. */
const baseFields = (wrap: number | undefined): PubField[] => [
	trueField(2),
	...(wrap === undefined ? [] : [wordField(SHAPE.wrap, wrap, FT.short)]),
	{ id: 0x0c, type: FT.pair, data: EMPTY_PAIR },
	{ id: 0x0d, type: FT.pair, data: EMPTY_PAIR },
];
const extent = (frame: Rect): PubField[] => [
	longField(SHAPE.width, Math.round(frame.width)),
	longField(SHAPE.height, Math.round(frame.height)),
];

/** Create the two halves of a shape and put it in front of its page. */
function insertShape(session: PubSession, page: number, spec: NewShape): number {
	const record = session.page(page);
	if (record.kind === 'other') refusePub('The page cannot take shapes');
	checkRect(spec.frame);
	const handle = nextHandle(session);
	const text = spec.storyId === undefined ? 258 : 259;
	putObjects(session, [
		{ handle, entry: entryOf(spec.object, page, text, spec.revision ?? 22), fields: [...spec.fields].sort((a, b) => a.id - b.id) },
	]);
	editChildren(session, page, (handles) => [...handles, handle]);
	const id = newShapeId(session.store.document, drawingSheet(session));
	const shape = container(ART.shape, [
		{ version: 2, instance: spec.type, type: ART.info, data: joinBytes([u32(id), u32(FSP.anchored | FSP.typed | (spec.flags ?? 0))]) },
		atom(ART.properties, new Uint8Array(), 0, 3),
		clientRecord(ART.anchor, [1, 2, 3, 4].map((side) => longField(side, 0))),
		clientRecord(ART.data, [longField(1, handle, FT.link)]),
		...(spec.storyId === undefined ? [] : [clientRecord(ART.textbox, [longField(1, spec.storyId)])]),
	]);
	session.canvas.children!.push(shape);
	setProps(shape, new Map([...inks, ...spec.properties]));
	session.shapesChanged();
	setFrame(session, session.shape(handle), spec.frame);
	return handle;
}

export function addTextBox(session: PubSession, page: number, frame: Rect, text: string): number {
	const story = addStory(session.quill, [text]);
	session.quill = story.quill;
	return insertShape(session, page, {
		type: TYPE.textBox,
		object: PO.shape,
		frame,
		storyId: story.id,
		properties: [...bare, [PROP.textId, story.id], [133, 1], [PROP.textFlags, 0x20000]],
		fields: [...baseFields(259), longField(SHAPE.story, story.id), ...extent(frame), longField(0xb7, 0)],
	});
}
export function addPresetShape(session: PubSession, page: number, preset: string, frame: Rect): number {
	const type = typeof preset === 'string' ? presetType(preset) : undefined;
	if (type === undefined) refusePub('Unknown preset shape');
	return insertShape(session, page, {
		type,
		object: PO.shape,
		frame,
		properties: filled,
		fields: [...baseFields(259), longField(SHAPE.orientation, 0), ...extent(frame), longField(0xb7, 0)],
	});
}
export interface Point {
	readonly x: number;
	readonly y: number;
}
export function addLine(session: PubSession, page: number, from: Point, to: Point): number {
	const frame = { x: Math.min(from.x, to.x), y: Math.min(from.y, to.y), width: Math.abs(to.x - from.x), height: Math.abs(to.y - from.y) };
	const flags = (to.x < from.x ? 0x40 : 0) | (to.y < from.y ? 0x80 : 0);
	return insertShape(session, page, {
		type: TYPE.line,
		object: PO.line,
		frame,
		flags,
		properties: [[PROP.fillFlags, 0x100000], [PROP.lineFlags, 0x80008]],
		fields: [...baseFields(256), longField(0xb7, 0)],
	});
}
const pictureFields = (name: string): PubField[] => [textField(3, `${name}\0`)];

export function addPicture(session: PubSession, page: number, data: Uint8Array, frame: Rect, fileName: string): number {
	const index = addStoredPicture(session.store, data);
	const handle = insertShape(session, page, {
		type: TYPE.picture,
		object: PO.shape,
		frame,
		revision: 1,
		properties: [
			...bare,
			[PROP.protection, 0x800080],
			[PROP.pictureIndex, index],
		],
		fields: [...baseFields(undefined), longField(SHAPE.orientation, 0), longField(SHAPE.picture, nextHandle(session, 1), FT.own), ...extent(frame)],
	});
	const picture = nextHandle(session);
	putObjects(session, [{ handle: picture, entry: entryOf(PO.picture, handle, 258, 1), fields: pictureFields(fileName) }]);
	return handle;
}
/** Show another image in a picture; other pictures with the old image keep it. */
export function replacePicture(session: PubSession, found: ShapeRecord, data: Uint8Array, fileName: string): void {
	const old = getProp(found.shape, PROP.pictureIndex);
	if (!old) refusePub('The shape does not show a picture');
	const index = addStoredPicture(session.store, data);
	releasePictures(session.store.document, [pictureOnly(old)]);
	setProps(found.shape, new Map([[PROP.pictureIndex, index], [261, undefined], [262, undefined]]));
	const picture = numberOf(session.fields(found.handle), SHAPE.picture);
	if (picture !== undefined) setFields(session, picture, (fields) => withField(fields, 3, pictureFields(fileName)[0]));
	dropUnusedPictures(session);
}
/** A shape record that only refers to one stored picture. */
function pictureOnly(index: number): ArtNode {
	const shape = container(ART.shape, [atom(ART.info, new Uint8Array(8)), atom(ART.properties, new Uint8Array(), 0, 3)]);
	setProps(shape, new Map([[PROP.pictureIndex, index]]));
	return shape;
}
/** Empty the store entries that nothing uses, so that their data can go. */
export function dropUnusedPictures(session: PubSession): void {
	const store = session.escher.group.children?.find((node) => node.type === ART.store);
	for (const entry of store?.children ?? []) {
		if (entry.type !== ART.storeEntry || (entry.data?.length ?? 0) < 36 || viewOf(entry.data!).getUint32(24, true)) continue;
		const data = new Uint8Array(36);
		data.fill(0, 2, 36);
		entry.data = data;
		entry.instance = 0;
	}
	packPictures(session.store);
}

export interface TableSpec {
	readonly rows: number;
	readonly columns: number;
	readonly frame: Rect;
	readonly texts: readonly string[];
}
/** Whole EMU steps whose sum is exactly the total. */
const evenly = (total: number, count: number): number[] =>
	Array.from({ length: count }, (_, i) => Math.round(((i + 1) * total) / count) - Math.round((i * total) / count));
export const gridField = (columns: readonly number[], rows: readonly number[]): PubField => {
	const steps = (sizes: readonly number[]): PubField[] => {
		let at = 0;
		return sizes.map((size) => structField(0, [longField(1, (at += size)), longField(2, size)]));
	};
	return structField(SHAPE.grid, [...steps(columns), ...steps(rows)], FT.structs);
};
export const cellField = (row: number, column: number, rowEnd = row, columnEnd = column): PubField => {
	const place = [row, rowEnd, column, columnEnd].flatMap((value, i) => (value ? [longField(i + 1, value)] : []));
	return structField(0, [...place, longField(9, 228180), ...[0x0a, 0x0b, 0x0c, 0x0d].map((id) => longField(id, MARGIN)), longField(0x0e, 114300)]);
};
export function addTable(session: PubSession, page: number, spec: TableSpec): number {
	const { rows, columns, frame, texts } = spec;
	const story = addStory(session.quill, texts);
	session.quill = story.quill;
	const cells = nextHandle(session, 1);
	const handle = insertShape(session, page, {
		type: TYPE.table,
		object: PO.table,
		frame,
		storyId: story.id,
		properties: [
			[PROP.marginLeft, 0], [PROP.marginTop, 0], [PROP.marginRight, 0], [PROP.marginBottom, 0],
			[PROP.textId, story.id], [383, 0x300000], [PROP.lineFlags, 0x80000],
		],
		fields: [
			...baseFields(259),
			longField(SHAPE.story, story.id),
			trueField(0x2a),
			longField(SHAPE.rows, rows),
			longField(SHAPE.columns, columns),
			longField(SHAPE.tableWidth, Math.round(frame.width)),
			longField(SHAPE.tableHeight, Math.round(frame.height)),
			longField(SHAPE.cells, cells, FT.own),
			gridField(evenly(Math.round(frame.width), columns), evenly(Math.round(frame.height), rows)),
			longField(0x70, -3),
			longField(0xb7, 0),
		],
	});
	const list = Array.from({ length: rows * columns }, (_, i) => cellField(Math.floor(i / columns), i % columns));
	putObjects(session, [
		{ handle: cells, entry: entryOf(PO.tableCells, handle, 258, 1, true), fields: [wordField(1, list.length), { id: 2, type: FT.array, fields: list }] },
	]);
	return handle;
}

/** Shapes that draw the cell fills and borders of tables. */
export function decorations(session: PubSession): { list: ArtNode[]; remove: (unit: ArtNode) => void; add: (shape: ArtNode) => void } {
	const drawing = session.escher.drawings.find((item) => item.number === DECORATIONS);
	const canvas = drawing?.node.children?.find((node) => node.type === ART.shapes);
	if (!canvas) refusePub('The publication has no drawing for table formatting');
	const sheet = drawingSheet(session, DECORATIONS);
	const document = session.store.document;
	return {
		list: canvas.children!.filter((node) => tableOf(node) !== undefined),
		remove: (unit) => {
			canvas.children = canvas.children!.filter((node) => node !== unit);
			forgetShapes(document, sheet, 1);
		},
		add: (shape) => {
			const id = newShapeId(document, sheet);
			const info = shape.children!.find((node) => node.type === ART.info)!;
			info.data = joinBytes([u32(id), info.data!.subarray(4)]);
			canvas.children!.push(shape);
		},
	};
}
export const decorationFields = (node: ArtNode): readonly PubField[] => clientFields(node.children?.find((child) => child.type === ART.anchor));
export const tableOf = (node: ArtNode): number | undefined => {
	const field = node.type === ART.shape ? fieldOf(decorationFields(node), 2) : undefined;
	return field?.type === FT.link ? numberOf([field], 2) : undefined;
};

/** Every object owned by one, itself included. */
function ownedObjects(session: PubSession, handle: number): number[] {
	const owned: number[] = [];
	const queue = [handle];
	while (queue.length) {
		const next = queue.pop()!;
		if (owned.includes(next)) continue;
		owned.push(next);
		for (const object of session.contents.objects.values()) if (objectOwner(object) === next) queue.push(object.handle);
	}
	return owned;
}
/** Object numbers that a field list refers to without owning them. */
function* weakReferences(fields: readonly PubField[]): Generator<number> {
	for (const field of fields) {
		if (field.fields) yield* weakReferences(field.fields);
		else if (field.type === FT.link) yield viewOf(field.data!).getUint32(0, true);
	}
}
function removeObjects(session: PubSession, handles: readonly number[]): void {
	const gone = new Set(handles);
	for (const object of session.contents.objects.values()) {
		if (gone.has(object.handle) || objectType(object) === PO.frameIndex) continue;
		for (const handle of weakReferences(object.fields ?? []))
			if (gone.has(handle)) refusePub(`Publisher object ${object.handle} still refers to what would be deleted`);
	}
	session.contents = editObjects(session.contents, (map) => handles.forEach((handle) => map.delete(handle)));
}

/** Take the story away with its last frame, or close the gap in the chain. */
function leaveStory(session: PubSession, storyId: number): void {
	const frames = session.framesOf(storyId);
	if (!frames.length) {
		session.quill = deleteStory(session.quill, session.storyIndex(storyId));
		return;
	}
	numberFrames(session, frames);
	session.quill = withoutLayout(session.quill);
}
/** Give the frames of a story their places in the chain. */
export function numberFrames(session: PubSession, frames: readonly number[]): void {
	frames.forEach((frame, i) => setFields(session, frame, (fields) => withField(fields, SHAPE.order, i ? longField(SHAPE.order, i) : undefined)));
}

const shapesIn = (unit: ArtNode): ArtNode[] => (isGroup(unit) ? unit.children!.flatMap(shapesIn) : [unit]);

/** Delete a shape, or a group with everything in it. */
export function deleteShape(session: PubSession, handle: number): void {
	const found = session.shape(handle);
	const owner = objectOwner(session.object(handle));
	if (owner === undefined) refusePub('The shape has no page');
	const records = shapesIn(found.unit);
	const handles = records.flatMap((shape) => handleOf(shape) ?? []);
	const stories = new Set(handles.flatMap((item) => numberOf(session.fields(item), SHAPE.story) ?? []));
	const { list, remove } = tableDecorations(session, handles);
	list.forEach(remove);
	releasePictures(session.store.document, records);
	found.parent.children = found.parent.children!.filter((unit) => unit !== found.unit);
	forgetShapes(session.store.document, drawingSheet(session), records.length);
	const isBackground = session.isBackground(handle, owner);
	if (isBackground) setFields(session, owner, (fields) => withField(fields, PAGE.background, undefined));
	else editChildren(session, owner, (children) => children.filter((child) => child !== handle));
	removeObjects(session, [...new Set(handles.flatMap((item) => ownedObjects(session, item)))]);
	session.shapesChanged();
	for (const story of stories) leaveStory(session, story);
	dropUnusedPictures(session);
	if (objectType(session.object(owner)) !== PO.group) return;
	const rest = session.shapesOf(owner);
	if (rest.length > 1) widenGroups(session, rest[0]!);
	else if (rest.length) ungroup(session, owner);
	else deleteShape(session, owner);
}
function tableDecorations(session: PubSession, handles: readonly number[]): ReturnType<typeof decorations> {
	const tables = handles.filter((handle) => objectType(session.object(handle)) === PO.table);
	if (!tables.length) return { list: [], remove: () => undefined, add: () => undefined };
	const all = decorations(session);
	return { ...all, list: all.list.filter((node) => tables.includes(tableOf(node)!)) };
}

/** Move a shape to another place in the stacking order of its page or group. */
export function restack(session: PubSession, found: ShapeRecord, index: number): void {
	const owner = objectOwner(session.object(found.handle))!;
	const units = session.shapesOf(owner).map((shape) => shape.unit);
	if (!Number.isInteger(index) || index < 0 || index >= units.length) refusePub('Stacking position is outside the page');
	const order = units.filter((unit) => unit !== found.unit);
	order.splice(index, 0, found.unit);
	// The places of these shapes stay; only who takes them changes.
	const places = new Set(units);
	let next = 0;
	found.parent.children = found.parent.children!.map((unit) => (places.has(unit) ? order[next++]! : unit));
	session.shapesChanged();
	const handles = session.shapesOf(owner).map((shape) => shape.handle);
	editChildren(session, owner, () => handles);
}

export function group(session: PubSession, handles: readonly number[]): number {
	if (handles.length < 2 || new Set(handles).size !== handles.length) refusePub('A group needs at least two different shapes');
	const owner = objectOwner(session.object(handles[0]!))!;
	const members = session.shapesOf(owner).filter((shape) => handles.includes(shape.handle));
	if (members.length !== handles.length) refusePub('The shapes of a group must be on the same page');
	if (objectType(session.object(owner)) !== PO.page) refusePub('Shapes inside a group cannot be grouped again');
	const { width, height } = session.pageSize;
	const boxes = members.map((shape) => {
		const frame = frameOf(session, shape);
		if (!frame || objectType(session.object(shape.handle)) === PO.table) refusePub('A table cannot be grouped');
		return turnedBox(frame, rotationOf(shape.shape));
	});
	const left = Math.min(...boxes.map((box) => box.x));
	const top = Math.min(...boxes.map((box) => box.y));
	const frame: Rect = {
		x: left,
		y: top,
		width: Math.max(...boxes.map((box) => box.x + box.width)) - left,
		height: Math.max(...boxes.map((box) => box.y + box.height)) - top,
	};
	const centre = groupOrigin(session, owner);
	const space: Rect = { ...frame, x: frame.x - width / 2 + centre.x, y: frame.y - height / 2 + centre.y };
	const handle = nextHandle(session);
	const id = newShapeId(session.store.document, drawingSheet(session));
	const holder = container(ART.shape, [
		{ version: 1, instance: 0, type: ART.bounds, data: joinBytes([space.x, space.y, space.x + space.width, space.y + space.height].map((side) => u32(Math.round(side)))) },
		{ version: 2, instance: 0, type: ART.info, data: joinBytes([u32(id), u32(FSP.group | FSP.anchored)]) },
		clientRecord(ART.anchor, [1, 2, 3, 4].map((side) => longField(side, 0))),
		clientRecord(ART.data, [longField(1, handle, FT.link)]),
	]);
	const unit = container(ART.shapes, [holder]);
	const parent = session.canvas;
	const at = parent.children!.indexOf(members.at(-1)!.unit);
	const taken = new Set(members.map((shape) => shape.unit));
	const frames = members.map((shape) => frameOf(session, shape)!);
	parent.children = parent.children!.flatMap((node, i) => (i === at ? [unit] : taken.has(node) ? [] : [node]));
	unit.children!.push(...members.map((shape) => shape.unit));
	for (const shape of members) toChild(shape.shape);
	putObjects(session, [
		{
			handle,
			entry: entryOf(PO.group, owner, 258, 22),
			fields: withChildren([...baseFields(256), longField(0xb7, 0)], members.map((shape) => shape.handle), SHAPE.groupCount, SHAPE.group),
		},
	]);
	session.contents = editObjects(session.contents, (map) =>
		members.forEach((shape) => map.set(shape.handle, reowned(map.get(shape.handle)!, handle))),
	);
	session.shapesChanged();
	editChildren(session, owner, () => session.shapesOf(owner).map((shape) => shape.handle));
	setFrame(session, session.shape(handle), frame);
	members.forEach((shape, i) => setFrame(session, session.shape(shape.handle), frames[i]!));
	return handle;
}
const reowned = (object: PubObject, owner: number): PubObject => ({ ...object, entry: withField(object.entry, 5, longField(5, owner, FT.link)) });
/** Where the page centre lies in the coordinates of its groups. */
function groupOrigin(session: PubSession, page: number): Point {
	const origin = fieldOf(session.fields(page), 0x11)?.fields;
	return { x: numberOf(origin, 1) ?? 0, y: numberOf(origin, 2) ?? 0 };
}
const setInfoFlags = (shape: ArtNode, change: (flags: number) => number): void => {
	const info = shape.children!.find((node) => node.type === ART.info)!;
	const data = new Uint8Array(info.data!);
	viewOf(data).setUint32(4, change(viewOf(data).getUint32(4, true)) >>> 0, true);
	info.data = data;
};
/** A shape in a group has a child anchor instead of a client anchor. */
function toChild(shape: ArtNode): void {
	const at = shape.children!.findIndex((node) => node.type === ART.anchor);
	shape.children![at] = atom(ART.childAnchor, new Uint8Array(16));
	setInfoFlags(shape, (flags) => flags | FSP.child);
}
function toTopLevel(shape: ArtNode): void {
	const at = shape.children!.findIndex((node) => node.type === ART.childAnchor);
	shape.children![at] = clientRecord(ART.anchor, [1, 2, 3, 4].map((side) => longField(side, 0)));
	setInfoFlags(shape, (flags) => flags & ~FSP.child);
}
export function ungroup(session: PubSession, handle: number): number[] {
	const found = session.shape(handle);
	if (!isGroup(found.unit) || !groupSpace(found.unit)) refusePub('The shape is not a group');
	if (rotationOf(found.shape)) refusePub('A turned group cannot be ungrouped');
	const owner = objectOwner(session.object(handle))!;
	if (objectType(session.object(owner)) !== PO.page) refusePub('A group inside a group cannot be ungrouped');
	const members = session.shapesOf(handle);
	const frames = members.map((shape) => frameOf(session, shape)!);
	const at = found.parent.children!.indexOf(found.unit);
	found.parent.children!.splice(at, 1, ...found.unit.children!.slice(1));
	for (const shape of members) toTopLevel(shape.shape);
	forgetShapes(session.store.document, drawingSheet(session), 1);
	session.contents = editObjects(session.contents, (map) => {
		members.forEach((shape) => map.set(shape.handle, reowned(map.get(shape.handle)!, owner)));
		map.delete(handle);
	});
	session.shapesChanged();
	editChildren(session, owner, () => session.shapesOf(owner).map((shape) => shape.handle));
	members.forEach((shape, i) => setFrame(session, session.shape(shape.handle), frames[i]!));
	return members.map((shape) => shape.handle);
}

/** Field of the page settings that holds the name. */
export const PAGE_NAME = 1;

/** Add an empty page behind another one, with the same master. */
export function addPage(session: PubSession, after: number, masterId: number | undefined): number {
	const source = session.publicationPage(after);
	const root = session.document;
	const handle = nextHandle(session);
	const web = numberOf(source.fields, PAGE.web);
	const form = numberOf(source.fields, PAGE.form);
	if (web === undefined || form === undefined) refusePub('The page has no settings to copy');
	const count = numberOf(root.fields, DOC.pageCount) ?? 0;
	const fields = [PAGE.count, PAGE.shapes, PAGE.ignoreMaster, PAGE.background].reduce<readonly PubField[]>(
		(list, id) => withField(list, id, undefined),
		source.fields,
	);
	const place = new Uint8Array(8);
	viewOf(place).setUint32(0, 2, true);
	viewOf(place).setUint32(4, count, true);
	const changes: PubField[] = [
		{ id: PAGE.place, type: FT.pair, data: place },
		longField(PAGE.web, handle + 1, FT.own),
		longField(PAGE.form, handle + 2, FT.own),
		...(masterId === undefined ? [] : [longField(PAGE.master, masterId, FT.link)]),
	];
	const copy = (from: number, to: number): PubObject => ({ ...reowned(session.object(from), handle), handle: to });
	putObjects(session, [
		{
			handle,
			entry: session.object(after).entry,
			fields: changes.reduce<readonly PubField[]>((list, field) => withField(list, field.id, field), fields),
		},
		{ ...copy(web, handle + 1), fields: withField(session.fields(web), PAGE_NAME, undefined), raw: undefined },
		copy(form, handle + 2),
	]);
	setFields(session, root.handle, (list) => {
		const pages = childHandles(list, DOC.pages);
		pages.splice(pages.indexOf(after) + 1, 0, handle);
		return withField(withChildren(list, pages, 1, DOC.pages), DOC.pageCount, longField(DOC.pageCount, count + 1));
	});
	return handle;
}
export function deletePage(session: PubSession, handle: number): void {
	const page = session.publicationPage(handle);
	if (session.pages.filter((item) => item.kind === 'page').length < 2) refusePub('A publication needs at least one page');
	const background = numberOf(page.fields, PAGE.background);
	if (background !== undefined && session.shapes.has(background)) deleteShape(session, background);
	for (const shape of session.shapesOf(handle)) deleteShape(session, shape.handle);
	setFields(session, session.document.handle, (fields) =>
		withChildren(fields, childHandles(fields, DOC.pages).filter((item) => item !== handle), 1, DOC.pages),
	);
	removeObjects(session, ownedObjects(session, handle));
}
