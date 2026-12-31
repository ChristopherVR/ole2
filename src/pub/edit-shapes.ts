/**
 * Adding, removing and arranging shapes. A shape is an OfficeArt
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
import { editObjects, childHandles, isGroupObject, objectOwner, objectType, PO, withChildren, withFields, type PubObject } from './contents.js';
import { ART, clientFields, clientRecord, PAGE_DRAWING, type ArtNode } from './escher.js';
import { addStory, deleteStory } from './edit-text.js';
import { fieldOf, FT, joinBytes, longField, numberOf, structField, textField, trueField, u32, viewOf, withField, wordField, type PubField } from './fields.js';
import { checkRect, frameOf, groupSpace, originOf, pageTurn, setFrame, setTurn, turnedBox, storedBox, widenGroups, type Rect } from './geometry.js';
import { withoutLayout } from './layout.js';
import { objectReference } from './object-reference.js';
import { withObjectStorage } from './object-storage.js';
import { refusePub } from './refusal.js';
import { DOC, handleOf, isGroup, PAGE, type PubSession, type ShapeRecord } from './session.js';
import { BAR_SET, SHAPE } from './shape-fields.js';

const MARGIN = 36576;
const DECORATIONS = 2;
/** Shape types without a preset name that this module creates. */
export const TYPE = { line: 20, picture: 1, table: 201, textBox: 202 } as const;
const FSP = { group: 0x01, child: 0x02, anchored: 0x200, typed: 0x800 } as const;
const MAX_HANDLE = 0xffff;

export const drawingSheet = (session: PubSession, number = PAGE_DRAWING): ArtNode =>
	container(RT.Slide, [container(RT.Drawing, [session.escher.drawings.find((item) => item.number === number)!.node])]);

/** Next free object number. Numbers are never used twice. */
export function nextHandle(session: PubSession, offset = 0): number {
	const handle = session.contents.slots + offset;
	if (handle > MAX_HANDLE) refusePub('The publication has no free object numbers');
	return handle;
}
/** Directory fields of an object as Publisher writes them. */
export const entryOf = (type: number, owner: number, flags: number, revision?: number, marked = false): PubField[] => [
	wordField(2, type),
	longField(5, owner, FT.link),
	wordField(6, flags, FT.short),
	...(marked ? [trueField(8)] : []),
	...(revision === undefined ? [] : [wordField(0x0b, revision)]),
];
export const putObjects = (session: PubSession, objects: readonly PubObject[]): void => {
	session.contents = editObjects(session.contents, (map) => objects.forEach((object) => map.set(object.handle, object)));
};
export function setFields(session: PubSession, handle: number, change: (fields: readonly PubField[]) => readonly PubField[]): void {
	putObjects(session, [withFields(session.object(handle), change(session.fields(handle)))]);
}

/** Children of a page or group in the Contents stream. */
function childList(session: PubSession, owner: number): { count: number; list: number } {
	return isGroupObject(session.object(owner))
		? { count: SHAPE.groupCount, list: SHAPE.group }
		: { count: PAGE.count, list: PAGE.shapes };
}
export function editChildren(session: PubSession, owner: number, change: (handles: number[]) => number[]): void {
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
export const filled: readonly ArtProperty[] = [
	[PROP.fillColor, 0x08000001],
	[PROP.fillBackColor, 0x08000007],
	[PROP.fillFlags, 0x100010],
	[PROP.lineFlags, 0x80008],
];
/** Neither fill nor line. */
export const bare: readonly ArtProperty[] = [
	[PROP.fillColor, 0x08000001],
	[PROP.fillBackColor, 0x08000007],
	[PROP.fillFlags, 0x100000],
	[PROP.lineFlags, 0x80000],
];
const EMPTY_PAIR = new Uint8Array(8);
/** Fields that every shape object starts with. */
export const baseFields = (wrap: number | undefined): PubField[] => [
	trueField(2),
	...(wrap === undefined ? [] : [wordField(SHAPE.wrap, wrap, FT.short)]),
	{ id: 0x0c, type: FT.pair, data: EMPTY_PAIR },
	{ id: 0x0d, type: FT.pair, data: EMPTY_PAIR },
];
export const extent = (frame: Rect): PubField[] => [
	longField(SHAPE.width, Math.round(frame.width)),
	longField(SHAPE.height, Math.round(frame.height)),
];

/** Create the two halves of a shape and put it in front of its page. */
export function insertShape(session: PubSession, page: number, spec: NewShape): number {
	const record = session.page(page);
	if (record.kind === 'other' && ![session.scratchPage, session.barPage].some((item) => item?.handle === page)) refusePub('The page cannot take shapes');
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
	return addFrame(session, page, frame, story.id);
}
/** A text box that shows a story the publication already has. */
export function addFrame(session: PubSession, page: number, frame: Rect, storyId: number): number {
	return insertShape(session, page, {
		type: TYPE.textBox,
		object: PO.shape,
		frame,
		storyId,
		properties: [...bare, [PROP.textId, storyId], [133, 1], [PROP.textFlags, 0x20000]],
		fields: [...baseFields(259), longField(SHAPE.story, storyId), ...extent(frame), longField(0xb7, 0)],
	});
}
export function addPresetShape(session: PubSession, page: number, preset: string, frame: Rect): number {
	const type = typeof preset === 'string' ? presetType(preset) : undefined;
	if (type === undefined) refusePub('Unknown preset shape');
	return addForm(session, page, type, frame);
}
/** A drawn form by its number, which can hold text later. */
export function addForm(session: PubSession, page: number, type: number, frame: Rect): number {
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
	// Packing fills a short stream with zeros as PowerPoint does; Publisher does not open a file with them.
	const end = (store?.children ?? []).reduce((last, { data }) => {
		const view = data && data.length >= 36 ? viewOf(data) : undefined;
		return view?.getUint32(20, true) ? Math.max(last, view.getUint32(28, true) + view.getUint32(20, true)) : last;
	}, 0);
	if (end < session.pictures.length && session.pictures.subarray(end).every((byte) => byte === 0)) session.pictures = new Uint8Array(session.pictures.subarray(0, end));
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
	return addStoryTable(session, page, {
		frame,
		storyId: story.id,
		widths: evenly(Math.round(frame.width), columns),
		heights: evenly(Math.round(frame.height), rows),
		cells: Array.from({ length: rows * columns }, (_, i) => cellField(Math.floor(i / columns), i % columns)),
	});
}
export interface StoryTable {
	readonly frame: Rect;
	readonly storyId: number;
	readonly widths: readonly number[];
	readonly heights: readonly number[];
	/** Cells in the order of their texts. */
	readonly cells: readonly PubField[];
}
/** A table that shows a story the publication already has. */
export function addStoryTable(session: PubSession, page: number, { frame, storyId, widths, heights, cells: list }: StoryTable): number {
	const cells = nextHandle(session, 1);
	const handle = insertShape(session, page, {
		type: TYPE.table,
		object: PO.table,
		frame,
		storyId,
		properties: [
			[PROP.marginLeft, 0], [PROP.marginTop, 0], [PROP.marginRight, 0], [PROP.marginBottom, 0],
			[PROP.textId, storyId], [383, 0x300000], [PROP.lineFlags, 0x80000],
		],
		fields: [
			...baseFields(259),
			longField(SHAPE.story, storyId),
			trueField(0x2a),
			longField(SHAPE.rows, heights.length),
			longField(SHAPE.columns, widths.length),
			longField(SHAPE.tableWidth, Math.round(frame.width)),
			longField(SHAPE.tableHeight, Math.round(frame.height)),
			longField(SHAPE.cells, cells, FT.own),
			gridField(widths, heights),
			longField(0x70, -3),
			longField(0xb7, 0),
		],
	});
	putObjects(session, [
		{ handle: cells, entry: entryOf(PO.tableCells, handle, 258, 1, true), fields: [wordField(1, list.length), { id: 2, type: FT.array, fields: list }] },
	]);
	return handle;
}

/** Shapes that draw the cell fills and borders of tables. */
export function decorations(session: PubSession): { list: ArtNode[]; remove: (unit: ArtNode) => void; add: (shape: ArtNode) => void } {
	const drawing = session.escher.drawings.find((item) => item.number === DECORATIONS);
	const canvas = drawing?.node.children?.find((node) => node.type === ART.shapes);
	if (!canvas?.children) refusePub('The publication has no drawing for table formatting');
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
/** Tables of decorations by their fields: every border that is set looks at all of them. */
const tables = new WeakMap<readonly PubField[], number>();
const NO_TABLE = -1;
export function tableOf(node: ArtNode): number | undefined {
	if (node.type !== ART.shape) return undefined;
	const fields = decorationFields(node);
	let table = tables.get(fields);
	if (table === undefined) {
		const field = fieldOf(fields, 2);
		table = (field?.type === FT.link ? numberOf([field], 2) : undefined) ?? NO_TABLE;
		tables.set(fields, table);
	}
	return table === NO_TABLE ? undefined : table;
}

/** Every object owned by one, itself included. */
export function ownedObjects(session: PubSession, handle: number): number[] {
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
/** Take shapes off the lists that name them without needing them: the shapes text runs around, and the copies of a navigation bar. */
export function unlist(session: PubSession, gone: ReadonlySet<number>): void {
	const stays = (item: PubField): boolean => !gone.has(numberOf([item], item.id) ?? 0);
	for (const object of [...session.contents.objects.values()]) {
		const around = objectType(object) === PO.shape ? fieldOf(object.fields, SHAPE.wrapped) : undefined;
		if (around?.fields?.some((item) => !stays(item))) {
			const fields = around.fields.filter(stays);
			setFields(session, object.handle, (all) => withField(all, SHAPE.wrapped, fields.length ? { ...around, fields } : undefined));
		}
		if (objectType(object) !== PO.navigationSet) continue;
		for (const set of object.fields ?? []) {
			const bars = fieldOf(set.fields, BAR_SET.bars);
			if (!set.fields || !bars?.fields?.some((item) => !stays(item))) continue;
			// The numbers of the entries are their places.
			const fields = bars.fields.filter(stays).map((item, id) => ({ ...item, id }));
			const next = withField(withField(set.fields, BAR_SET.bars, { ...bars, fields }), BAR_SET.count, longField(BAR_SET.count, fields.length));
			setFields(session, object.handle, (all) => withField(all, set.id, { ...set, fields: next }));
		}
	}
}
export function removeObjects(session: PubSession, handles: readonly number[]): void {
	const gone = new Set(handles);
	unlist(session, gone);
	for (const object of session.contents.objects.values()) {
		if (gone.has(object.handle) || objectType(object) === PO.frameIndex) continue;
		for (const handle of weakReferences(object.fields ?? []))
			if (gone.has(handle)) refusePub(`Publisher object ${object.handle} still refers to what would be deleted`);
	}
	for (const handle of handles) {
		const reference = objectReference(session, handle);
		if (reference) session.nodes = withObjectStorage(session.nodes, reference.number, undefined);
	}
	session.contents = editObjects(session.contents, (map) => handles.forEach((handle) => map.delete(handle)));
}

/** Take the story away with its last frame, or close the gap in the chain. */
export function leaveStory(session: PubSession, storyId: number): void {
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
	editChildren(session, owner, (children) => children.filter((child) => child !== handle));
	removeObjects(session, [...new Set(handles.flatMap((item) => ownedObjects(session, item)))]);
	session.shapesChanged();
	for (const story of stories) leaveStory(session, story);
	dropUnusedPictures(session);
	if (!isGroupObject(session.object(owner))) return;
	const rest = session.shapesOf(owner);
	if (rest.length > 1 || (rest.length && isMergeArea(session.shape(owner)))) widenGroups(rest[0]!);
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
	if (objectType(session.object(owner)) !== PO.page) return groupInside(session, owner, members);
	const page = originOf(session, handles[0]!);
	const boxes = members.map((shape) => {
		const frame = frameOf(session, shape);
		if (!frame) refusePub('The shape has no position');
		return turnedBox(frame, pageTurn(session, shape).angle);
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
	const space: Rect = { ...frame, x: frame.x - page.x + centre.x, y: frame.y - page.y + centre.y };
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
/** A group made of shapes of a group. It uses the coordinates of the group around it, so nothing in it moves. */
function groupInside(session: PubSession, owner: number, members: readonly ShapeRecord[]): number {
	const parent = members[0]!.parent;
	if (objectType(session.object(owner)) !== PO.group) refusePub('Publisher keeps this group for a design object; its shapes cannot be grouped');
	if (members.length === session.shapesOf(owner).length) refusePub('These shapes already are a group');
	const [handle, id] = [nextHandle(session), newShapeId(session.store.document, drawingSheet(session))];
	const boxes = members.map((shape) => storedBox(shape));
	const sides = [
		Math.min(...boxes.map((box) => box.x)), Math.min(...boxes.map((box) => box.y)),
		Math.max(...boxes.map((box) => box.x + box.width)), Math.max(...boxes.map((box) => box.y + box.height)),
	];
	const bounds = joinBytes(sides.map((side) => u32(Math.round(side))));
	const holder = container(ART.shape, [
		{ version: 1, instance: 0, type: ART.bounds, data: bounds },
		{ version: 2, instance: 0, type: ART.info, data: joinBytes([u32(id), u32(FSP.group | FSP.child | FSP.anchored)]) },
		atom(ART.childAnchor, bounds),
		clientRecord(ART.data, [longField(1, handle, FT.link)]),
	]);
	const taken = new Set(members.map((shape) => shape.unit));
	const unit = container(ART.shapes, [holder, ...taken]);
	const last = members.at(-1)!.unit;
	parent.children = parent.children!.flatMap((node) => (node === last ? [unit] : taken.has(node) ? [] : [node]));
	putObjects(session, [
		...members.map((shape) => reowned(session.object(shape.handle), handle)),
		{
			handle,
			entry: entryOf(PO.group, owner, 258, 22),
			fields: withChildren([...baseFields(256), longField(0xb7, 0)], members.map((shape) => shape.handle), SHAPE.groupCount, SHAPE.group),
		},
	]);
	session.shapesChanged();
	editChildren(session, owner, () => session.shapesOf(owner).map((shape) => shape.handle));
	return handle;
}
/** Move a shape from its page into a group on that page, or with undefined back out of its group. The caller sets the frame. */
export function moveToGroup(session: PubSession, handle: number, group: number | undefined): void {
	const found = session.shape(handle);
	const owner = objectOwner(session.object(handle))!;
	const next = group ?? objectOwner(session.object(owner))!;
	const place = { frame: frameOf(session, found)!, turn: pageTurn(session, found) };
	found.parent.children = found.parent.children!.filter((unit) => unit !== found.unit);
	if (group === undefined) {
		const around = session.shape(owner);
		around.parent.children!.splice(around.parent.children!.indexOf(around.unit) + 1, 0, found.unit);
		if (!around.groups.length) toTopLevel(found.shape);
	} else {
		session.shape(group).unit.children!.push(found.unit);
		if (!found.groups.length) toChild(found.shape);
	}
	putObjects(session, [reowned(session.object(handle), next)]);
	session.shapesChanged();
	for (const list of [owner, next]) editChildren(session, list, () => session.shapesOf(list).map((shape) => shape.handle));
	setTurn(session, session.shape(handle), place.turn, place.frame);
}
export const reowned = (object: PubObject, owner: number): PubObject => ({ ...object, entry: withField(object.entry, 5, longField(5, owner, FT.link)) });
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
const MERGE_AREA = 0x500;
/** The part of a page that a catalogue merge repeats is stored as a group with a mark. */
export const isMergeArea = (found: ShapeRecord): boolean => isGroup(found.unit) && getProp(found.shape, MERGE_AREA) !== undefined;
export function ungroup(session: PubSession, handle: number, area = false): number[] {
	const found = session.shape(handle);
	if (!isGroup(found.unit) || !groupSpace(found.unit)) refusePub('The shape is not a group');
	if (objectType(session.object(handle)) !== PO.group) refusePub('This version does not know this kind of group');
	if (isMergeArea(found) !== area) refusePub('Use removeMergeArea() for the area of a catalogue merge');
	const owner = objectOwner(session.object(handle))!;
	const members = session.shapesOf(handle);
	const looks = members.map((shape) => ({ frame: frameOf(session, shape)!, turn: pageTurn(session, shape) }));
	const at = found.parent.children!.indexOf(found.unit);
	found.parent.children!.splice(at, 1, ...found.unit.children!.slice(1));
	if (!found.groups.length) for (const shape of members) toTopLevel(shape.shape);
	forgetShapes(session.store.document, drawingSheet(session), 1);
	// What a wizard remembers of the group goes with it.
	const shapes = new Set(members.flatMap((shape) => ownedObjects(session, shape.handle)));
	removeObjects(session, ownedObjects(session, handle).filter((item) => item !== handle && !shapes.has(item)));
	unlist(session, new Set([handle]));
	session.contents = editObjects(session.contents, (map) => {
		members.forEach((shape) => map.set(shape.handle, reowned(map.get(shape.handle)!, owner)));
		map.delete(handle);
	});
	session.shapesChanged();
	editChildren(session, owner, () => session.shapesOf(owner).map((shape) => shape.handle));
	members.forEach((shape, i) => setTurn(session, session.shape(shape.handle), looks[i]!.turn, looks[i]!.frame));
	return members.map((shape) => shape.handle);
}
