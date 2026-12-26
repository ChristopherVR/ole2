/** Creates, copies, changes and deletes the masters of a binary Visio v11 drawing.
 *
 * A master is a small drawing of its own: a table with a sheet, an icon, two texts and one block
 * for every shape, whose pointer index is the id of the shape. Its content is otherwise that of a
 * page. So a master is changed by laying its blocks out as a page for the time of the edit, with
 * every edit for pages at hand, and taking the page apart again. */
import { readVsdNames } from './vsd-format.js';
import { dataView, readVsdChunks, vsdDescendants, type VsdChunk } from './vsd-chunks.js';
import {
	encodeVsdNameEntries,
	readVsdNameEntries,
	readVsdUsedList,
	validateVsdName,
	VsdEdit,
	vsdBlockData,
} from './vsd-edit.js';
import { vsdIcon, type VsdIconColor } from './vsd-icon.js';
import { emptyVsdInstances, flattenVsdInstances, refreshVsdInstances } from './vsd-instances.js';
import {
	addVsdPageEntries,
	editVsdPageSize,
	newVsdPageSheet,
	vsdPageRoot,
} from './vsd-pages.js';
import { VsdPointerTable } from './vsd-table.js';
import {
	readVsdDrawing,
	VsdError,
	type VsdBlock,
	type VsdDrawingData,
	type VsdMasterData,
} from './vsd-reader.js';
import { joinBytes, u32 } from './vsd-records.js';
import { editVsdEndpoints } from './vsd-shape-edit.js';
import { transferVsdShape, type VsdPoint } from './vsd-structure.js';
import { replaceVsdShapeTransform } from './vsd-writer.js';

const NONE = 0xffffffff;
const ROOT = 0x14;
const MASTERS = 0x1d;
const MASTER = 0x1e;
const PAGES = 0x27;
const PAGE = 0x15;
const SHEET = 0x46;
const ICON = 0x23;
const TEXT = 0x0a;
const NAMES = 0xc9;
/** Formats of a page that is in no page order, and of a master's table and streams. */
const BACKGROUND_FORMAT = 0xd2;
const MASTER_FORMAT = 0x53;
const STREAM_FORMAT = 0xd2;
const ICON_INDEX = 1;
const PROMPT_INDEX = 2;
/** Place of the settings in the head: whether the icon follows the shapes comes first. */
const SETTINGS = 40;
const KEYWORDS_INDEX = 3;
/** Offsets in the header of a master's table. */
const MASTER_SERIAL = 18;
const MASTER_ID = 22;
/** The table's size word counts four bytes more than its header has. */
const HEAD = 68;
const MAX_MASTERS = 10_000;

export interface VsdMasterInfo {
	readonly id: number;
	readonly name: string | undefined;
}

type MasterEdit = (bytes: Uint8Array, pageId: number) => { bytes: Uint8Array; id: number };

function find(drawing: VsdDrawingData, type: number): VsdBlock {
	const block = drawing.blocks.find((item) => item.type === type);
	if (!block) throw new VsdError(`missing-block-${type.toString(16)}`);
	return block;
}

function masterBlock(drawing: VsdDrawingData, id: number): VsdBlock {
	const block = drawing.blocks.find(
		(item) => item.type === MASTER && item.index === id && item.parent?.type === MASTERS,
	);
	if (!block) throw new VsdError('missing-master');
	return block;
}

/** Blocks of a master, by their index. */
function parts(drawing: VsdDrawingData, master: VsdBlock): VsdBlock[] {
	return drawing.blocks.filter((item) => item.parent === master);
}

/** Id of the page that a master is laid out as. */
export function vsdMasterPageId(drawing: VsdDrawingData): number {
	return new VsdPointerTable(find(drawing, PAGES)).length;
}

/** Move the chunks of a sheet to another level, under another id. */
function relevel(bytes: Uint8Array, chunks: readonly VsdChunk[], id: number, by: 1 | -1): Uint8Array {
	const output = joinBytes(chunks.map((chunk) => bytes.subarray(chunk.offset, chunk.end)));
	const view = dataView(output);
	let at = 0;
	for (const [i, chunk] of chunks.entries()) {
		view.setUint16(at + 16, chunk.level + by, true);
		if (!i) {
			view.setUint32(at + 4, id, true);
			output[at + 18] = by > 0 ? 0x50 : 0;
		}
		at += chunk.end - chunk.offset;
	}
	return output;
}

/** Add a page with the content of a master. */
export function openVsdMaster(input: Uint8Array, masterId: number): { bytes: Uint8Array; pageId: number } {
	const edit = new VsdEdit(input);
	const { drawing } = edit;
	const master = masterBlock(drawing, masterId);
	const data = drawing.masters.find((item) => item.id === masterId);
	if (!data || data.issue) throw new VsdError('unsupported-master-shape');
	const pages = find(drawing, PAGES);
	const pageId = edit.table(pages).length;
	const blocks = parts(drawing, master);
	const sheet = blocks.find((item) => item.type === SHEET);
	if (!sheet) throw new VsdError('missing-page-sheet');
	const shapes = blocks.filter((item) => data.shapes.some((shape) => shape.headerRecord?.block === item));
	if (shapes.length !== data.shapes.length) throw new VsdError('unsupported-master-shape');
	const stream = joinBytes([
		vsdPageRoot(data.width ?? 1, data.height ?? 1, new VsdPointerTable(master).length),
		relevel(sheet.bytes, readVsdChunks(sheet.bytes), 0, 1),
		...shapes.map((block) => relevel(block.bytes, readVsdChunks(block.bytes), block.index, 1)),
	]);
	const used = (kind: 0 | 1): number[] => {
		const list = edit.usedList(masterId, kind, MASTERS);
		return list ? readVsdUsedList(edit.data(list)) : [];
	};
	edit.addBlock(pages, pageId, PAGE, BACKGROUND_FORMAT, stream);
	addVsdPageEntries(edit, pageId, PAGES, used(0), used(1));
	return { bytes: edit.apply(), pageId };
}

/** Store the page back into its master and drop it. */
function closeMaster(input: Uint8Array, masterId: number, pageId: number): Uint8Array {
	const edit = new VsdEdit(input);
	const { drawing } = edit;
	const master = masterBlock(drawing, masterId);
	const table = edit.table(master);
	const page = edit.page(pageId);
	const { block } = page.sheetRecord!;
	const chunks = readVsdChunks(block.bytes);
	const [root, sheet] = chunks;
	if (root?.type !== PAGE || sheet?.type !== SHEET) throw new VsdError('unsupported-page-layout');
	const old = parts(drawing, master);
	const kept = new Set<VsdBlock>();
	const store = (index: number, header: VsdChunk): void => {
		const own = [header, ...vsdDescendants(chunks, chunks.indexOf(header))];
		const bytes = relevel(block.bytes, own, NONE, -1);
		const found = old.find((item) => item.index === index);
		if (!found) {
			edit.addBlock(master, index, header.type, STREAM_FORMAT, bytes);
			return;
		}
		if (found.type !== header.type) throw new VsdError('pointer-in-use');
		kept.add(found);
		edit.splice(found, { offset: 0, remove: found.bytes.length, insert: bytes });
	};
	const sheetBlock = old.find((item) => item.type === SHEET);
	if (!sheetBlock) throw new VsdError('missing-page-sheet');
	store(sheetBlock.index, sheet);
	for (const shape of page.shapes) {
		store(shape.id, chunks.find((chunk) => chunk.start === shape.headerRecord!.offset)!);
	}
	const shapes = drawing.masters.find((item) => item.id === masterId)!.shapes;
	for (const item of old) {
		if (shapes.some((shape) => shape.headerRecord?.block === item) && !kept.has(item)) edit.removeBlock(item);
	}
	// A deleted shape at the end leaves its number free, as on a page.
	table.trim(Math.max(...[...kept].map((item) => item.index), KEYWORDS_INDEX) + 1);
	for (const kind of [0, 1] as const) {
		const used = edit.usedList(pageId, kind);
		if (used) edit.markAllUsed(masterId, kind, readVsdUsedList(edit.data(used)), MASTERS);
	}
	edit.removeBlock(block);
	edit.table(find(drawing, PAGES)).trim(pageId);
	for (const entry of drawing.blocks) {
		if (entry.index !== pageId || entry.parent?.parent?.type !== PAGES) continue;
		if (entry.type !== 0x40 && entry.type !== 0x45) continue;
		edit.removeBlock(entry);
		edit.table(entry.parent).trim(pageId);
	}
	return edit.apply();
}

/** Run an edit for pages on a master, and bring its instances up to date. */
export function editVsdMaster(
	input: Uint8Array,
	masterId: number,
	apply: (bytes: Uint8Array, pageId: number) => Uint8Array,
): Uint8Array {
	const { bytes, pageId } = openVsdMaster(input, masterId);
	const next = apply(bytes, pageId);
	if (next === bytes) return input;
	const ids = (drawing: Uint8Array): number[] => new VsdEdit(drawing).page(pageId).shapes.map(({ id }) => id);
	const left = new Set(ids(next));
	const emptied = emptyVsdInstances(input, masterId, new Set(ids(bytes).filter((id) => !left.has(id))));
	if (emptied !== input) return editVsdMaster(emptied, masterId, apply);
	return refreshVsdInstances(closeMaster(next, masterId, pageId), masterId, readVsdDrawing(input));
}

function nameList(edit: VsdEdit): VsdBlock | undefined {
	return edit.drawing.blocks.find((item) => item.type === NAMES && item.parent?.type === MASTERS);
}

function setName(edit: VsdEdit, id: number, name: string): number {
	validateVsdName(name);
	const list = nameList(edit);
	const entries = list ? readVsdNameEntries(edit.data(list)) : [];
	const lower = name.toLowerCase();
	const others = entries.filter(({ owner }) => owner !== id);
	if (others.some((entry) => edit.string(entry.name)?.toLowerCase() === lower)) {
		throw new VsdError('duplicate-name');
	}
	const index = edit.addString(name);
	const entry = { name: index, universal: index, owner: id, flag: 0 };
	const data = encodeVsdNameEntries([...others, entry].sort((a, b) => a.owner - b.owner));
	if (list) edit.setData(list, data);
	else {
		const masters = find(edit.drawing, MASTERS);
		const table = edit.table(masters);
		// Visio may leave an empty pointer where the list will be.
		const at = table.find(NAMES) ?? table.length;
		if (at < table.length) table.clear(at);
		edit.addBlock(masters, at, NAMES, 0x40, data);
	}
	return index;
}

function random(length: number): Uint8Array {
	return globalThis.crypto.getRandomValues(new Uint8Array(length));
}

/** Head of a new master's table: its size, id, the two parts of its unique ids and settings. */
export function newVsdMasterHead(id: number, base: Uint8Array, settings: readonly number[] = MASTER_SETTINGS, serial?: number): Uint8Array {
	const head = new Uint8Array(HEAD);
	const view = dataView(head);
	view.setUint32(0, HEAD + 4, true);
	view.setUint16(12, 2, true);
	head.set(random(4), MASTER_SERIAL);
	view.setUint32(MASTER_ID, id, true);
	if (serial !== undefined) {
		view.setUint32(MASTER_SERIAL, serial, true);
		view.setUint32(MASTER_ID, 0, true);
	}
	view.setUint32(26, NONE, true);
	// The id that copies of a master share is stored in two halves, the last one first.
	head.set(base.subarray(8, 16), 32);
	settings.forEach((value, i) => view.setUint16(SETTINGS + i * 2, value, true));
	head.set(base.subarray(4, 8), 52);
	head.set(base.subarray(0, 4), 56);
	return head;
}

/** Icon that follows the shapes, and a master that a drop finds by its id only. */
const MASTER_SETTINGS = [1, 1, 2, 0];
/** Icon that stays as it is, and a master that a drop also finds by its name. */
export const VSD_BUILT_IN_MASTER_SETTINGS = [0, 1, 0, 1];

/** An empty icon of 32 by 32 points, as Visio gives an empty master. */
const EMPTY_ICON = Uint8Array.from([
	0, 0, 0x20, 0, 0x20, 0, 0, 0, 0x0e, 0, 0, 0, 0, 0, 0xff, 0, 1, 0, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff, 0xff,
	0xff, 0x84, 0xff,
]);

/** Add a master without shapes. */
function addMaster(
	edit: VsdEdit,
	name: string,
	base: Uint8Array,
	content: readonly { index: number; type: number; format: number; data: Uint8Array }[],
	strings: readonly number[] = [],
	fonts: readonly number[] = [],
	head: (id: number) => Uint8Array = (id) => newVsdMasterHead(id, base, MASTER_SETTINGS),
): number {
	const masters = find(edit.drawing, MASTERS);
	const table = edit.table(masters);
	if (table.length >= MAX_MASTERS) throw new VsdError('master-budget');
	const id = table.length;
	const block = edit.addBlock(
		masters,
		id,
		MASTER,
		MASTER_FORMAT,
		joinBytes([head(id), new Uint8Array(12)]),
		true,
	);
	edit.table(block);
	for (const item of content) edit.addBlock(block, item.index, item.type, item.format, item.data);
	addVsdPageEntries(edit, id, MASTERS, [...strings, setName(edit, id, name)], fonts);
	return id;
}

const textBlock = (text: string): Uint8Array => {
	if (typeof text !== 'string' || text.includes('\0') || text.length > 32_000) {
		throw new VsdError('invalid-master-text');
	}
	const data = new Uint8Array(text.length * 2 + 2);
	for (let i = 0; i < text.length; i++) dataView(data).setUint16(i * 2, text.charCodeAt(i), true);
	return data;
};

/** Add an empty master with a page of the given size in inches. */
export function addVsdMaster(
	input: Uint8Array,
	name: string,
	{ width = 1, height = 1 }: { readonly width?: number; readonly height?: number } = {},
	base: Uint8Array = random(16),
	settings: readonly number[] = MASTER_SETTINGS,
	icon: Uint8Array = EMPTY_ICON,
	serial?: number,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const chunks = newVsdPageSheet(1, 1);
	const id = addMaster(edit, name, base, [
		{ index: 0, type: SHEET, format: STREAM_FORMAT, data: relevel(chunks, readVsdChunks(chunks), NONE, -1) },
		{ index: ICON_INDEX, type: ICON, format: 0x42, data: icon },
		{ index: PROMPT_INDEX, type: TEXT, format: 0x40, data: textBlock('') },
		{ index: KEYWORDS_INDEX, type: TEXT, format: 0x40, data: textBlock('') },
	], [], [], (id) => newVsdMasterHead(id, base, settings, serial));
	const bytes = editVsdMaster(edit.apply(), id, (next, pageId) => editVsdPageSize(next, pageId, width, height));
	return { bytes, id };
}

/** Make a master from a copy of a shape. */
export function addVsdMasterFromShape(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	name: string,
): { bytes: Uint8Array; id: number } {
	// The copy of an instance becomes independent of its own master.
	const flat = flattenVsdInstances(input, pageId, { shapeId });
	const { bytes, id } = addVsdMaster(flat, name);
	const next = editVsdMaster(bytes, id, (current, target) => {
		const copy = transferVsdShape(current, pageId, shapeId, target);
		return centre(copy.bytes, target, copy.id);
	});
	// Only the copy was to change: put the page back as it was.
	return { bytes: flat === input ? next : restorePage(input, next, pageId), id };
}

function restorePage(before: Uint8Array, after: Uint8Array, pageId: number): Uint8Array {
	const source = new VsdEdit(before).page(pageId).sheetRecord!.block;
	const edit = new VsdEdit(after);
	const { block } = edit.page(pageId).sheetRecord!;
	edit.splice(block, { offset: 0, remove: block.bytes.length, insert: source.bytes });
	return edit.apply();
}

/** Move the only shape of a master to the middle of a page that just holds it with its line. */
function centre(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	const drawing = readVsdDrawing(input);
	const shape = drawing.pages.find((page) => page.id === pageId)!.shapes.find(({ id }) => id === shapeId)!;
	const { transform, endpoints } = shape;
	if (!transform) throw new VsdError('missing-explicit-transform');
	const { width, height, localPinX, localPinY, angle, flipX, flipY } = transform;
	const corners: VsdPoint[] = [0, width].flatMap((x) =>
		[0, height].map((y) => {
			const dx = (x - localPinX) * (flipX ? -1 : 1);
			const dy = (y - localPinY) * (flipY ? -1 : 1);
			return {
				x: transform.pinX + dx * Math.cos(angle) - dy * Math.sin(angle),
				y: transform.pinY + dx * Math.sin(angle) + dy * Math.cos(angle),
			};
		}),
	);
	const xs = corners.map(({ x }) => x);
	const ys = corners.map(({ y }) => y);
	const [left, bottom] = [Math.min(...xs), Math.min(...ys)];
	const line = 0.75 / 72;
	const size = { width: Math.max(...xs) - left + line, height: Math.max(...ys) - bottom + line };
	const [x, y] = [line / 2 - left, line / 2 - bottom];
	const moved = endpoints
		? editVsdEndpoints(input, pageId, shapeId, {
				beginX: endpoints.beginX + x,
				beginY: endpoints.beginY + y,
				endX: endpoints.endX + x,
				endY: endpoints.endY + y,
			})
		: replaceVsdShapeTransform(input, pageId, shapeId, {
				...transform,
				pinX: transform.pinX + x,
				pinY: transform.pinY + y,
			});
	return editVsdPageSize(moved, pageId, size.width, size.height);
}

/** Head for a copy of a master. It keeps the id that says what it was made from. */
export function copyVsdMasterHead(drawing: VsdDrawingData, masterId: number): (id: number) => Uint8Array {
	const source = vsdBlockData(masterBlock(drawing, masterId));
	const length = dataView(source).getUint32(0, true) - 4;
	const head = new Uint8Array(source.subarray(0, length));
	return (id) => {
		head.set(random(4), MASTER_SERIAL);
		dataView(head).setUint32(MASTER_ID, id, true);
		return head;
	};
}

export const readVsdMasterName = (drawing: VsdDrawingData, masterId: number): string | undefined =>
	readVsdNames(drawing, MASTERS).get(masterId);

export const vsdMasterParts = (drawing: VsdDrawingData, masterId: number): VsdBlock[] =>
	parts(drawing, masterBlock(drawing, masterId));

/** Add a master from blocks that are already built. */
export function insertVsdMaster(
	edit: VsdEdit,
	name: string,
	content: readonly { index: number; type: number; format: number; data: Uint8Array }[],
	own: {
		readonly strings: readonly number[];
		readonly fonts: readonly number[];
		readonly head: (id: number) => Uint8Array;
	},
): { bytes: Uint8Array; id: number } {
	const id = addMaster(edit, name, new Uint8Array(16), content, own.strings, own.fonts, own.head);
	return { bytes: edit.apply(), id };
}

/** Copy a master under another name. */
export function duplicateVsdMaster(
	input: Uint8Array,
	masterId: number,
	name: string,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const master = masterBlock(edit.drawing, masterId);
	const used = (kind: 0 | 1): number[] => {
		const list = edit.usedList(masterId, kind, MASTERS);
		return list ? readVsdUsedList(edit.data(list)) : [];
	};
	const id = addMaster(
		edit,
		name,
		new Uint8Array(16),
		parts(edit.drawing, master).map((block) => ({
			index: block.index,
			type: block.type,
			format: block.format,
			data: new Uint8Array([8, 12, 13].includes(block.format >>> 4) ? block.bytes : vsdBlockData(block)),
		})),
		used(0),
		used(1),
		copyVsdMasterHead(edit.drawing, masterId),
	);
	return { bytes: edit.apply(), id };
}

/** Delete a master. Its instances stay as shapes of their own, as in Visio. */
export function deleteVsdMaster(input: Uint8Array, masterId: number): Uint8Array {
	masterBlock(readVsdDrawing(input), masterId);
	let current = input;
	const used = (data: VsdMasterData): boolean =>
		data.shapes.some((shape) => shape.masterPageId === masterId);
	for (const page of readVsdDrawing(input).pages) {
		if (used(page)) current = flattenVsdInstances(current, page.id, { masterId });
	}
	for (const other of readVsdDrawing(input).masters) {
		if (other.id === masterId || !used(other)) continue;
		current = editVsdMaster(current, other.id, (bytes, pageId) => flattenVsdInstances(bytes, pageId, { masterId }));
	}
	const edit = new VsdEdit(current);
	const { drawing } = edit;
	const list = nameList(edit);
	if (list) {
		const entries = readVsdNameEntries(edit.data(list));
		edit.setData(list, encodeVsdNameEntries(entries.filter(({ owner }) => owner !== masterId)));
	}
	edit.removeBlock(masterBlock(drawing, masterId));
	for (const entry of drawing.blocks) {
		if (entry.index !== masterId || entry.parent?.parent?.type !== MASTERS) continue;
		if (entry.type === 0x40 || entry.type === 0x45) edit.removeBlock(entry);
	}
	return edit.apply();
}

export function renameVsdMaster(input: Uint8Array, masterId: number, name: string): Uint8Array {
	const edit = new VsdEdit(input);
	masterBlock(edit.drawing, masterId);
	edit.markUsed(masterId, 0, setName(edit, masterId, name), MASTERS);
	return edit.apply();
}

const TEXT_INDEX = { prompt: PROMPT_INDEX, keywords: KEYWORDS_INDEX } as const;

export function readVsdMasterText(
	drawing: VsdDrawingData,
	masterId: number,
	kind: keyof typeof TEXT_INDEX,
): string {
	const block = parts(drawing, masterBlock(drawing, masterId)).find(
		(item) => item.type === TEXT && item.index === TEXT_INDEX[kind],
	);
	if (!block) return '';
	const data = vsdBlockData(block);
	return new TextDecoder('utf-16le').decode(data.subarray(0, data.length & ~1)).split('\0', 1)[0]!;
}

/** Draw the icon of a master. Visio then no longer makes one from its shapes. */
export function setVsdMasterIcon(input: Uint8Array, masterId: number, colorAt: VsdIconColor): Uint8Array {
	const edit = new VsdEdit(input);
	const master = masterBlock(edit.drawing, masterId);
	const block = parts(edit.drawing, master).find((item) => item.type === ICON);
	const data = vsdIcon(colorAt);
	const table = edit.table(master);
	table.header.setUint16(SETTINGS, VSD_BUILT_IN_MASTER_SETTINGS[0]!, true);
	if (block) edit.setData(block, data);
	else {
		if (ICON_INDEX < table.length) table.clear(ICON_INDEX);
		edit.addBlock(master, ICON_INDEX, ICON, 0x42, data);
	}
	return edit.apply();
}

/** Set the tip that Visio shows for a master, or the words that its search finds. */
export function setVsdMasterText(
	input: Uint8Array,
	masterId: number,
	kind: keyof typeof TEXT_INDEX,
	text: string,
): Uint8Array {
	const edit = new VsdEdit(input);
	const master = masterBlock(edit.drawing, masterId);
	const index = TEXT_INDEX[kind];
	const block = parts(edit.drawing, master).find((item) => item.type === TEXT && item.index === index);
	const data = textBlock(text);
	if (block) edit.setData(block, data);
	else {
		const table = edit.table(master);
		if (index < table.length) table.clear(index);
		edit.addBlock(master, index, TEXT, 0x40, data);
	}
	return edit.apply();
}
