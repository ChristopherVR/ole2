/** Adds, copies, deletes, orders, names and sizes pages of a binary Visio v11 drawing.
 *
 * The id of a page is the index of its pointer in the page table. The table's order list names
 * the foreground pages in reading order; two parallel tables hold the strings and fonts that a
 * page uses, and a list of its own holds the page names. */
import { changeVsdCells, vsdChunkData, vsdDouble } from './vsd-cells.js';
import { dataView, replaceVsdChunkData, type VsdChunk } from './vsd-chunks.js';
import {
	encodeVsdNameEntries,
	encodeVsdUsedList,
	readVsdUsedList,
	validateVsdName,
	VsdEdit,
	vsdPageBlock,
} from './vsd-edit.js';
import { VSD_UNITS } from './vsd-formula-names.js';
import { VsdError, type VsdBlock, type VsdDrawingData, type VsdPageData } from './vsd-reader.js';
import { VsdPointerTable } from './vsd-table.js';
import { f64, joinBytes, readVsdRecordLinks, u32, vsdChunk, vsdList } from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';

const NONE = 0xffffffff;
const ROOT = 0x14;
const PAGES = 0x27;
const PAGE = 0x15;
const PAGE_SHEET = 0x46;
const PAGE_CELLS = 0x92;
const FOREGROUND_FORMAT = 0xd3;
const BACKGROUND_FORMAT = 0xd2;
/** Offset of the background page id in the data of a page's root chunk. */
const BACK_PAGE = 8;
/** Offsets in the header of the drawing's top table. */
const ACTIVE_PAGE = 12;
const FOREGROUND_COUNTER = 136;
const BACKGROUND_COUNTER = 140;
const WINDOW = 0x2a;
/** Offset of a window's page id, behind the kind of what it shows. */
const WINDOW_PAGE = 6;
const USED_TABLES = 0x3f;
const DATA_TABLES = 0x44;
const MAX_PAGES = 1_000;
const MAX_SIZE = 1e6;
/** Cells of the page record. */
const WIDTH = 0;
const HEIGHT = 1;
const PAGE_SCALE = 4;
const DRAWING_SCALE = 5;
/** Unit code of a value that was entered in inches. */
const INCHES = 0x41;

/** Unit codes of page sizes and scales. */
const PAGE_UNITS = { in: INCHES, ft: 0x42, yd: 0x4b, mi: 0x44, mm: 0x46, cm: 0x45, m: 0x47, km: 0x48 } as const;

export type VsdPageUnit = keyof typeof PAGE_UNITS;

/** Unit of a page whose size has a unit code; undefined for other codes. */
export function vsdPageUnit(code: number): VsdPageUnit | undefined {
	return (Object.keys(PAGE_UNITS) as VsdPageUnit[]).find((unit) => PAGE_UNITS[unit] === code);
}

export interface VsdNewPage {
	readonly name: string;
	/** Size in inches of the drawing. */
	readonly width?: number;
	readonly height?: number;
	/** Unit in which Visio shows the page and enters lengths on it. Default `in`. */
	readonly unit?: VsdPageUnit;
	/** A background page is not in the page order; other pages show it behind their shapes. */
	readonly background?: boolean;
}

function pageTable(edit: VsdEdit): VsdBlock {
	const block = edit.drawing.blocks.find((item) => item.type === PAGES);
	if (!block) throw new VsdError('missing-page-table');
	return block;
}

/** A name that no other page has. */
function addPageName(edit: VsdEdit, pageId: number, name: string): number {
	validateVsdName(name);
	const { block, entries } = edit.names(PAGES);
	const others = entries.filter((entry) => entry.owner !== pageId);
	const lower = name.toLowerCase();
	if (others.some((entry) => edit.string(entry.name)?.toLowerCase() === lower)) {
		throw new VsdError('duplicate-name');
	}
	const index = edit.addString(name);
	const entry = { name: index, universal: index, owner: pageId, flag: 0 };
	const at = entries.findIndex(({ owner }) => owner === pageId);
	const next = at < 0 ? [...entries, entry] : entries.map((item, i) => (i === at ? entry : item));
	edit.setData(block, encodeVsdNameEntries(next));
	return index;
}

export function renameVsdPage(input: Uint8Array, pageId: number, name: string): Uint8Array {
	const edit = new VsdEdit(input);
	edit.page(pageId);
	edit.markUsed(pageId, 0, addPageName(edit, pageId, name));
	return edit.apply();
}

/** Move a foreground page to another place in the page order. */
export function moveVsdPage(input: Uint8Array, pageId: number, index: number): Uint8Array {
	const edit = new VsdEdit(input);
	if (edit.page(pageId).background) throw new VsdError('background-page-order');
	const table = edit.table(pageTable(edit));
	const others = table.order.filter((id) => id !== pageId);
	if (others.length + 1 !== table.order.length) throw new VsdError('missing-page-order');
	if (!Number.isInteger(index) || index < 0 || index > others.length) {
		throw new VsdError('invalid-page-index');
	}
	others.splice(index, 0, pageId);
	table.order = others;
	return edit.apply();
}

/** Ids of the foreground pages in reading order. */
export function readVsdPageOrder(drawing: VsdDrawingData): readonly number[] {
	const block = drawing.blocks.find((item) => item.type === PAGES);
	return block ? new VsdPointerTable(block).order : [];
}

function rootChunk(page: VsdPageData): { block: VsdBlock; root: VsdChunk; chunks: VsdChunk[] } {
	const { block, chunks } = vsdPageBlock(page);
	const [root] = chunks;
	if (root?.type !== PAGE || root.length < BACK_PAGE + 4) {
		throw new VsdError('unsupported-page-layout');
	}
	return { block, root, chunks };
}

/** Id of the page that is shown behind a page. */
export function readVsdBackPage(page: VsdPageData): number | undefined {
	const { block, root } = rootChunk(page);
	const id = dataView(block.bytes).getUint32(root.start + BACK_PAGE, true);
	return id === NONE ? undefined : id;
}

function setBackPage(edit: VsdEdit, page: VsdPageData, id: number): void {
	const { block, root } = rootChunk(page);
	edit.splice(block, { offset: root.start + BACK_PAGE, remove: 4, insert: u32(id) });
}

/** Show a background page behind a page, or none. */
export function editVsdBackPage(
	input: Uint8Array,
	pageId: number,
	backId: number | undefined,
): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	if (backId !== undefined) {
		if (!edit.page(backId).background) throw new VsdError('foreground-back-page');
		// Background pages can be stacked, but not in a circle.
		for (let id: number | undefined = backId, depth = 0; id !== undefined; depth++) {
			if (id === pageId || depth > MAX_PAGES) throw new VsdError('back-page-cycle');
			id = readVsdBackPage(edit.page(id));
		}
	}
	setBackPage(edit, page, backId ?? NONE);
	return edit.apply();
}

function size(...values: readonly unknown[]): void {
	if (!values.every((value) => typeof value === 'number' && value > 0 && value <= MAX_SIZE)) {
		throw new VsdError('invalid-page-size');
	}
}

const tagged = (unit: number, value: number): Uint8Array =>
	joinBytes([Uint8Array.of(unit), f64(value)]);

function editPageCells(
	input: Uint8Array,
	pageId: number,
	cells: readonly (readonly [cell: number, value: number])[],
): Uint8Array {
	const edit = new VsdEdit(input);
	const { block, chunks } = rootChunk(edit.page(pageId));
	const chunk = chunks.find((item) => item.type === PAGE_CELLS);
	if (!chunk) throw new VsdError('missing-page-size');
	const data = vsdChunkData(block.bytes, chunk);
	const { dependents } = readVsdRecordLinks(PAGE_CELLS, data)!;
	const read = dataView(data);
	const changes = cells.flatMap(([cell, value]) => {
		if (read.getFloat64(cell * 9 + 1, true) === value) return [];
		// Shapes can be placed relative to the page; their values would go stale.
		if (dependents.get(cell)?.some(({ sheet }) => sheet !== NONE)) {
			throw new VsdError('page-dependent-formula');
		}
		return [{ cell, value: vsdDouble(value), origin: 'local' as const }];
	});
	if (!changes.length) return input;
	const next = changeVsdCells(PAGE_CELLS, data, changes);
	for (const { cell } of changes) {
		const unit = data[cell * 9]!;
		next[cell * 9] = vsdPageUnit(unit) ? unit : INCHES;
	}
	edit.splice(block, replaceVsdChunkData(block.bytes, chunk, next));
	return edit.apply();
}

/** Set the page size in inches of the drawing. */
export function editVsdPageSize(
	input: Uint8Array,
	pageId: number,
	width: number,
	height: number,
): Uint8Array {
	size(width, height);
	return editPageCells(input, pageId, [
		[WIDTH, width],
		[HEIGHT, height],
	]);
}

/** Set how many inches of paper one inch of the drawing takes. */
export function editVsdPageScale(input: Uint8Array, pageId: number, scale: number): Uint8Array {
	size(scale, 1 / scale);
	const shrink = scale <= 1;
	return editPageCells(input, pageId, [
		[PAGE_SCALE, shrink ? 1 : scale],
		[DRAWING_SCALE, shrink ? 1 / scale : 1],
	]);
}

/** Give a page its entries in the two parallel tables: the strings and fonts it uses, and page
 * data. Visio's empty tables have headers of zeros around their own sizes. */
export function addVsdPageEntries(
	edit: VsdEdit,
	pageId: number,
	tableOwner: number,
	strings: readonly number[],
	fonts: readonly number[],
): void {
	const parallel = edit.drawing.blocks.filter(
		(block) => block.parent?.type === tableOwner && [USED_TABLES, DATA_TABLES].includes(block.type),
	);
	for (const block of parallel) {
		const used = block.type === USED_TABLES;
		const header = used
			? joinBytes([u32(0x34, 0), new Uint8Array(40)])
			: joinBytes([u32(0x3c, 0, 0, 0), Uint8Array.of(0, 0, 4, 0), new Uint8Array(36)]);
		// A table starts out with no pointers and no order.
		const empty = joinBytes([header, new Uint8Array(used ? 16 : 12)]);
		const entry = edit.addBlock(block, pageId, used ? 0x40 : 0x45, 0x52, empty);
		edit.table(entry);
		if (!used) continue;
		[strings, fonts].forEach((values, kind) => {
			edit.addBlock(entry, kind, 0x0b, 0x41, encodeVsdUsedList(values), true);
		});
	}
}

/** First chunk of a page: how it is shown, and the id that its next shape gets. */
export function vsdPageRoot(width: number, height: number, next = 1): Uint8Array {
	const view = joinBytes([
		u32(0x60, 0, NONE),
		new Uint8Array(14),
		// Zoom to fit, seen from the middle of the page.
		f64(-1, width / 2, height / 2),
		new Uint8Array(16),
		u32(NONE, NONE),
		new Uint8Array(22),
	]);
	const root = joinBytes([vsdChunk(PAGE, NONE, 0, view, 0), u32(next, 0, 0)]);
	dataView(root).setUint32(8, next, true);
	return root;
}

/** The chunks of an empty page with Visio's default sheet. */
export function newVsdPageStream(width: number, height: number, unit: VsdPageUnit = 'in'): Uint8Array {
	size(width, height);
	return joinBytes([vsdPageRoot(width, height), newVsdPageSheet(width, height, unit)]);
}

export function newVsdPageSheet(width: number, height: number, unit: VsdPageUnit = 'in'): Uint8Array {
	const code = Object.hasOwn(PAGE_UNITS, unit) ? PAGE_UNITS[unit] : undefined;
	if (code === undefined) throw new VsdError('invalid-page-unit');
	// The scale is one of the unit; inches are shown as fractions.
	const scale = code === INCHES ? 0x49 : code;
	const sheetHead = new Uint8Array(0x44);
	dataView(sheetHead).setUint16(0, 2, true);
	sheetHead.fill(0xff, 2, 26);
	for (const at of [30, 38]) dataView(sheetHead).setUint32(at, NONE, true);
	const page = joinBytes([
		tagged(code, width),
		tagged(code, height),
		// Shadow offset, then page and drawing scale.
		tagged(0x3f, 0.125),
		tagged(0x3f, -0.125),
		tagged(scale, VSD_UNITS.get(scale)!.size),
		tagged(scale, VSD_UNITS.get(scale)!.size),
		new Uint8Array(23),
		tagged(0x50, 0),
		f64(1),
		Uint8Array.of(1),
		new Uint8Array(30),
		Uint8Array.of(1, 0xff, 3, 0, 0x1c, 0x7c, 0),
	]);
	const inch = (value: number): Uint8Array => tagged(0x40, value);
	const layout = joinBytes([
		Uint8Array.of(0, 0, 0, 0, 0, 1, 0, 0, 0),
		...[0.125, 0.125, 0.25, 0.25, 0.375, 0.375, 0.125, 0.125].map(inch),
		f64(0.66666666666667, 0.66666666666667),
		new Uint8Array(4),
		Uint8Array.of(1),
		new Uint8Array(35),
		Uint8Array.of(1, 0, 0, 0, 0x40, 0, 0),
	]);
	return joinBytes([
		vsdList(PAGE_SHEET, 0, 1, [], 2, 0x50, sheetHead),
		vsdList(0x68, 0, 2, [0, 1, 2], 3),
		newVsdRecord(PAGE_CELLS, 0, page),
		newVsdRecord(0xc0, 1, layout),
		newVsdRecord(0x9b, 2, new Uint8Array(69)),
		vsdList(0x67, 1, 2, [], 1),
		vsdChunk(0xc9, 0, 3, u32(0)),
	]);
}

/** Put a page stream into the page table, last in the order, with its name. */
function insertPage(
	edit: VsdEdit,
	stream: Uint8Array,
	name: string,
	background: boolean,
	from?: number,
): { bytes: Uint8Array; id: number } {
	if (edit.drawing.pages.length >= MAX_PAGES) throw new VsdError('page-budget');
	const pages = pageTable(edit);
	const table = edit.table(pages);
	const id = table.length;
	const format = background ? BACKGROUND_FORMAT : FOREGROUND_FORMAT;
	edit.addBlock(pages, id, PAGE, format, stream);
	if (!background) {
		const after = from === undefined ? table.order.length : table.order.indexOf(from) + 1;
		table.order.splice(after, 0, id);
	}
	const used = (kind: 0 | 1): number[] => {
		const list = from === undefined ? undefined : edit.usedList(from, kind);
		return list ? readVsdUsedList(edit.data(list)) : [];
	};
	addVsdPageEntries(edit, id, PAGES, [...used(0), addPageName(edit, id, name)], used(1));
	const root = edit.drawing.blocks.find((block) => block.type === ROOT && !block.parent);
	if (root) {
		const { header } = edit.table(root);
		const counter = background ? BACKGROUND_COUNTER : FOREGROUND_COUNTER;
		if (header.byteLength >= counter + 4) {
			header.setUint32(counter, header.getUint32(counter, true) + 1, true);
		}
	}
	return { bytes: edit.apply(), id };
}

/** Add an empty page behind the others. */
export function addVsdPage(input: Uint8Array, page: VsdNewPage): { bytes: Uint8Array; id: number } {
	const { name, width = 8.5, height = 11, background = false, unit } = page;
	const stream = newVsdPageStream(width, height, unit);
	return insertPage(new VsdEdit(input), stream, name, !!background);
}

/** Copy a page with everything on it; the copy follows the original. */
export function duplicateVsdPage(
	input: Uint8Array,
	pageId: number,
	name: string,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const { block } = rootChunk(page);
	return insertPage(edit, new Uint8Array(block.bytes), name, page.background, pageId);
}

/** Delete a page with its shapes. Pages that showed it as their background show none. */
export function deleteVsdPage(input: Uint8Array, pageId: number): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const table = edit.table(pageTable(edit));
	const rest = table.order.filter((id) => id !== pageId);
	if (!rest.length) throw new VsdError('last-page');
	for (const other of edit.drawing.pages) {
		if (other !== page && readVsdBackPage(other) === pageId) setBackPage(edit, other, NONE);
	}
	const { block, entries } = edit.names(PAGES);
	edit.setData(block, encodeVsdNameEntries(entries.filter(({ owner }) => owner !== pageId)));
	edit.removeBlock(rootChunk(page).block);
	for (const entry of edit.drawing.blocks) {
		if (entry.index !== pageId || entry.parent?.parent?.type !== PAGES) continue;
		if (entry.type === 0x40 || entry.type === 0x45) edit.removeBlock(entry);
	}
	// The drawing and its windows remember the page that was open.
	const root = edit.drawing.blocks.find((item) => item.type === ROOT && !item.parent);
	const header = root && edit.table(root).header;
	if (header && header.getUint32(ACTIVE_PAGE, true) === pageId) {
		header.setUint32(ACTIVE_PAGE, rest[0]!, true);
	}
	for (const window of edit.drawing.blocks) {
		if (window.type !== WINDOW) continue;
		const data = new Uint8Array(edit.data(window));
		if (data.length < WINDOW_PAGE + 4) continue;
		const view = dataView(data);
		if (view.getUint32(WINDOW_PAGE - 4, true) !== PAGE) continue;
		if (view.getUint32(WINDOW_PAGE, true) !== pageId) continue;
		view.setUint32(WINDOW_PAGE, rest[0]!, true);
		edit.setData(window, data);
	}
	return edit.apply();
}
