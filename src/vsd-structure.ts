/** Adds, copies and deletes shapes of a binary Visio v11 page.
 *
 * A page is one chunk stream. Every shape is a chunk with its records below it; its owner (the
 * page or a group) names it in an ordered list. Other shapes refer to it from formulas, and the
 * cells they read list them as dependents, so all three places change together. The layouts of
 * new shapes were taken from drawings that Visio 16 saved before and after the same action. */
import { VSD_IMAGE_ROW, vsdImageRecord, vsdPictureFormat } from './vsd-pictures.js';
import { vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	vsdDescendants,
	VSD_CHUNK_HEADER,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	encodeVsdNameEntries,
	readVsdNameEntries,
	readVsdUsedList,
	validateVsdName,
	type VsdNameEntry,
	VsdEdit,
	vsdBlockData,
	vsdPageBlock,
} from './vsd-edit.js';
import {
	readVsdFormula,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	type VsdCellAddress,
} from './vsd-formula.js';
import {
	readVsdDrawing,
	VsdError,
	type VsdBlock,
	type VsdPageData,
	type VsdShapeData,
} from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	f64,
	joinBytes,
	readVsdRecordLinks,
	u32,
	vsdCellBlock,
	vsdChunk,
	vsdDependent,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
	type VsdDependentEntry,
} from './vsd-records.js';
import { editVsdEndpoints, newVsdRecord } from './vsd-shape-edit.js';
import { validateVsdText } from './vsd-text.js';
import type { VsdFormats } from './vsd-format.js';
import { dropVsdRelations } from './vsd-containers.js';
import { newVsdInstanceRows } from './vsd-instance-rows.js';
import { VSD_OBJECT_ROWS, VSD_ROW_ALIGN, VSD_SECTION_RECORDS, VsdSheet } from './vsd-sheet.js';
import { replaceVsdShapeTransform } from './vsd-writer.js';

const NONE = 0xffffffff;
const PAGE = 0x15;
const PAGE_SHEET = 0x46;
const SHAPE = 0x48;
const GROUP = 0x47;
const FOREIGN = 0x4e;
const PICTURE = 0x0c;
const GUIDE = 0x4d;
const SHEETS = new Set([GROUP, SHAPE, GUIDE, FOREIGN]);
const SHAPE_LIST = 0x65;
const SHAPE_ID = 0x83;
const NAMES = 0xc9;
/** Flag of a name that Visio made up. */
const AUTOMATIC_NAME = 0x11;
const MASTERS = 0x1d;
const STYLES = 0x1a;
const STYLE = 0x4a;
/** Id of the built-in style `None`. */
const PLAIN_STYLE = 2;
const PROPERTIES = 0x68;
const GEOMETRY = 0x6c;
const TRANSFORM = 0x9b;
const ALIGN = 0x9f;
/** Section of a reference to a shape rather than to one of its cells. */
const WHOLE_SHEET = 0xff;
const ENDPOINTS = 0x9d;
const GLUE = 0xa4;
/** Cells of the glue record that watch the shape at either end of a connector. */
const BEGIN_TRIGGER = 0x0b;
const END_TRIGGER = 0x0c;
const CONNECTOR_LAYOUT = 0xbf;
/** Offset and values of a connector's record of which ends are glued. */
const GLUE_CODE = 5;
const GLUED_BOTH = 6;
const GLUED_END = 5;
const GLUED_BEGIN = 4;
const INSTANCE_BOUNDS = 0x28;
/** Section of a shape's first geometry list; rows count from 1. */
const FIRST_GEOMETRY = 0x0a;
/** Offset of the number of lists in the data of a sheet's header. */
const LIST_COUNT = 8;
const MAX_SHAPES = 20_000;
const MAX_POINTS = 5_000;

export interface VsdPoint {
	readonly x: number;
	readonly y: number;
}

/** The chunks of a page, by owner. The page sheet is a sheet like any shape. */
export class VsdPageChunks {
	readonly block: VsdBlock;
	readonly chunks: VsdChunk[];
	readonly root: VsdChunk;
	readonly sheet: VsdChunk;

	constructor(readonly page: VsdPageData) {
		if (page.shapeOrderIssue) throw new VsdError('unresolved-shape-order');
		({ block: this.block, chunks: this.chunks } = vsdPageBlock(page));
		const [root] = this.chunks;
		const sheet = this.chunks.find((chunk) => chunk.type === PAGE_SHEET);
		if (root?.type !== PAGE || !sheet) throw new VsdError('unsupported-page-layout');
		this.root = root;
		this.sheet = sheet;
	}

	get bytes(): Uint8Array {
		return this.block.bytes;
	}

	header(shape: VsdShapeData): VsdChunk {
		const chunk = this.chunks.find((item) => item.start === shape.headerRecord!.offset);
		if (!chunk) throw new VsdError('unsupported-shape-record');
		return chunk;
	}

	below(chunk: VsdChunk): VsdChunk[] {
		return vsdDescendants(this.chunks, this.chunks.indexOf(chunk));
	}

	/** Content of a shape itself, without the shapes inside it. */
	own(header: VsdChunk): VsdChunk[] {
		const below = this.below(header);
		const end = below.findIndex((chunk) => SHEETS.has(chunk.type));
		return end < 0 ? below : below.slice(0, end);
	}

	/** The ordered list of an owner's shapes. */
	shapeList(owner: VsdChunk): VsdChunk {
		const list = this.below(owner).find((chunk) => chunk.type === SHAPE_LIST);
		if (!list) throw new VsdError('missing-shape-order');
		return list;
	}

	/** Names of an owner's shapes, stored next to its shape list. */
	nameList(owner: VsdChunk): VsdChunk | undefined {
		const { level } = this.shapeList(owner);
		return this.below(owner).find((chunk) => chunk.type === NAMES && chunk.level === level);
	}

	ownerOf(shape: VsdShapeData): VsdChunk {
		const parent = this.page.shapes.find((item) => item.id === shape.parentId);
		return parent ? this.header(parent) : this.sheet;
	}

	get nextShapeId(): number {
		return this.root.list;
	}

	/** A new header of the page sheet, which also counts the sheet's lists. */
	addList(splice: VsdSplice): VsdSplice {
		const insert = new Uint8Array(splice.insert);
		const at = this.sheet.start - splice.offset + LIST_COUNT;
		dataView(insert).setUint16(at, dataView(insert).getUint16(at, true) + 1, true);
		return { ...splice, insert };
	}

	setNextShapeId(id: number): VsdSplice {
		return replaceVsdListIds(this.bytes, this.root, readVsdListIds(this.bytes, this.root).ids, id);
	}

	get end(): number {
		return this.chunks.at(-1)!.end;
	}
}

/** A shape with every shape inside it, owners first. */
export function vsdShapeTree(page: VsdPageData, shapeId: number): VsdShapeData[] {
	const root = page.shapes.find((shape) => shape.id === shapeId);
	if (!root) throw new VsdError('missing-shape');
	const tree = [root];
	const seen = new Set([root.id]);
	for (let i = 0; i < tree.length; i++) {
		for (const shape of page.shapes) {
			if (shape.parentId !== tree[i]!.id || seen.has(shape.id)) continue;
			seen.add(shape.id);
			tree.push(shape);
		}
	}
	return tree;
}

/** The entry of a shape in its owner's list. */
function shapeItem(chunks: VsdPageChunks, shape: VsdShapeData): VsdChunk {
	const items = chunks.below(chunks.shapeList(chunks.ownerOf(shape)));
	const view = dataView(chunks.bytes);
	const item = items.find(
		(chunk) => chunk.type === SHAPE_ID && view.getUint32(chunk.start, true) === shape.id,
	);
	if (!item) throw new VsdError('missing-shape-order');
	return item;
}

/** Store the names of an owner's shapes, in a new list when there is none yet. */
function setShapeNames(
	chunks: VsdPageChunks,
	owner: VsdChunk,
	entries: readonly VsdNameEntry[],
): VsdSplice[] {
	// Visio looks names up by id and misses the ones that are out of order.
	const data = encodeVsdNameEntries([...entries].sort((a, b) => a.owner - b.owner));
	const names = chunks.nameList(owner);
	if (names) return [replaceVsdChunkData(chunks.bytes, names, data)];
	const list = chunks.shapeList(owner);
	const end = chunks.below(list).at(-1)?.end ?? list.end;
	return [
		replaceVsdListIds(chunks.bytes, owner, readVsdListIds(chunks.bytes, owner).ids, owner.list + 1),
		{ offset: end, remove: 0, insert: vsdChunk(NAMES, owner.list, list.level, data) },
	];
}

/** Stored name of a shape; shapes without one are `Sheet.<id>` in Visio. */
export function readVsdShapeName(
	page: VsdPageData,
	shapeId: number,
	formats: VsdFormats,
): string | undefined {
	if (page.shapeOrderIssue) return undefined;
	const chunks = new VsdPageChunks(page);
	const shape = page.shapes.find(({ id }) => id === shapeId);
	if (!shape) throw new VsdError('missing-shape');
	const names = chunks.nameList(chunks.ownerOf(shape));
	if (!names) return undefined;
	const entries = readVsdNameEntries(vsdChunkData(chunks.bytes, names));
	const entry = entries.find((item) => item.owner === shapeId);
	return entry && formats.string(entry.name);
}

/** Give a shape a name that no other shape of its owner has. */
export function renameVsdShape(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	name: string,
): Uint8Array {
	validateVsdName(name);
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const [shape] = vsdShapeTree(page, shapeId) as [VsdShapeData];
	const chunks = new VsdPageChunks(page);
	const owner = chunks.ownerOf(shape);
	const names = chunks.nameList(owner);
	const entries = names ? readVsdNameEntries(vsdChunkData(chunks.bytes, names)) : [];
	const others = entries.filter((entry) => entry.owner !== shapeId);
	const lower = name.toLowerCase();
	if (others.some((entry) => edit.string(entry.name)?.toLowerCase() === lower)) {
		throw new VsdError('duplicate-name');
	}
	const index = edit.addString(name);
	edit.markUsed(pageId, 0, index);
	const next = [...others, { name: index, universal: index, owner: shapeId, flag: 0 }];
	edit.splice(chunks.block, ...setShapeNames(chunks, owner, next));
	return edit.apply();
}

/** Take a shape out of its owner's list, name entries included. */
function removeFromOwner(chunks: VsdPageChunks, shape: VsdShapeData): VsdSplice[] {
	const { bytes } = chunks;
	const list = chunks.shapeList(chunks.ownerOf(shape));
	const item = shapeItem(chunks, shape);
	const { ids } = readVsdListIds(bytes, list);
	const splices = [
		replaceVsdListIds(bytes, list, ids.filter((id) => id !== item.id)),
		removeVsdChunk(item),
	];
	const names = chunks.nameList(chunks.ownerOf(shape));
	if (names) {
		const entries = readVsdNameEntries(vsdChunkData(bytes, names));
		const kept = entries.filter((entry) => entry.owner !== shape.id);
		if (kept.length !== entries.length) {
			splices.push(replaceVsdChunkData(bytes, names, encodeVsdNameEntries(kept)));
		}
	}
	return splices;
}

/** A page without shapes has no list of them; give it an empty one, and one for their names. */
export function withVsdShapeList(input: Uint8Array, pageId: number): Uint8Array {
	const edit = new VsdEdit(input);
	const page = new VsdPageChunks(edit.page(pageId));
	const { block, chunks, sheet } = page;
	const below = vsdDescendants(chunks, chunks.indexOf(sheet));
	if (below.some((chunk) => chunk.type === SHAPE_LIST)) return input;
	const properties = below.findIndex((chunk) => chunk.type === PROPERTIES);
	const after = properties < 0 ? sheet : (vsdDescendants(below, properties).at(-1) ?? sheet);
	const { ids } = readVsdListIds(block.bytes, sheet);
	const header = replaceVsdListIds(block.bytes, sheet, ids, sheet.list + 2);
	edit.splice(
		block,
		page.addList(header),
		{
			offset: after.end,
			remove: 0,
			insert: joinBytes([
				vsdList(SHAPE_LIST, sheet.list, sheet.level + 1, []),
				vsdChunk(NAMES, sheet.list + 1, sheet.level + 1, u32(0)),
			]),
		},
	);
	return edit.apply();
}

/** Put a shape at a position among the shapes of its owner; the first one lies at the back. */
export function reorderVsdShape(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
): Uint8Array {
	const edit = new VsdEdit(input);
	const chunks = new VsdPageChunks(edit.page(pageId));
	const [shape] = vsdShapeTree(chunks.page, shapeId) as [VsdShapeData];
	const list = chunks.shapeList(chunks.ownerOf(shape));
	const { id } = shapeItem(chunks, shape);
	const { ids } = readVsdListIds(chunks.bytes, list);
	if (!Number.isInteger(index) || index < 0 || index >= ids.length) throw new VsdError('invalid-shape-index');
	if (ids[index] === id) return input;
	const rest = ids.filter((item) => item !== id);
	rest.splice(index, 0, id);
	edit.splice(chunks.block, replaceVsdListIds(chunks.bytes, list, rest));
	return edit.apply();
}

/** Append a shape to an owner's list. */
function addToOwner(chunks: VsdPageChunks, owner: VsdChunk, id: number, type: number): VsdSplice[] {
	const { bytes } = chunks;
	const list = chunks.shapeList(owner);
	const { ids } = readVsdListIds(bytes, list);
	const element = list.list;
	const last = chunks.below(list).filter((chunk) => chunk.type === SHAPE_ID).at(-1);
	const data = joinBytes([u32(id, type), new Uint8Array(2)]);
	return [
		replaceVsdListIds(bytes, list, [...ids, element], element + 1),
		{
			offset: (last ?? list).end,
			remove: 0,
			insert: newVsdRecord(SHAPE_ID, element, data, list.level + 1),
		},
	];
}

export interface VsdSheetLinks {
	readonly chunk: VsdChunk;
	readonly data: Uint8Array;
	readonly owner: VsdChunk;
}

/** Records of every sheet on the page that can name another sheet. */
export function linkedVsdRecords(chunks: VsdPageChunks): VsdSheetLinks[] {
	const result: VsdSheetLinks[] = [];
	const headers = new Set([
		chunks.sheet,
		...chunks.page.shapes.map((shape) => chunks.header(shape)),
	]);
	let owner = chunks.root;
	for (const chunk of chunks.chunks) {
		if (headers.has(chunk)) owner = chunk;
		if (vsdCellLayout(chunk.type)) {
			result.push({ chunk, data: vsdChunkData(chunks.bytes, chunk), owner });
		}
	}
	return result;
}

export interface ReleasedEnds {
	begin: boolean;
	end: boolean;
}

/** What the glue of a connector becomes when one of its ends lets go. */
function releasedGlue(
	chunks: VsdPageChunks,
	header: VsdChunk,
	isGone: (sheet: number) => boolean,
): ReleasedEnds {
	const released = { begin: false, end: false };
	for (const chunk of chunks.below(header)) {
		if (chunk.type !== GLUE && chunk.type !== ENDPOINTS) continue;
		const data = vsdChunkData(chunks.bytes, chunk);
		for (const { cell, bytes, sheets } of readVsdRecordLinks(chunk.type, data)!.formulas) {
			if (!sheets.some((at) => isGone(dataView(bytes).getUint32(at, true)))) continue;
			if (chunk.type === ENDPOINTS) released[cell < 2 ? 'begin' : 'end'] = true;
			else if (cell === BEGIN_TRIGGER) released.begin = true;
			else if (cell === END_TRIGGER) released.end = true;
		}
	}
	return released;
}

/** Dynamic glue that remains at each end, as Visio codes it; undefined leaves the record as is. */
function glueCode(chunk: VsdChunk, data: Uint8Array, glue: ReleasedEnds): Uint8Array | undefined {
	if (chunk.type !== CONNECTOR_LAYOUT || !(glue.begin || glue.end)) return undefined;
	const next = new Uint8Array(data);
	const old = next[GLUE_CODE]!;
	const begin = !glue.begin && (old === GLUED_BOTH || old === GLUED_BEGIN);
	const end = !glue.end && (old === GLUED_BOTH || old === GLUED_END);
	if (old !== GLUED_BOTH && old !== GLUED_END && old !== GLUED_BEGIN) return undefined;
	next[GLUE_CODE] = begin && end ? GLUED_BOTH : begin ? GLUED_BEGIN : end ? GLUED_END : 0;
	return next;
}

/** Formula of a connector record without the glue of the released ends; undefined for a constant. */
function withoutGlue(
	type: number,
	cell: number,
	bytes: Uint8Array,
	{ begin, end }: ReleasedEnds,
): Uint8Array | undefined {
	if (type === ENDPOINTS && (cell < 2 ? begin : end)) return undefined;
	if (type === GLUE && ((cell === BEGIN_TRIGGER && begin) || (cell === END_TRIGGER && end))) {
		return undefined;
	}
	return bytes;
}

function isReleasedEnd(
	entry: VsdDependentEntry,
	sheet: number,
	{ begin, end }: ReleasedEnds,
): boolean {
	return (
		entry.sheet === sheet &&
		entry.section === VSD_OBJECT_SECTION &&
		entry.row === VSD_ROW_ENDPOINTS &&
		(entry.cell < 2 ? begin : end)
	);
}

/** Take the glue off ends of a connector. Its triggers stay, as they do in Visio. */
export function releaseVsdGlue(
	chunks: VsdPageChunks,
	records: readonly VsdSheetLinks[],
	connectorId: number,
	ends: ReleasedEnds,
): VsdSplice[] {
	return records.flatMap(({ chunk, data, owner }) => {
		const own = owner.id === connectorId;
		const coded = own ? glueCode(chunk, data, ends) : undefined;
		let changed = !!coded;
		const next = changeVsdRecordLinks(chunk.type, coded ?? data, {
			formula: ({ cell, bytes }) => {
				const drop = own && chunk.type === ENDPOINTS && (cell < 2 ? ends.begin : ends.end);
				changed ||= drop;
				return drop ? undefined : bytes;
			},
			dependents: (_, entries) => {
				// Other cells of the connector, such as its width, go on reading the ends.
				if (own && chunk.type === ENDPOINTS) return entries;
				const kept = entries.filter((entry) => !isReleasedEnd(entry, connectorId, ends));
				changed ||= kept.length !== entries.length;
				return kept;
			},
		});
		return changed ? [replaceVsdChunkData(chunks.bytes, chunk, next)] : [];
	});
}

/** Delete a shape and everything in it. Connectors glued to it stay where they are, and formulas
 * that read it become constants with their last value, as in Visio. */
export function deleteVsdShape(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const chunks = new VsdPageChunks(page);
	const tree = vsdShapeTree(page, shapeId);
	const gone = new Set(tree.map((shape) => shape.id));
	const removed = new Set<VsdChunk>();
	const splices = removeFromOwner(chunks, tree[0]!);
	for (const shape of tree) {
		const header = chunks.header(shape);
		const below = chunks.below(header);
		for (const chunk of [header, ...below]) removed.add(chunk);
		const end = below.at(-1)?.end ?? header.end;
		splices.push({
			offset: header.offset,
			remove: end - header.offset,
			insert: new Uint8Array(0),
		});
	}
	const records = linkedVsdRecords(chunks).filter(({ chunk }) => !removed.has(chunk));
	const readsGone = ({ bytes, sheets }: { bytes: Uint8Array; sheets: readonly number[] }): boolean =>
		sheets.some((at) => gone.has(dataView(bytes).getUint32(at, true)));
	const key = (sheet: number, section: number, row: number, cell: number): string =>
		[sheet, section, row, cell].join();
	const constants = new Set<string>();
	// A shape that was glued to a guide loses the whole row for that.
	const adrift = new Set<VsdChunk>();
	for (const { chunk, data, owner } of records) {
		if (chunk.type !== ALIGN) continue;
		if (!readVsdRecordLinks(ALIGN, data)?.formulas.some(readsGone)) continue;
		adrift.add(owner);
		removed.add(chunk);
		const list = chunks.below(owner).filter((item) => item.offset < chunk.offset && item.level < chunk.level).at(-1)!;
		const { ids } = readVsdListIds(chunks.bytes, list);
		splices.push(
			replaceVsdListIds(chunks.bytes, list, ids.filter((id) => id !== chunk.id)),
			removeVsdChunk(chunk),
		);
		for (let cell = 0; cell < 6; cell++) constants.add(key(owner.id, 1, VSD_ROW_ALIGN, cell));
	}
	const isAdrift = (owner: VsdChunk, bytes: Uint8Array): boolean =>
		adrift.has(owner) && !!readVsdFormula(bytes)?.some(
			(token) => token.kind === 'reference' && token.sheetAt === undefined && token.address.section === 1 && token.address.row === VSD_ROW_ALIGN,
		);
	for (const { chunk, data, owner } of records) {
		if (removed.has(chunk)) continue;
		for (const formula of readVsdRecordLinks(chunk.type, data)?.formulas ?? []) {
			if (!readsGone(formula) && !isAdrift(owner, formula.bytes)) continue;
			const place = vsdRecordAddress(chunks.bytes, owner, chunks.below(owner), chunk);
			if (place) constants.add(key(owner.id, place.section, place.row, formula.cell));
		}
	}
	const released = new Map<VsdChunk, ReleasedEnds>();
	for (const { chunk, data, owner } of records) {
		if (removed.has(chunk)) continue;
		if (!released.has(owner)) {
			released.set(owner, releasedGlue(chunks, owner, (id) => gone.has(id)));
		}
		const glue = released.get(owner)!;
		const coded = glueCode(chunk, data, glue);
		let changed = !!coded;
		const next = changeVsdRecordLinks(chunk.type, coded ?? data, {
			formula: ({ cell, bytes, sheets }) => {
				const kept = readsGone({ bytes, sheets }) || isAdrift(owner, bytes)
					? dropVsdRelations(chunk.type, cell, bytes, gone)
					: withoutGlue(chunk.type, cell, bytes, glue);
				if (!kept || kept !== bytes) changed = true;
				return kept;
			},
			dependents: (_, entries) => {
				const kept = entries.filter(
					(entry) =>
						!gone.has(entry.sheet) &&
						!isReleasedEnd(entry, owner.id, glue) &&
						!constants.has(key(entry.sheet, entry.section, entry.row, entry.cell)),
				);
				if (kept.length !== entries.length) changed = true;
				return kept;
			},
		});
		if (changed) splices.push(replaceVsdChunkData(chunks.bytes, chunk, next));
	}
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

/** A copied formula that reads a sheet outside the copy. */
export interface VsdOutsideReader {
	readonly sheet: number;
	/** What it reads. */
	readonly address: VsdCellAddress;
	readonly reader: VsdDependentEntry;
}

/** Section and row of a record below a sheet's header, as formulas name them. */
export function vsdRecordAddress(
	bytes: Uint8Array,
	header: VsdChunk,
	own: readonly VsdChunk[],
	chunk: VsdChunk,
): { readonly section: number; readonly row: number } | undefined {
	const at = own.indexOf(chunk);
	const list = own.slice(0, at).filter((item) => item.level < chunk.level).at(-1);
	if (!list) return undefined;
	if (list.type === PROPERTIES) {
		const row = objectRow(chunk.type);
		return row === undefined ? undefined : { section: VSD_OBJECT_SECTION, row };
	}
	if (list.type === GEOMETRY) {
		const section = readVsdListIds(bytes, header).ids.indexOf(list.id);
		const row = readVsdListIds(bytes, list).ids.indexOf(chunk.id);
		return section < 0 || row < 0 ? undefined : { section: FIRST_GEOMETRY + section, row };
	}
	const place = [...VSD_SECTION_RECORDS].find(([, item]) => item.list === list.type);
	if (!place) return undefined;
	const [section] = place;
	const names = vsdDescendants(own, own.indexOf(list)).find((item) => item.type === NAMES);
	if (names) {
		const entry = readVsdNameEntries(vsdChunkData(bytes, names)).find(({ owner }) => owner === chunk.id);
		return entry && { section, row: entry.name };
	}
	const row = readVsdListIds(bytes, list).ids.indexOf(chunk.id);
	return row < 0 ? undefined : { section, row };
}

/** The chunks of copied shapes under new ids. `link` says whether a formula may go on reading a
 * sheet outside the copy; otherwise its value becomes a constant. */
export function copyVsdTree(
	chunks: VsdPageChunks,
	tree: readonly VsdShapeData[],
	ids: ReadonlyMap<number, number>,
	link: (item: VsdOutsideReader) => boolean,
): Uint8Array[] {
	const copied = new Set(ids.values());
	const copies: Uint8Array[] = [];
	for (const shape of tree) {
		const header = chunks.header(shape);
		const glue = releasedGlue(chunks, header, (id) => !ids.has(id));
		const copyId = ids.get(shape.id)!;
		const own = chunks.below(header);
		for (const chunk of [header, ...own]) {
			const raw = new Uint8Array(chunks.bytes.subarray(chunk.offset, chunk.end));
			const view = dataView(raw);
			if (chunk === header) {
				view.setUint32(4, copyId, true);
				// Owner and, for a master instance, the outermost shape of the instance.
				for (const at of [10, 14]) {
					const id = ids.get(view.getUint32(VSD_CHUNK_HEADER + at, true));
					if (id !== undefined) view.setUint32(VSD_CHUNK_HEADER + at, id, true);
				}
			} else if (chunk.type === SHAPE_ID) {
				const id = ids.get(view.getUint32(VSD_CHUNK_HEADER, true));
				if (id === undefined) throw new VsdError('missing-shape-order');
				view.setUint32(VSD_CHUNK_HEADER, id, true);
			} else if (chunk.type === INSTANCE_BOUNDS) {
				for (let at = VSD_CHUNK_HEADER; at + 4 <= raw.length; at += 4) {
					if (at === VSD_CHUNK_HEADER + 4) at += INSTANCE_FIXED;
					if (at + 4 > raw.length) break;
					const id = ids.get(view.getUint32(at, true));
					if (id !== undefined) view.setUint32(at, id, true);
				}
			} else if (vsdCellLayout(chunk.type)) {
				const data = vsdChunkData(chunks.bytes, chunk);
				const place = vsdRecordAddress(chunks.bytes, header, own, chunk);
				const next = changeVsdRecordLinks(chunk.type, glueCode(chunk, data, glue) ?? data, {
					formula: ({ cell, bytes, sheets }) => {
						const kept = withoutGlue(chunk.type, cell, bytes, glue);
						if (!kept || !sheets.length) return kept;
						const copy = new Uint8Array(bytes);
						for (const at of sheets) {
							const id = ids.get(dataView(bytes).getUint32(at, true));
							if (id !== undefined) dataView(copy).setUint32(at, id, true);
						}
						for (const token of readVsdFormula(copy)!) {
							if (token.sheetAt === undefined) continue;
							const sheet = dataView(copy).getUint32(token.sheetAt, true);
							if (copied.has(sheet)) continue;
							if (token.kind !== 'reference' || !place) throw new VsdError('unsupported-formula');
							const { sheet: _, ...address } = token.address;
							// Being in a container, or holding shapes, does not carry over.
							if (address.section === WHOLE_SHEET) return undefined;
							if (!link({ sheet, address, reader: { sheet: copyId, ...place, cell } })) return undefined;
						}
						return copy;
					},
					dependents: (_, entries) =>
						entries.flatMap((entry) => {
							const sheet = ids.get(entry.sheet);
							if (sheet === undefined || isReleasedEnd(entry, shape.id, glue)) return [];
							return [{ ...entry, sheet }];
						}),
				});
				copies.push(
					data.length > vsdCellLayout(chunk.type)!.flag
						? resized(raw, next, chunk)
						: raw,
				);
				continue;
			}
			copies.push(raw);
		}
	}
	return copies;
}

/** Enter readers in the records of the sheets that they read. */
function addVsdReaders(chunks: VsdPageChunks, readers: readonly VsdOutsideReader[]): VsdSplice[] {
	const records = new Map<string, VsdOutsideReader[]>();
	for (const item of readers) {
		const key = `${item.sheet}.${item.address.row}`;
		records.set(key, [...(records.get(key) ?? []), item]);
	}
	return [...records.values()].map((items) => {
		const { sheet, address } = items[0]!;
		const { chunk, data } = outsideRecord(chunks, sheet, address.row);
		const add = new Map<number, VsdDependentEntry[]>();
		for (const { address: { cell }, reader } of items) {
			add.set(cell, [...(add.get(cell) ?? []), reader]);
		}
		return replaceVsdChunkData(chunks.bytes, chunk, changeVsdRecordLinks(chunk.type, data, { add }));
	});
}

/** Copy a shape with everything in it, next to the original and with the same owner. Ends that
 * were glued to shapes outside the copy stay in place without glue. */
export function duplicateVsdShape(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const chunks = new VsdPageChunks(page);
	const tree = vsdShapeTree(page, shapeId);
	const first = chunks.nextShapeId;
	if (page.shapes.length + tree.length > MAX_SHAPES) throw new VsdError('shape-budget');
	const ids = new Map(tree.map((shape, i) => [shape.id, first + i]));
	const outside: VsdOutsideReader[] = [];
	const copies = copyVsdTree(chunks, tree, ids, (item) => {
		if (item.address.section !== VSD_OBJECT_SECTION) throw new VsdError('unsupported-formula');
		outside.push(item);
		return true;
	});
	const splices = [
		chunks.setNextShapeId(first + tree.length),
		...addToOwner(chunks, chunks.ownerOf(tree[0]!), first, chunks.header(tree[0]!).type),
	];
	splices.push(...addVsdReaders(chunks, outside));
	splices.push({ offset: chunks.end, remove: 0, insert: joinBytes(copies) });
	edit.splice(chunks.block, ...splices);
	return { bytes: edit.apply(), id: first };
}

/** Put a copy of a shape on another page of the drawing, on top of the shapes there. Formulas that
 * read other shapes of its page become constants; those that read the page read the new one. */
export function transferVsdShape(
	input: Uint8Array,
	fromId: number,
	shapeId: number,
	toId: number,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(withVsdShapeList(input, toId));
	const source = new VsdPageChunks(edit.page(fromId));
	const target = new VsdPageChunks(edit.page(toId));
	const tree = vsdShapeTree(source.page, shapeId);
	const [top] = tree as [VsdShapeData];
	if (target.page.shapes.length + tree.length > MAX_SHAPES) throw new VsdError('shape-budget');
	const first = target.nextShapeId;
	const ids = new Map(tree.map((shape, i) => [shape.id, first + i]));
	const outside: VsdOutsideReader[] = [];
	const records = target.below(target.sheet);
	const copies = joinBytes(
		copyVsdTree(source, tree, ids, (item) => {
			const type = VSD_OBJECT_ROWS.get(item.address.row);
			const known =
				item.sheet === 0 &&
				item.address.section === VSD_OBJECT_SECTION &&
				records.some((chunk) => chunk.type === type);
			if (known) outside.push(item);
			return known;
		}),
	);
	// The copy lies on the page itself, even when the original is in a group.
	dataView(copies).setUint32(VSD_CHUNK_HEADER + 10, target.sheet.id, true);
	for (const kind of [0, 1] as const) {
		const used = edit.usedList(fromId, kind);
		if (used) edit.markAllUsed(toId, kind, readVsdUsedList(edit.data(used)));
	}
	const listed = source.nameList(source.ownerOf(top));
	const name =
		listed &&
		readVsdNameEntries(vsdChunkData(source.bytes, listed)).find(({ owner }) => owner === top.id);
	const names = target.nameList(target.sheet);
	const taken = names ? readVsdNameEntries(vsdChunkData(target.bytes, names)) : [];
	if (name && !taken.some((entry) => entry.name === name.name)) {
		edit.splice(
			target.block,
			...setShapeNames(target, target.sheet, [...taken, { ...name, owner: first }]),
		);
	}
	edit.splice(
		target.block,
		target.setNextShapeId(first + tree.length),
		...addToOwner(target, target.sheet, first, source.header(top).type),
		...addVsdReaders(target, outside),
		{ offset: target.end, remove: 0, insert: copies },
	);
	return { bytes: edit.apply(), id: first };
}

/** Copy a shape and move the copy. */
export function copyVsdShape(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	offset: VsdPoint,
): { bytes: Uint8Array; id: number } {
	const { x, y } = offset;
	finite(x, y);
	const copy = duplicateVsdShape(input, pageId, shapeId);
	const { transform, endpoints } = vsdShapeTree(
		readVsdDrawing(copy.bytes).pages.find((page) => page.id === pageId)!,
		copy.id,
	)[0]!;
	if (!x && !y) return copy;
	if (endpoints) {
		const { beginX, beginY, endX, endY } = endpoints;
		const moved = { beginX: beginX + x, beginY: beginY + y, endX: endX + x, endY: endY + y };
		return { id: copy.id, bytes: editVsdEndpoints(copy.bytes, pageId, copy.id, moved) };
	}
	if (!transform) throw new VsdError('missing-transform');
	const moved = { ...transform, pinX: transform.pinX + x, pinY: transform.pinY + y };
	return { id: copy.id, bytes: replaceVsdShapeTransform(copy.bytes, pageId, copy.id, moved, true) };
}

/** Bounds, then five unused ids, between the first and the other shape ids of an instance. */
const INSTANCE_FIXED = 32 + 20;

function objectRow(type: number): number | undefined {
	for (const [row, record] of VSD_OBJECT_ROWS) if (record === type) return row;
	return undefined;
}

function outsideRecord(chunks: VsdPageChunks, sheet: number, row: number): { chunk: VsdChunk; data: Uint8Array } {
	const shape = chunks.page.shapes.find((item) => item.id === sheet);
	const header = shape ? chunks.header(shape) : sheet === chunks.sheet.id ? chunks.sheet : undefined;
	const type = VSD_OBJECT_ROWS.get(row);
	const chunk = header && chunks.below(header).find((item) => item.type === type);
	if (!chunk) throw new VsdError('unsupported-dependent-cell');
	return { chunk, data: vsdChunkData(chunks.bytes, chunk) };
}

/** A chunk with other data between its header and trailer. */
function resized(raw: Uint8Array, data: Uint8Array, chunk: VsdChunk): Uint8Array {
	const header = raw.slice(0, VSD_CHUNK_HEADER);
	dataView(header).setUint32(12, data.length, true);
	return joinBytes([header, data, raw.subarray(VSD_CHUNK_HEADER + chunk.length)]);
}

/** New shape content: the records below the header, and the ids of its geometry lists. */
interface NewShape {
	readonly type: number;
	readonly parts: readonly Uint8Array[];
	readonly geometry: readonly number[];
	/** Ids used below the header, which is where the next one continues. */
	readonly next: number;
	readonly master?: { readonly root: number; readonly page: number; readonly shape: number };
	readonly parent?: number;
	/** Set for an instance whose master has no shape: it has styles of its own. */
	readonly empty?: boolean;
	/** Set for a routed connector. */
	readonly connector?: boolean;
	/** Fill, line and text style, where they are not the drawing's defaults. */
	readonly styles?: readonly number[];
}

function shapeHeader(id: number, shape: NewShape, styles: readonly number[], sheet: number): Uint8Array {
	const head = new Uint8Array(0x44);
	const view = dataView(head);
	// Offsets count from the chunk's data, which starts eight bytes before the sub-header.
	const at = (offset: number, value: number): void => view.setUint32(offset - 8, value, true);
	view.setUint16(0, 2, true);
	at(10, shape.parent ?? sheet);
	for (let offset = 14; offset <= 54; offset += 4) at(offset, NONE);
	at(54, shape.connector ? 0x10 : 0);
	const inherited = shape.master;
	if (inherited) {
		at(14, inherited.root);
		at(18, inherited.page);
		at(26, inherited.shape);
	}
	if (shape.empty) for (const offset of [34, 42, 50]) at(offset, 0);
	else if (!inherited) {
		at(34, styles[0]!);
		at(42, styles[1]!);
		at(50, styles[2]!);
	}
	return vsdList(shape.type, id, 1, shape.geometry, shape.next, 0x50, head);
}

/** Styles that Visio gives a new shape: fill, line and text. */
function defaultStyles(edit: VsdEdit): number[] {
	const trailer = edit.drawing.blocks.find((block) => !block.parent)!;
	const head = vsdBlockData(trailer);
	const sheet = edit.drawing.blocks.find((block) => block.type === STYLES);
	if (!sheet || head.length < 36) return [0, 0, 0];
	const view = dataView(sheet.bytes);
	const styles = new Set(
		readVsdChunks(sheet.bytes)
			.filter((chunk) => chunk.type === STYLE)
			.map((chunk) => chunk.id),
	);
	// The drawing's top table stores the ids for new shapes in the order text, line, fill.
	return [32, 28, 24].map((at) => {
		const id = dataView(head).getUint32(at, true);
		return styles.has(id) ? id : 0;
	});
}

const at = (row: number, cell: number, section = VSD_OBJECT_SECTION) => ({ section, row, cell });
const inches = (value: number): Uint8Array => joinBytes([Uint8Array.of(0x40), f64(value)]);
const share = (cell: number, factor: number): Uint8Array =>
	joinBytes([code.cell(cell), code.number(factor), code.multiply]);

interface Box {
	readonly pinX: number;
	readonly pinY: number;
	readonly width: number;
	readonly height: number;
}

/** Transform of a two-dimensional shape whose pin is its centre. */
function boxTransform(id: number, { pinX, pinY, width, height }: Box, kind?: 'ellipse' | 'picture'): Uint8Array {
	// The curve of an ellipse and the image in a picture follow the size as well.
	const readers = (cell: number): Uint8Array => {
		const more =
			kind === 'ellipse'
				? [at(1, cell, FIRST_GEOMETRY), at(1, cell + 2, FIRST_GEOMETRY)]
				: kind === 'picture'
					? [at(VSD_IMAGE_ROW, cell)]
					: [];
		const entries = [at(1, cell + 2), ...more].map((address) => vsdDependent(id, address));
		return vsdCellBlock(3, cell, joinBytes(entries));
	};
	const values = [pinX, pinY, width, height, width / 2, height / 2].map(inches);
	const data = joinBytes([
		...values,
		Uint8Array.of(0x50),
		f64(0),
		new Uint8Array(3),
		// Constants: pin, size, angle, flips and resize mode.
		Uint8Array.of(1, 0xcf, 3),
		readers(2),
		vsdFormula(4, share(2, 0.5)),
		readers(3),
		vsdFormula(5, share(3, 0.5)),
	]);
	return newVsdRecord(TRANSFORM, 0, data);
}

function geometryList(id: number, rows: readonly Uint8Array[], open: boolean): Uint8Array[] {
	const ids = [0, ...rows.map((_, i) => i + 1)];
	return [
		vsdList(GEOMETRY, id, 2, ids, ids.length, 0x51),
		newVsdRecord(0x89, 0, Uint8Array.of(open ? 1 : 0, 1, 0x2f)),
		...rows,
	];
}

/** A move or line row whose coordinates are shares of the shape's size. */
function pointRow(index: number, size: VsdPoint, share01: VsdPoint): Uint8Array {
	const data = joinBytes([
		inches(size.x * share01.x),
		inches(size.y * share01.y),
		Uint8Array.of(1, 0),
		vsdFormula(0, share(2, share01.x)),
		vsdFormula(1, share(3, share01.y)),
	]);
	return newVsdRecord(index ? 0x8b : 0x8a, index + 1, data);
}

/** Rows of a path that ends where it starts: the last row reads the first one. */
function closedRows(id: number, size: VsdPoint, shares: readonly VsdPoint[]): Uint8Array[] {
	const [start] = shares as [VsdPoint];
	const end = shares.length + 1;
	const reader = (cell: number): Uint8Array =>
		vsdCellBlock(3, cell, vsdDependent(id, at(end, cell, FIRST_GEOMETRY)));
	const point = joinBytes([inches(size.x * start.x), inches(size.y * start.y), Uint8Array.of(1, 0)]);
	const first = joinBytes([
		point,
		vsdFormula(0, share(2, start.x)),
		vsdFormula(1, share(3, start.y)),
		reader(0),
		reader(1),
	]);
	const last = joinBytes([
		point,
		vsdFormula(0, code.row(1, FIRST_GEOMETRY, 0)),
		vsdFormula(1, code.row(1, FIRST_GEOMETRY, 1)),
	]);
	return [
		newVsdRecord(0x8a, 1, first),
		...shares.slice(1).map((point, i) => pointRow(i + 1, size, point)),
		newVsdRecord(0x8b, end, last),
	];
}

const BOX: readonly VsdPoint[] = [
	{ x: 0, y: 0 },
	{ x: 1, y: 0 },
	{ x: 1, y: 1 },
	{ x: 0, y: 1 },
];

function ellipseRow(size: VsdPoint): Uint8Array {
	const cells: [number, number, number][] = [
		[2, size.x, 0.5],
		[3, size.y, 0.5],
		[2, size.x, 1],
		[3, size.y, 0.5],
		[2, size.x, 0.5],
		[3, size.y, 1],
	];
	const data = joinBytes([
		...cells.map(([, length, factor]) => inches(length * factor)),
		Uint8Array.of(1, 0),
		...cells.map(([cell, , factor], i) => vsdFormula(i, share(cell, factor))),
	]);
	return newVsdRecord(0x8f, 1, data);
}

const properties = (records: readonly Uint8Array[], ids: readonly number[]): Uint8Array[] => [
	vsdList(PROPERTIES, 0, 2, ids),
	...records,
];

function textChunk(id: number, text: string): Uint8Array {
	const stored = text.endsWith('\n') ? text : `${text}\n`;
	validateVsdText(stored);
	const data = new Uint8Array(8 + stored.length * 2);
	for (let i = 0; i < stored.length; i++) {
		dataView(data).setUint16(8 + i * 2, stored.charCodeAt(i), true);
	}
	return vsdChunk(0x0e, id, 2, data);
}

/** What a new shape is; every length is in inches of the page. */
export type VsdNewShape =
	/** `data` is a PNG, JPEG, GIF or TIFF file. */
	| ({ readonly kind: 'picture'; readonly data: Uint8Array } & Box)
	| ({ readonly kind: 'rectangle' | 'ellipse' | 'text'; readonly text?: string } & Box)
	| {
			readonly kind: 'line';
			readonly beginX: number;
			readonly beginY: number;
			readonly endX: number;
			readonly endY: number;
			readonly text?: string;
	  }
	| {
			readonly kind: 'polyline';
			readonly points: readonly VsdPoint[];
			readonly closed?: boolean;
			readonly text?: string;
	  };

function finite(...values: readonly unknown[]): void {
	if (!values.every((value) => typeof value === 'number' && Number.isFinite(value))) {
		throw new VsdError('invalid-shape');
	}
}

function buildPicture(
	id: number,
	{ data, pinX, pinY, width, height }: Extract<VsdNewShape, { kind: 'picture' }>,
	style: number,
): NewShape {
	finite(pinX, pinY, width, height);
	if (width <= 0 || height <= 0) throw new VsdError('invalid-shape');
	const format = vsdPictureFormat(data);
	const parts = [
		...properties(
			[
				boxTransform(id, { pinX, pinY, width, height }, 'picture'),
				vsdImageRecord(id, 1, width, height, format),
			],
			[0, 1],
		),
		vsdChunk(PICTURE, 1, 2, data, 0x54),
		...geometryList(2, closedRows(id, { x: width, y: height }, BOX), false),
	];
	return { type: FOREIGN, parts, geometry: [2], next: 3, styles: [style, style, style] };
}

/** The style without line and fill, which Visio gives to pictures. */
function plainStyle(edit: VsdEdit): number {
	const block = edit.drawing.blocks.find((item) => item.type === STYLES);
	if (!block) return 0;
	const chunks = readVsdChunks(block.bytes);
	return chunks.some((chunk) => chunk.type === STYLE && chunk.id === PLAIN_STYLE) ? PLAIN_STYLE : 0;
}

function buildShape(id: number, spec: VsdNewShape, plain: number): NewShape {
	if (spec.kind === 'picture') return buildPicture(id, spec, plain);
	const text = spec.text === undefined || spec.text === '' ? undefined : String(spec.text);
	const tail = text === undefined ? [] : [textChunk(2, text)];
	const next = text === undefined ? 2 : 3;
	if (spec.kind === 'line') return buildLine(id, spec, tail, next);
	if (spec.kind === 'polyline') {
		const points = [...spec.points].map(({ x, y }) => ({ x, y }));
		if (points.length < 2 || points.length > MAX_POINTS) throw new VsdError('invalid-shape');
		points.forEach(({ x, y }) => finite(x, y));
		const xs = points.map((point) => point.x);
		const ys = points.map((point) => point.y);
		const left = xs.reduce((a, b) => Math.min(a, b));
		const bottom = ys.reduce((a, b) => Math.min(a, b));
		const size = {
			x: xs.reduce((a, b) => Math.max(a, b)) - left,
			y: ys.reduce((a, b) => Math.max(a, b)) - bottom,
		};
		const box = { pinX: left + size.x / 2, pinY: bottom + size.y / 2, width: size.x, height: size.y };
		const shares = points.map(({ x, y }) => ({
			x: size.x ? (x - left) / size.x : 0,
			y: size.y ? (y - bottom) / size.y : 0,
		}));
		const rows = spec.closed
			? closedRows(id, size, shares)
			: shares.map((point, i) => pointRow(i, size, point));
		const parts = [...properties([boxTransform(id, box)], [0]), ...geometryList(1, rows, !spec.closed), ...tail];
		return { type: SHAPE, parts, geometry: [1], next };
	}
	if (!['rectangle', 'ellipse', 'text'].includes(spec.kind)) throw new VsdError('invalid-shape');
	const { pinX, pinY, width, height } = spec;
	finite(pinX, pinY, width, height);
	if (width < 0 || height < 0) throw new VsdError('invalid-shape');
	const size = { x: width, y: height };
	const rows = spec.kind === 'ellipse' ? [ellipseRow(size)] : closedRows(id, size, BOX);
	const records = [boxTransform(id, { pinX, pinY, width, height }, spec.kind === 'ellipse' ? 'ellipse' : undefined)];
	if (spec.kind === 'text') {
		if (text === undefined) throw new VsdError('missing-text');
		records.push(newVsdRecord(0x85, 1, NO_LINE), newVsdRecord(0x86, 2, NO_FILL));
	}
	const parts = [
		...properties(records, records.map((_, i) => i)),
		...geometryList(1, rows, false),
		...tail,
	];
	return { type: SHAPE, parts, geometry: [1], next };
}

/** Line and fill records with only the pattern (none) set; other cells still follow the style. */
const NO_LINE = joinBytes([
	Uint8Array.of(0x30),
	f64(0.75 / 72),
	new Uint8Array(6),
	inches(0),
	Uint8Array.of(2, 0, 0, 0, 2, 0, 1, 4, 0, 0, 0),
]);
const NO_FILL = joinBytes([
	Uint8Array.of(1, 255, 255, 255, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 255, 255, 255, 0, 0),
	new Uint8Array(1),
	Uint8Array.of(0x3f),
	f64(0),
	Uint8Array.of(0x3f),
	f64(0),
	Uint8Array.of(0x50),
	f64(0),
	f64(1),
	Uint8Array.of(1, 4, 0),
]);

function buildLine(
	id: number,
	spec: Extract<VsdNewShape, { kind: 'line' }>,
	tail: readonly Uint8Array[],
	next: number,
): NewShape {
	const { beginX, beginY, endX, endY } = spec;
	finite(beginX, beginY, endX, endY);
	const width = Math.hypot(endX - beginX, endY - beginY);
	const angle = Math.atan2(endY - beginY, endX - beginX);
	const difference = (cell: number): Uint8Array =>
		joinBytes([code.cell(cell + 2), code.cell(cell), code.subtract]);
	const square = (cell: number): Uint8Array =>
		joinBytes([difference(cell), code.group, code.whole(2), code.power]);
	const middle = (cell: number): Uint8Array =>
		joinBytes([code.cell(cell), code.cell(cell + 2), code.add, code.group, code.whole(2), code.divide]);
	const BEGIN_X = 0x0a;
	const BEGIN_Y = 0x0b;
	const transform = joinBytes([
		...[(beginX + endX) / 2, (beginY + endY) / 2, width].map(inches),
		Uint8Array.of(0x3f),
		f64(0),
		inches(width / 2),
		inches(0),
		Uint8Array.of(0x50),
		f64(angle),
		new Uint8Array(3),
		// Constants: height, flips and resize mode.
		Uint8Array.of(1, 0x88, 3),
		vsdFormula(2, square(BEGIN_X), square(BEGIN_Y), code.add, code.call(0x11)),
		vsdFormula(6, difference(BEGIN_Y), difference(BEGIN_X), code.call(0x12)),
		vsdFormula(0, middle(BEGIN_X)),
		vsdFormula(1, middle(BEGIN_Y)),
		vsdCellBlock(3, 2, vsdDependent(id, at(1, 4))),
		vsdFormula(4, share(2, 0.5)),
		vsdCellBlock(3, 3, vsdDependent(id, at(1, 5))),
		vsdFormula(5, share(3, 0.5)),
	]);
	const readers = (pin: number): Uint8Array =>
		joinBytes([at(1, pin), at(1, 2), at(1, 6)].map((address) => vsdDependent(id, address)));
	const ends = joinBytes([
		...[beginX, beginY, endX, endY].map(inches),
		Uint8Array.of(1, 15),
		...[0, 1, 2, 3].map((cell) => vsdCellBlock(3, cell, readers(cell & 1))),
	]);
	const row = (index: number, factor: number): Uint8Array =>
		newVsdRecord(
			index ? 0x8b : 0x8a,
			index + 1,
			joinBytes([inches(width * factor), inches(0), Uint8Array.of(1, 2), vsdFormula(0, share(2, factor))]),
		);
	return {
		type: SHAPE,
		parts: [
			...properties([newVsdRecord(TRANSFORM, 0, transform), newVsdRecord(ENDPOINTS, 1, ends)], [0, 1]),
			...geometryList(1, [row(0, 0), row(1, 1)], true),
			...tail,
		],
		geometry: [1],
		next,
	};
}

/** Add a shape on top of the others on a page. */
export function addVsdShape(
	input: Uint8Array,
	pageId: number,
	spec: VsdNewShape,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(withVsdShapeList(input, pageId));
	const chunks = new VsdPageChunks(edit.page(pageId));
	const id = chunks.nextShapeId;
	return insertShapes(edit, chunks, [buildShape(id, spec, plainStyle(edit))]);
}

/** Add a group that is a rectangle itself, with one more rectangle in it that has the text. */
export function addVsdHeadedBox(
	input: Uint8Array,
	pageId: number,
	box: Box,
	headingHeight: number,
	text: string,
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(withVsdShapeList(input, pageId));
	const chunks = new VsdPageChunks(edit.page(pageId));
	const id = chunks.nextShapeId;
	const plain = plainStyle(edit);
	const group = buildShape(id, { kind: 'rectangle', ...box }, plain);
	const heading = buildShape(
		id + 1,
		{ kind: 'rectangle', pinX: box.width / 2, pinY: box.height, width: box.width, height: headingHeight, text },
		plain,
	);
	const list = [
		vsdList(SHAPE_LIST, group.next, 2, [0]),
		newVsdRecord(SHAPE_ID, 0, joinBytes([u32(id + 1, SHAPE), new Uint8Array(2)])),
	];
	return insertShapes(edit, chunks, [
		{ ...group, type: GROUP, parts: [...group.parts, ...list], next: group.next + 1 },
		{ ...heading, parent: id },
	]);
}

function insertShapes(
	edit: VsdEdit,
	chunks: VsdPageChunks,
	shapes: readonly NewShape[],
	owner = chunks.sheet,
	masterId?: number,
): { bytes: Uint8Array; id: number } {
	const id = chunks.nextShapeId;
	if (id + shapes.length >= NONE || chunks.page.shapes.length + shapes.length > MAX_SHAPES) {
		throw new VsdError('shape-budget');
	}
	const styles = defaultStyles(edit);
	const insert = joinBytes(
		shapes.flatMap((shape, i) => [
			shapeHeader(id + i, shape, shape.styles ?? styles, chunks.sheet.id),
			...shape.parts,
		]),
	);
	edit.splice(
		chunks.block,
		chunks.setNextShapeId(id + shapes.length),
		...addToOwner(chunks, owner, id, shapes[0]!.type),
		{ offset: chunks.end, remove: 0, insert },
	);
	// A new list of names comes behind the entry of the shape.
	if (masterId !== undefined) nameInstance(edit, chunks, masterId);
	return { bytes: edit.apply(), id };
}

/** Add a shape from records that are already built, with one style for line, fill and text. */
export function insertVsdParts(
	edit: VsdEdit,
	chunks: VsdPageChunks,
	parts: readonly Uint8Array[],
	geometry: readonly number[],
	next: number,
	style: number,
): { bytes: Uint8Array; id: number } {
	return insertShapes(edit, chunks, [{ type: SHAPE, parts, geometry, next, styles: [style, style, style] }]);
}

/** Transform of a master instance: the master's values, all inherited except where it is. */
function instanceTransform(source: VsdShapeData, pin?: VsdPoint): Uint8Array {
	const { transform, transformRecord } = source;
	if (!transform || !transformRecord) throw new VsdError('unsupported-master-shape');
	const { block, offset } = transformRecord;
	const values = block.bytes.slice(offset, offset + 66);
	if (pin) {
		dataView(values).setFloat64(1, pin.x, true);
		dataView(values).setFloat64(10, pin.y, true);
	}
	return newVsdRecord(TRANSFORM, 0, joinBytes([values, Uint8Array.of(1, pin ? 3 : 0, 0)]));
}

/** The first instance on a page is named after its master, as in Visio; others have no name. */
function nameInstance(edit: VsdEdit, chunks: VsdPageChunks, masterId: number): void {
	const names = chunks.nameList(chunks.sheet);
	const master = edit.drawing.blocks.some((item) => item.type === NAMES && item.parent?.type === MASTERS)
		? edit.names(MASTERS).entries.find((entry) => entry.owner === masterId)
		: undefined;
	if (!master) return;
	const entries = names ? readVsdNameEntries(vsdChunkData(chunks.bytes, names)) : [];
	if (entries.some((entry) => entry.name === master.name)) return;
	entries.push({ ...master, owner: chunks.nextShapeId, flag: AUTOMATIC_NAME });
	edit.markUsed(chunks.page.id, 0, master.name);
	edit.splice(chunks.block, ...setShapeNames(chunks, chunks.sheet, entries));
}

/** Add a routed connector whose parts are already built. */
export function insertVsdConnector(
	edit: VsdEdit,
	chunks: VsdPageChunks,
	parts: readonly Uint8Array[],
	geometry: readonly number[],
	next: number,
	master: { readonly page: number; readonly shape: number },
): { bytes: Uint8Array; id: number } {
	const root = chunks.nextShapeId;
	return insertShapes(edit, chunks, [
		{ type: SHAPE, parts, geometry, next, master: { root, ...master }, connector: true },
	], undefined, master.page);
}

/** What is left of an instance when its master loses the outer shape: an empty group of one inch that
 * still belongs to the master. `shrunk` is the size of the master's shape in sizes of the instance. */
export function addVsdEmptyInstance(
	input: Uint8Array,
	pageId: number,
	{ masterId, parentId, pin, shrunk }: { readonly masterId: number; readonly parentId?: number; readonly pin: VsdPoint; readonly shrunk: readonly [number, number] },
): { bytes: Uint8Array; id: number } {
	const edit = new VsdEdit(input);
	const chunks = new VsdPageChunks(edit.page(pageId));
	const id = chunks.nextShapeId;
	const parent = chunks.page.shapes.find((shape) => shape.id === parentId);
	const bounds = joinBytes([u32(id), f64(0, 0, ...shrunk), u32(id, NONE, NONE, NONE, NONE, NONE)]);
	const parts = [
		...properties([boxTransform(id, { pinX: pin.x, pinY: pin.y, width: 1, height: 1 })], [0]),
		vsdList(SHAPE_LIST, 1, 2, []),
		vsdChunk(INSTANCE_BOUNDS, 2, 2, bounds),
	];
	const group: NewShape = {
		type: GROUP,
		parts,
		geometry: [],
		next: 3,
		master: { root: id, page: masterId, shape: 0 },
		empty: true,
		parent: parent?.id,
	};
	return insertShapes(edit, chunks, [group], parent && chunks.header(parent));
}

/** Place an instance of a master that the drawing already holds. */
export function addVsdMasterInstance(
	input: Uint8Array,
	pageId: number,
	masterId: number,
	pin: VsdPoint,
): { bytes: Uint8Array; id: number } {
	const { x, y } = pin;
	finite(x, y);
	const edit = new VsdEdit(withVsdShapeList(input, pageId));
	const chunks = new VsdPageChunks(edit.page(pageId));
	const master = edit.drawing.masters.find((item) => item.id === masterId);
	if (!master) throw new VsdError('missing-master');
	if (master.issue) throw new VsdError('unsupported-master-shape');
	const known = new Set(master.shapes.map((shape) => shape.id));
	const roots = master.shapes.filter((shape) => !known.has(shape.parentId ?? NONE));
	const [root] = roots;
	// Visio wraps the shapes of such a master in a new group.
	if (roots.length !== 1 || !root) throw new VsdError('multi-shape-master');
	if (master.shapes.some((shape) => shape.endpoints)) throw new VsdError('one-dimensional-master');
	const first = chunks.nextShapeId;
	const tree = vsdShapeTree(master, root.id);
	const ids = new Map(tree.map((shape, i) => [shape.id, first + i]));
	const types = { shape: SHAPE, group: GROUP, foreign: FOREIGN, guide: 0x4d } as const;
	const shapes = tree.map((shape): NewShape => {
		const children = tree.filter((item) => item.parentId === shape.id);
		const order = shape.childShapeIds ?? children.map((item) => item.id);
		const parts = properties([instanceTransform(shape, shape === root ? { x, y } : undefined)], [0]);
		let next = 1;
		const rows = newVsdInstanceRows(new VsdSheet(shape), next);
		parts.push(...rows.parts);
		next += rows.parts.length;
		for (const name of rows.names) edit.markUsed(pageId, 0, name);
		if (shape.kind === 'group') {
			parts.push(vsdList(SHAPE_LIST, next++, 2, order.map((_, i) => i)));
			order.forEach((child, i) => {
				const type = types[tree.find((item) => item.id === child)!.kind];
				const data = joinBytes([u32(ids.get(child)!, type), new Uint8Array(2)]);
				parts.push(newVsdRecord(SHAPE_ID, i, data));
			});
		}
		if (shape === root) {
			const { width, height } = root.transform!;
			const members = tree.slice(1).map((item) => ids.get(item.id)!);
			const bounds = joinBytes([
				u32(first),
				f64(0, 0, width, height),
				u32(NONE, NONE, NONE, NONE, NONE, ...members, first),
			]);
			parts.push(vsdChunk(INSTANCE_BOUNDS, next++, 2, bounds));
		}
		return {
			type: types[shape.kind],
			parts,
			geometry: [],
			next,
			master: { root: first, page: masterId, shape: shape.id },
			parent: shape === root ? undefined : ids.get(shape.parentId!),
		};
	});
	return insertShapes(edit, chunks, shapes, undefined, masterId);
}
