/** One structural edit of a binary Visio v11 drawing: chunk splices, new and removed blocks, and
 * the pointer tables, strings and name lists that go with them. Nothing is written until
 * `apply`, so a refusal at any point leaves the input untouched. */
import { dataView, readVsdChunks, type VsdChunk, type VsdSplice } from './vsd-chunks.js';
import { newVsdBlock, rewriteVsdBlocks, vsdBlockTree } from './vsd-rebuild.js';
import {
	readVsdDrawing,
	VsdError,
	type VsdBlock,
	type VsdDrawingData,
	type VsdPageData,
} from './vsd-reader.js';
import { VsdPointerTable } from './vsd-table.js';

const STRING = 0x33;
const STRING_TABLE = 0x32;
const NAME_INDEX = 0xc9;
const NAME_ENTRY = 13;
const USED_TABLES = 0x3f;
const USED_TABLE = 0x40;
const FONT = 0xd7;
export const USED_LIST = 0x0b;
const PAGES = 0x27;
const MAX_NAME = 255;

/** One entry of a name list: string table indexes and the id of what they name. */
export interface VsdNameEntry {
	name: number;
	universal: number;
	owner: number;
	flag: number;
}

export function readVsdNameEntries(data: Uint8Array): VsdNameEntry[] {
	if (data.length < 4) return [];
	const view = dataView(data);
	const count = view.getUint32(0, true);
	if (count > (data.length - 4) / NAME_ENTRY) throw new VsdError('name-list');
	return Array.from({ length: count }, (_, i) => {
		const at = 4 + i * NAME_ENTRY;
		return {
			name: view.getUint32(at, true),
			universal: view.getUint32(at + 4, true),
			owner: view.getUint32(at + 8, true),
			flag: data[at + 12]!,
		};
	});
}

export function encodeVsdNameEntries(entries: readonly VsdNameEntry[]): Uint8Array {
	const data = new Uint8Array(4 + entries.length * NAME_ENTRY);
	const view = dataView(data);
	view.setUint32(0, entries.length, true);
	entries.forEach((entry, i) => {
		const at = 4 + i * NAME_ENTRY;
		view.setUint32(at, entry.name, true);
		view.setUint32(at + 4, entry.universal, true);
		view.setUint32(at + 8, entry.owner, true);
		data[at + 12] = entry.flag;
	});
	return data;
}

/** Content of a block without the size that a compressed one starts with. */
export function vsdBlockData(block: VsdBlock): Uint8Array {
	return block.bytes.subarray(block.format & 2 ? 4 : 0);
}

function withSize(block: VsdBlock, data: Uint8Array): Uint8Array {
	if (!(block.format & 2)) return data;
	const bytes = new Uint8Array(data.length + 4);
	// The size of a font leaves out its last word.
	const size = data.length - (block.type === FONT ? 4 : 0);
	dataView(bytes).setUint32(0, size, true);
	bytes.set(data, 4);
	return bytes;
}

/** Names are stored with a length of at most 255 characters and no control characters. */
export function validateVsdName(name: unknown): asserts name is string {
	if (
		typeof name !== 'string' ||
		!name ||
		name.length > MAX_NAME ||
		/[\u0000-\u001f\ufffc-\uffff]|\p{Surrogate}/u.test(name)
	) {
		throw new VsdError('invalid-name');
	}
}

export class VsdEdit {
	readonly drawing: VsdDrawingData;
	readonly splices = new Map<VsdBlock, VsdSplice[]>();
	readonly #data = new Map<VsdBlock, Uint8Array>();
	readonly #tables = new Map<VsdBlock, VsdPointerTable>();
	readonly #added: { -readonly [K in keyof VsdBlock]: VsdBlock[K] }[] = [];
	readonly #removed = new Set<VsdBlock>();

	constructor(readonly input: Uint8Array) {
		this.drawing = readVsdDrawing(input);
	}

	page(id: number): VsdPageData {
		const page = this.drawing.pages.find((item) => item.id === id);
		if (!page) throw new VsdError('missing-page');
		return page;
	}

	/** The block with a type below a parent of another type. */
	find(type: number, parentType: number, index?: number): VsdBlock {
		const block = this.drawing.blocks.find(
			(item) =>
				item.type === type &&
				item.parent?.type === parentType &&
				(index === undefined || item.index === index),
		);
		if (!block) throw new VsdError(`missing-block-${type.toString(16)}`);
		return block;
	}

	table(block: VsdBlock): VsdPointerTable {
		let table = this.#tables.get(block);
		if (!table) this.#tables.set(block, (table = new VsdPointerTable(block)));
		return table;
	}

	/** Replace the content of a block that holds neither chunks nor pointers. */
	setData(block: VsdBlock, data: Uint8Array): void {
		this.#data.set(block, withSize(block, data));
	}

	/** Content of a block with the changes made so far. */
	data(block: VsdBlock): Uint8Array {
		return vsdBlockData({ ...block, bytes: this.#data.get(block) ?? block.bytes });
	}

	splice(block: VsdBlock, ...splices: readonly VsdSplice[]): void {
		this.splices.set(block, [...(this.splices.get(block) ?? []), ...splices]);
	}

	/** Add a block at an unused index of a table. `data` has no size prefix. */
	addBlock(
		parent: VsdBlock,
		index: number,
		type: number,
		format: number,
		data: Uint8Array,
		ordered = false,
	): VsdBlock {
		const table = this.table(parent);
		if (index < table.length && !table.isFree(index)) throw new VsdError('pointer-in-use');
		table.set(index, type, format);
		if (ordered) table.order.push(index);
		const block = newVsdBlock(parent, index, table.pointerOffset(index), type, format, data);
		// Chunk streams have no size in front, even when they are compressed.
		const sized = (format & 2) !== 0 && ![8, 12, 13].includes(format >>> 4);
		const added = sized ? { ...block, bytes: withSize(block, data) } : block;
		this.#added.push(added);
		return added;
	}

	/** Remove a block with everything below it; other indexes stay as they are. */
	removeBlock(block: VsdBlock): void {
		if (!block.parent) throw new VsdError('root-block');
		this.table(block.parent).clear(block.index);
		for (const item of vsdBlockTree(this.drawing, block)) this.#removed.add(item);
	}

	/** Index of a stored text. */
	findString(text: string): number | undefined {
		const wanted = `${text}\0`;
		return [...this.drawing.blocks, ...this.#added].find(
			(item) =>
				item.type === STRING &&
				item.parent?.type === STRING_TABLE &&
				new TextDecoder('utf-16le').decode(vsdBlockData(item).subarray(4)).startsWith(wanted),
		)?.index;
	}

	/** Index of a string in the drawing's string table, where it is added when it is new. Visio
	 * loses names whose string stands in the table twice. */
	addString(text: string): number {
		validateVsdName(text);
		const known = this.findString(text);
		if (known !== undefined) return known;
		const strings = this.find(STRING_TABLE, 0x14);
		const table = this.table(strings);
		const index = table.length;
		const data = new Uint8Array(4 + text.length * 2 + 2);
		const view = dataView(data);
		for (let i = 0; i < text.length; i++) view.setUint16(4 + i * 2, text.charCodeAt(i), true);
		this.addBlock(strings, index, STRING, 0x41, data, table.order.length > 0);
		return index;
	}

	string(index: number): string | undefined {
		const block = this.drawing.blocks.find(
			(item) => item.type === STRING && item.parent?.type === STRING_TABLE && item.index === index,
		);
		if (!block) return undefined;
		const text = new TextDecoder('utf-16le').decode(vsdBlockData(block).subarray(4));
		return text.split('\0', 1)[0];
	}

	/** The lists of strings (0) and fonts (1) that a page, or another part of the drawing, uses. */
	usedList(pageId: number, kind: 0 | 1, tableOwner = PAGES): VsdBlock | undefined {
		return this.drawing.blocks.find(
			(item) =>
				item.type === USED_LIST &&
				item.index === kind &&
				item.parent?.type === USED_TABLE &&
				item.parent.index === pageId &&
				item.parent.parent?.type === USED_TABLES &&
				item.parent.parent.parent?.type === tableOwner,
		);
	}

	/** Record that a page uses a string or font. */
	markUsed(pageId: number, kind: 0 | 1, index: number, tableOwner = PAGES): void {
		this.markAllUsed(pageId, kind, [index], tableOwner);
	}

	markAllUsed(pageId: number, kind: 0 | 1, indexes: readonly number[], tableOwner = PAGES): void {
		const block = this.usedList(pageId, kind, tableOwner);
		if (!block) return;
		const values = readVsdUsedList(this.data(block));
		const next = new Set([...values, ...indexes]);
		if (next.size !== values.length) this.setData(block, encodeVsdUsedList([...next]));
	}

	/** Name lists that are blocks of their own, such as the page names. */
	names(parentType: number): { block: VsdBlock; entries: VsdNameEntry[] } {
		const block = this.find(NAME_INDEX, parentType);
		return { block, entries: readVsdNameEntries(this.data(block)) };
	}

	apply(): Uint8Array {
		const replaced = new Map(this.#data);
		for (const block of this.#removed) replaced.delete(block);
		for (const [block, table] of this.#tables) {
			if (this.#removed.has(block)) continue;
			const bytes = table.encode();
			if (block.offset >= 0) replaced.set(block, bytes);
			else (block as { bytes: Uint8Array }).bytes = bytes;
		}
		const structure = { add: this.#added, remove: this.#removed };
		return rewriteVsdBlocks(this.input, this.drawing, this.splices, replaced, structure);
	}
}

/** String or font indexes that a page uses, behind a zero word. */
export function readVsdUsedList(data: Uint8Array): number[] {
	const view = dataView(data);
	const values: number[] = [];
	for (let at = 2; at + 4 <= data.length; at += 4) values.push(view.getUint32(at, true));
	return values;
}

export function encodeVsdUsedList(values: readonly number[]): Uint8Array {
	const data = new Uint8Array(2 + values.length * 4);
	[...values]
		.sort((a, b) => a - b)
		.forEach((value, i) => dataView(data).setUint32(2 + i * 4, value, true));
	return data;
}

/** Chunks of a page block, checked to hold the whole page. */
export function vsdPageBlock(page: VsdPageData): { block: VsdBlock; chunks: VsdChunk[] } {
	const block = page.sheetRecord?.block;
	if (!block || block.type !== 0x15) throw new VsdError('unsupported-page-layout');
	for (const shape of page.shapes) {
		if (shape.headerRecord?.block !== block) throw new VsdError('unsupported-page-layout');
	}
	return { block, chunks: readVsdChunks(block.bytes) };
}
