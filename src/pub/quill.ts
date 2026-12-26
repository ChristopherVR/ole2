/**
 * The Quill text stream (`Quill/QuillSub/CONTENTS`): one text for all stories,
 * paragraph and character formatting in 512 byte pages, and tables that say
 * where each story, table cell and field starts.
 *
 * @module pub/quill
 */

import {
	encodeBlock,
	joinBytes,
	parseBlock,
	PubFormatError,
	sameBytes,
	u32,
	utf16Of,
	viewOf,
	type FieldBudget,
	type PubField,
} from './fields.js';

const SIGNATURE = 'CHNKINK ';
const PAGE = 512;
const FIRST_DIRECTORY = 0x18;
const DIRECTORY_ENTRIES = 20;
/** The first directory shares its page with the header. Publisher cannot open a file with one entry more in it. */
const FIRST_ENTRIES = 19;
const ENTRY_SIZE = 24;
const MAX_CHUNKS = 20_000;

export interface QuillChunk {
	readonly name: string;
	/** Tells chunks with the same name apart. For TCD and TOKN: the story number. */
	readonly index: number;
	readonly tag: number;
	readonly format: string;
	readonly data: Uint8Array;
}
/** Characters up to `end` that share one set of properties. */
export interface QuillRun {
	readonly end: number;
	readonly fields: readonly PubField[];
}
export interface QuillStory {
	/** Number the shapes refer to. */
	readonly id: number;
	readonly start: number;
	readonly end: number;
	readonly fields: readonly PubField[];
}
export interface PubQuill {
	readonly head: Uint8Array;
	/** Every chunk, including the ones rebuilt from the members below. */
	readonly chunks: readonly QuillChunk[];
	readonly text: string;
	readonly stories: readonly QuillStory[];
	/** Story numbers without a stored text, and the highest number ever given. */
	readonly lastStoryId: number;
	readonly paragraphs: readonly QuillRun[];
	readonly characters: readonly QuillRun[];
}

/** Positions and records of a "PLC" chunk. */
export interface QuillTable {
	readonly size: number;
	readonly flags: number;
	/** One position per record and a final one. */
	readonly positions: readonly number[];
	readonly rest: Uint8Array;
}

export function readTable(data: Uint8Array): QuillTable {
	if (data.length < 12) throw new PubFormatError('Truncated Quill table');
	const view = viewOf(data);
	const count = view.getUint32(0, true);
	const end = 12 + 4 * (count + 1);
	if (end > data.length) throw new PubFormatError('Quill table exceeds its chunk');
	const positions = Array.from({ length: count + 1 }, (_, i) => view.getUint32(12 + 4 * i, true));
	return { size: view.getUint32(4, true), flags: view.getUint32(8, true), positions, rest: data.subarray(end) };
}
export const writeTable = (table: QuillTable): Uint8Array =>
	joinBytes([
		...[table.positions.length - 1, table.size, table.flags, ...table.positions].map(u32),
		table.rest,
	]);
/** Read `count` length-prefixed field blocks; `end` is where they stop. */
export function readBlocks(
	data: Uint8Array,
	count: number,
	budget?: FieldBudget,
): { blocks: PubField[][]; end: number } {
	const blocks: PubField[][] = [];
	let at = 0;
	for (let i = 0; i < count; i++) {
		const block = parseBlock(data, at, budget);
		blocks.push(block.fields);
		at = block.end;
	}
	return { blocks, end: at };
}

const ascii = (bytes: Uint8Array, at: number, length: number): string =>
	String.fromCharCode(...bytes.subarray(at, at + length));

function readChunks(bytes: Uint8Array): QuillChunk[] {
	const view = viewOf(bytes);
	const chunks: QuillChunk[] = [];
	const visited = new Set<number>();
	for (let at = FIRST_DIRECTORY; at !== 0xffffffff; at = view.getUint32(at + 4, true)) {
		if (visited.has(at) || at + 8 > bytes.length) throw new PubFormatError('Invalid Quill directory');
		visited.add(at);
		const count = view.getUint16(at + 2, true);
		if (at + 8 + count * ENTRY_SIZE > bytes.length || chunks.length + count > MAX_CHUNKS)
			throw new PubFormatError('Quill directory exceeds its stream');
		for (let i = 0; i < count; i++) {
			const entry = at + 8 + i * ENTRY_SIZE;
			const start = view.getUint32(entry + 16, true);
			const length = view.getUint32(entry + 20, true);
			if (view.getUint16(entry, true) !== ENTRY_SIZE || start > bytes.length || length > bytes.length - start)
				throw new PubFormatError('Invalid Quill directory entry');
			chunks.push({
				name: ascii(bytes, entry + 2, 4).trimEnd(),
				index: view.getUint16(entry + 6, true),
				tag: view.getUint32(entry + 8, true),
				format: ascii(bytes, entry + 12, 4).trimEnd(),
				data: bytes.subarray(start, start + length),
			});
		}
	}
	if (chunks.length !== view.getUint16(0x0c, true)) throw new PubFormatError('Quill chunk count does not match');
	return chunks;
}

function readRuns(chunks: readonly QuillChunk[], name: string, length: number, budget?: FieldBudget): QuillRun[] {
	const runs: QuillRun[] = [];
	let previous = 0;
	for (const { data } of chunks.filter((chunk) => chunk.name === name).sort((a, b) => a.index - b.index)) {
		if (data.length !== PAGE) throw new PubFormatError('Invalid Quill formatting page');
		const view = viewOf(data);
		const count = view.getUint16(0, true);
		if (8 + count * 6 > PAGE) throw new PubFormatError('Quill formatting page exceeds its size');
		for (let i = 0; i < count; i++) {
			const position = view.getUint32(8 + 4 * i, true);
			const end = (position - PAGE) / 2;
			const at = view.getUint16(8 + 4 * count + 2 * i, true);
			if (!Number.isInteger(end) || end <= previous || end > length)
				throw new PubFormatError('Invalid Quill formatting position');
			let fields: PubField[] = [];
			if (at) {
				if (at + 2 > PAGE) throw new PubFormatError('Invalid Quill formatting offset');
				const size = view.getUint16(at, true);
				if (size < 2 || at + size > PAGE) throw new PubFormatError('Invalid Quill formatting size');
				fields = parseRunFields(data.subarray(at + 2, at + size), budget);
			}
			runs.push({ end, fields });
			previous = end;
		}
	}
	if (previous !== length) throw new PubFormatError('Quill formatting does not cover the text');
	return runs;
}
const parseRunFields = (bytes: Uint8Array, budget?: FieldBudget): PubField[] => {
	const block = joinBytes([u32(bytes.length + 4), bytes]);
	return parseBlock(block, 0, budget).fields;
};

export function parseQuill(bytes: Uint8Array, budget?: FieldBudget): PubQuill {
	if (bytes.length < PAGE || ascii(bytes, 0, 8) !== SIGNATURE) throw new PubFormatError('Not a Quill stream');
	const chunks = readChunks(bytes);
	const only = (name: string): QuillChunk | undefined => {
		const found = chunks.filter((chunk) => chunk.name === name);
		if (found.length > 1) throw new PubFormatError(`Duplicate Quill chunk ${name}`);
		return found[0];
	};
	const text = utf16Of(only('TEXT')?.data ?? new Uint8Array());
	const ids = viewOf(only('SYID')?.data ?? new Uint8Array(8));
	const count = ids.byteLength < 8 ? 0 : ids.getUint32(4, true);
	if (ids.byteLength !== 8 + 4 * count) throw new PubFormatError('Invalid Quill story list');
	const stories: QuillStory[] = [];
	const table = only('STRS');
	if (table) {
		const { positions, rest } = readTable(table.data);
		if (positions.length - 1 !== count) throw new PubFormatError('Quill story lists disagree');
		const { blocks } = readBlocks(rest, count, budget);
		let start = 0;
		for (let i = 0; i < count; i++) {
			const end = start + positions[i]!;
			stories.push({ id: ids.getUint32(8 + 4 * i, true), start, end, fields: blocks[i]! });
			start = end;
		}
		if (start !== text.length) throw new PubFormatError('Quill stories do not cover the text');
	} else if (count || text.length) throw new PubFormatError('Quill story table is missing');
	return {
		head: bytes.subarray(0, FIRST_DIRECTORY),
		chunks,
		text,
		stories,
		lastStoryId: ids.byteLength < 4 ? 0 : ids.getUint32(0, true),
		paragraphs: readRuns(chunks, 'FDPP', text.length, budget),
		characters: readRuns(chunks, 'FDPC', text.length, budget),
	};
}

/** Pack runs into pages, sharing equal property sets within a page. */
function writeRuns(runs: readonly QuillRun[]): { pages: Uint8Array[]; ends: number[] } {
	const pages: Uint8Array[] = [];
	const ends: number[] = [];
	let first = 0;
	while (first < runs.length) {
		const page = new Uint8Array(PAGE);
		const view = viewOf(page);
		const offsets: number[] = [];
		const stored: { at: number; bytes: Uint8Array }[] = [];
		let low = PAGE;
		let next = first;
		for (; next < runs.length; next++) {
			const block = encodeBlock(runs[next]!.fields).subarray(4);
			const room = 8 + (offsets.length + 1) * 6;
			let at = 0;
			if (block.length) {
				const same = stored.find((item) => sameBytes(item.bytes, block));
				at = same?.at ?? (low - block.length - 2) & ~1;
				if (Math.min(low, at) < room) break;
				if (!same) {
					low = at;
					stored.push({ at, bytes: block });
					view.setUint16(at, block.length + 2, true);
					page.set(block, at + 2);
				}
			} else if (low < room) break;
			offsets.push(at);
		}
		if (next === first) throw new PubFormatError('Text formatting does not fit a Quill page');
		const count = offsets.length;
		view.setUint16(0, count, true);
		view.setUint16(2, 1, true);
		view.setUint32(4, first ? PAGE + 2 * runs[first - 1]!.end : 0, true);
		offsets.forEach((at, i) => {
			view.setUint32(8 + 4 * i, PAGE + 2 * runs[first + i]!.end, true);
			view.setUint16(8 + 4 * count + 2 * i, at, true);
		});
		pages.push(page);
		ends.push(PAGE + 2 * runs[next - 1]!.end);
		first = next;
	}
	return { pages, ends };
}

const utf16Bytes = (text: string): Uint8Array => {
	const out = new Uint8Array(text.length * 2);
	const view = viewOf(out);
	for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
	return out;
};

/** The order Publisher writes chunks in; unknown ones keep their place. */
const ORDER = ['TEXT', 'STSH', 'FDPP', 'FDPC', 'SYID', 'SGP', 'INK', 'BTEP', 'BTEC', 'FONT', 'EOBJ', 'TCD', 'TOKN', 'STRS', 'MCLD', 'PL'];

const EMPTY_LIST = 20;
/**
 * A field table ends with a list of strings. When the list is empty, the size of the
 * chunk leaves it out, but Publisher still reads it: it has to be there.
 */
function uncounted({ name, data }: QuillChunk): number {
	if (name !== 'TOKN') return 0;
	const { positions, rest } = readTable(data);
	const first = readBlocks(rest, positions.length - 1);
	const second = readBlocks(rest.subarray(first.end), positions.length - 1);
	return first.end + second.end === rest.length ? EMPTY_LIST : 0;
}
export function encodeQuill(quill: PubQuill): Uint8Array {
	const chunk = (name: string, format: string, data: Uint8Array, index = 0): QuillChunk => ({ name, index, tag: 1, format, data });
	const rebuilt = new Set(['TEXT', 'SYID', 'STRS', 'FDPP', 'FDPC', 'BTEP', 'BTEC']);
	const list = quill.chunks.filter((item) => !rebuilt.has(item.name));
	const paragraphs = writeRuns(quill.paragraphs);
	const characters = writeRuns(quill.characters);
	const pageTable = (ends: readonly number[]): Uint8Array =>
		joinBytes([ends.length, 4, 0, 0, ...ends, ...ends.map(() => 0)].map(u32));
	const { stories } = quill;
	const added: QuillChunk[] = [
		chunk('SYID', 'SYID', joinBytes([quill.lastStoryId, stories.length, ...stories.map((story) => story.id)].map(u32))),
	];
	if (stories.length)
		added.push(
			chunk('TEXT', 'TEXT', utf16Bytes(quill.text)),
			...paragraphs.pages.map((page, i) => chunk('FDPP', 'FDPP', page, i)),
			...characters.pages.map((page, i) => chunk('FDPC', 'FDPC', page, i)),
			chunk('BTEP', 'PLC', pageTable(paragraphs.ends)),
			chunk('BTEC', 'PLC', pageTable(characters.ends)),
			chunk(
				'STRS',
				'PLC',
				joinBytes([
					...[stories.length, 8, 0xff, ...stories.map((story) => story.end - story.start), 0].map(u32),
					...stories.map((story) => encodeBlock(story.fields)),
				]),
			),
		);
	for (const item of added) {
		// Each goes behind the last chunk that Publisher writes before it.
		const rank = ORDER.indexOf(item.name);
		let at = 0;
		list.forEach((other, i) => {
			const place = ORDER.indexOf(other.name);
			if (place >= 0 && (place < rank || (place === rank && other.index < item.index))) at = i + 1;
		});
		list.splice(at, 0, item);
	}
	const aligned = (value: number): number => Math.ceil(value / PAGE) * PAGE;
	let at = PAGE;
	const starts = list.map((item) => {
		if (item.name === 'FDPP' || item.name === 'FDPC') at = aligned(at);
		const start = at;
		at += item.data.length + uncounted(item);
		return start;
	});
	const directories = 1 + Math.max(0, Math.ceil((list.length - FIRST_ENTRIES) / DIRECTORY_ENTRIES));
	const extra = aligned(at);
	const total = extra + (directories - 1) * PAGE;
	const out = new Uint8Array(total);
	const view = viewOf(out);
	out.set(quill.head);
	view.setUint16(0x0c, list.length, true);
	view.setUint16(0x10, directories * PAGE, true);
	view.setUint32(0x14, total, true);
	list.forEach((item, i) => {
		const directory = i < FIRST_ENTRIES ? 0 : 1 + Math.floor((i - FIRST_ENTRIES) / DIRECTORY_ENTRIES);
		const first = directory && FIRST_ENTRIES + (directory - 1) * DIRECTORY_ENTRIES;
		const base = directory ? extra + (directory - 1) * PAGE : FIRST_DIRECTORY;
		const entry = base + 8 + (i - first) * ENTRY_SIZE;
		if (i === first) {
			view.setUint16(base, PAGE - 8, true);
			view.setUint16(base + 2, Math.min(directory ? DIRECTORY_ENTRIES : FIRST_ENTRIES, list.length - i), true);
			view.setUint32(base + 4, directory + 1 < directories ? extra + directory * PAGE : 0xffffffff, true);
		}
		view.setUint16(entry, ENTRY_SIZE, true);
		[item.name.padEnd(4), item.format.padEnd(4)].forEach((name, k) => {
			for (let c = 0; c < 4; c++) out[entry + 2 + k * 10 + c] = name.charCodeAt(c);
		});
		view.setUint16(entry + 6, item.index, true);
		view.setUint32(entry + 8, item.tag, true);
		view.setUint32(entry + 16, starts[i]!, true);
		view.setUint32(entry + 20, item.data.length, true);
		out.set(item.data, starts[i]);
		if (item.name === 'BTEP' || item.name === 'BTEC') {
			const pages = list.flatMap((page, k) => (page.name === (item.name === 'BTEP' ? 'FDPP' : 'FDPC') ? [starts[k]!] : []));
			pages.forEach((start, k) => view.setUint32(starts[i]! + 12 + 4 * (pages.length + 1 + k), start, true));
		}
	});
	return out;
}
export const chunkOf = (quill: PubQuill, name: string, index?: number): QuillChunk | undefined =>
	quill.chunks.find((chunk) => chunk.name === name && (index === undefined || chunk.index === index));
/** Replace, add or remove (undefined data) a chunk that is not rebuilt. */
export function withChunk(quill: PubQuill, name: string, index: number, data: Uint8Array | undefined, format = 'PLC'): PubQuill {
	const at = quill.chunks.findIndex((chunk) => chunk.name === name && chunk.index === index);
	const chunks = [...quill.chunks];
	if (at >= 0) chunks.splice(at, 1, ...(data ? [{ ...chunks[at]!, data }] : []));
	else if (data) {
		const rank = ORDER.indexOf(name);
		let place = 0;
		chunks.forEach((other, i) => {
			const order = ORDER.indexOf(other.name);
			if (order >= 0 && (order < rank || (order === rank && other.index < index))) place = i + 1;
		});
		chunks.splice(place, 0, { name, index, tag: 1, format, data });
	}
	return { ...quill, chunks };
}
