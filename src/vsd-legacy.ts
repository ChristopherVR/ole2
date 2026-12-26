/** Turns the drawing stream of Visio 2 to 5 or 2000 (versions 2 to 6) into an equal stream of
 * version 11, so that one reader serves all of them. Nothing is ever written back.
 *
 * Layout facts were read from sample drawings and checked against metafile
 * renderings that are published beside them. Both versions store text in a code page. Version 6
 * lacks some fields and the padding after chunks. Version 5 has 16-byte pointers, 12-byte chunk
 * headers, 16-bit ids, and keeps the records of a list inside the list, followed by a directory
 * of `{type, offset}` pairs in reverse order, their count, and the end of the last record.
 * Versions 3 and 4 have the layout of version 5. In version 2 there is no compound file around the
 * stream, nothing is compressed, and what later versions keep in one stream of chunks is a table of
 * blocks. */
import { decodeCodePageText } from './ole-property-codec.js';
import { readVsdRecordCells, vsdCellLayout } from './vsd-cells.js';
import { growVsdRecord } from './vsd-legacy-records.js';
import { widenVsdFormula } from './vsd-legacy-formula.js';
import { readVsd5Strings, VSD_WINDOW_LENGTH, widenVsd5Names, widenVsd5Record, widenVsd5Window } from './vsd-legacy-v5.js';
import { VSD_CHUNK_HEADER, vsdTrailerLength } from './vsd-chunks.js';
import { decodeVsdBlock } from './vsd-compression.js';
import { isVsdTable, VSD_MAX_BYTES, VsdError } from './vsd-reader.js';

export type VsdLegacyVersion = 2 | 3 | 4 | 5 | 6;

const HEADER = 54;
/** The pointer in the header is shorter before version 6. */
const OLD_HEADER = 52;
const TRAILER = 36;
const POINTER = 18;
const MAX_RECORDS = 100_000;
const MAX_DEPTH = 64;
const NONE = 0xffffffff;
/** From here on a number of a row says that there is none. */
export const NO_ROW = 0xfffffff0;

const ROOT = 0x14;
const COLORS = 0x16;
const FONTS = 0x18;
const FONT = 0x19;
const STRING = 0x33;
const STRINGS = 0x32;
const STRING_FORMAT = 0x45;
const NAMES = 0xc9;
/** The names of pages, masters and styles before version 4, without their number in front. */
const OLD_NAMES = 0x34;
/** Actions and controls; their sections in references. */
const ACTION_SECTION = 0xf0;
const CONTROL_SECTION = 9;
const NAMED_LISTS = new Map([
	[0x6e, ACTION_SECTION],
	[0x70, CONTROL_SECTION],
]);
/** The one hyperlink that a shape of version 5 can have stands among its settings. Later versions
 * have a list of named ones. */
const HYPERLINK5 = 0xb8;
const HYPERLINK = 0xc4;
const HYPERLINKS = 0x73;
const HYPERLINK_SECTION = 0xf4;
/** Flag of a name that Visio made up. */
const UNNAMED = 0x11;
const MAX_NAMED_ROWS = 10_000;
const FONT_BLOCK = 0xd7;
const WINDOWS = 0x29;
const WINDOW = 0x2a;
const STENCIL_WINDOW = 0x1d;
/** What add-ons are called for: a number, an event and an action, then two texts. */
const EVENTS = 0x2e;
const EVENT = 0x2f;
const EVENT_HEAD = 8;
const WINDOWS_HEAD = 20;
/** Headers and footers of printed sheets: their six texts, then margins and font. */
const HEADINGS = 0xcb;
const HEADING_TEXTS = 0xcc;
const HEADING_LOOK = 0xcd;
const HEADING_LOOK_LENGTH = 180;
/** The name of the font. A name of the same length stands in front, which all samples leave empty. */
const HEADING_FACE = 136;
const FACE_LENGTH = 32;
/** Prompt and keywords of a master. */
const MASTER_TEXTS = 0x0a;
/** A master of versions 3 and 4 can be a table without saying so in its format. */
const MASTER = 0x1e;
const TABLE_FORMAT = 0x50;
/** Text that a field shows. */
const SHOWN_TEXT = 0x2d;
const FIELD_RECORD = 0xa1;
const PAGE = 0x15;
const PAGE_SHEET = 0x46;
const STYLE_SHEET = 0x4a;
const STYLES = 0x1a;
const TEXT = 0x0e;
/** The texts Data1, Data2 and Data3 of a shape; two bytes stand in front of them. */
const DATA_FIELDS = new Set([0x10, 0x11, 0x12]);
const SHAPE_ID = 0x83;
const CHARACTER = 0x94;
const PARAGRAPH = 0x95;
const SHAPES = new Set([0x47, 0x48, 0x4d, 0x4e]);
const SHEETS = new Set([...SHAPES, PAGE_SHEET, STYLE_SHEET]);
/** Lists that hold their records in version 5. */
const PACKED = new Set([0x64, 0x65, 0x66, 0x68, 0x69, 0x6a, 0x6b, 0x6c, 0x6e, 0x6f, 0x70, 0x71]);
const LISTS = new Set([0x71, 0x70, 0x6b, 0x6a, 0x69, 0x66, 0x65, 0x2c]);
const PROPERTIES = 0x68;
const OBJECT = 0x0d;
/** Header of an object whose pieces follow it in the same stream. */
const OBJECT_LENGTH = 20;
/** Lists that a shape can keep as tables of blocks. */
const BLOCK_LISTS = new Set([OBJECT, 0x2c, ...Array.from({ length: 0x76 - 0x64 + 1 }, (_, i) => 0x64 + i)]);
const LIST_MARKER = 0x54;
const STREAMS = new Set([8, 12, 13]);
const STREAM_FORMAT = 0xd0;
const WITHOUT_TRAILER = new Set([0x1f, NAMES, 0x2d, 0xd1]);
/** Offsets of the first pointer in version 5; the word before it counts them. */
const TABLES: Readonly<Record<number, number>> = { [ROOT]: 0x84, 0x1d: 0x20, [MASTER]: 0x38, 0x0d: 0x14 };
/** Pages, styles and fonts, which are streams of chunks from version 3 on and tables in version 2. */
const OLD_TABLES: Readonly<Record<number, number>> = { [PAGE]: 0x44, [STYLES]: 0x14, [FONTS]: 0x30 };
/** The same for a shape or sheet whose parts are blocks of their own. */
const SHEET_TABLE = 0x20;

/** Where records hold colours: a line, a fill, a text block, characters and a layer. A colour is
 * an index into the colour table, and version 11 keeps its red, green and blue as well. */
const COLOR_FIELDS: Readonly<Record<number, readonly number[]>> = {
	0x85: [9],
	0x86: [0, 5, 11, 16],
	0x87: [37],
	[CHARACTER]: [6],
	0xa8: [8],
};
const TEXT_BLOCK = 0x87;

/** Size, kind and cell in front of a formula. */
const BLOCK_HEAD = 6;
const FIELD = 0x1e;
const FIELD_CHARACTER = '\ufffc';

/** Code pages of the character sets of fonts. */
const CODE_PAGES = new Map([
	[0, 1252],
	[128, 932],
	[129, 949],
	[134, 936],
	[136, 950],
	[161, 1253],
	[162, 1254],
	[163, 1258],
	[177, 1255],
	[178, 1256],
	[186, 1257],
	[204, 1251],
	[222, 874],
	[238, 1250],
]);

/** Called with every block that is read, and its content before the conversion. */
export type VsdLegacyNote = (block: { type: number; format: number; offset: number; length: number; data: Uint8Array }) => void;

interface LegacyRecord {
	readonly type: number;
	readonly id: number;
	readonly level: number;
	readonly marker: number;
	readonly list: number;
	/** The data, along with the trailer of a list. */
	data: Uint8Array;
	/** Bytes at the end of the data that the header does not count. */
	readonly trailer: number;
}

interface Pointer {
	readonly type: number;
	readonly offset: number;
	readonly length: number;
	readonly format: number;
}

function dataView(bytes: Uint8Array): DataView {
	return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

function concat(parts: readonly Uint8Array[]): Uint8Array {
	const result = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) {
		result.set(part, at);
		at += part.length;
	}
	return result;
}

function utf16(text: string): Uint8Array {
	const result = new Uint8Array(text.length * 2);
	const view = dataView(result);
	for (let i = 0; i < text.length; i++) view.setUint16(i * 2, text.charCodeAt(i), true);
	return result;
}

/** Whether a field of version 6 has a formula of its own for its format, which is cell 2. */
function hasFormatFormula(data: Uint8Array): boolean {
	const view = dataView(data);
	for (let at = 36; at + BLOCK_HEAD <= data.length; ) {
		if (data[at + 4] === 2 && data[at + 5] === 2) return true;
		const length = view.getUint32(at, true);
		if (length < BLOCK_HEAD) return false;
		at += length;
	}
	return false;
}

function beforeZero(bytes: Uint8Array): Uint8Array {
	const end = bytes.indexOf(0);
	return end < 0 ? bytes : bytes.subarray(0, end);
}

/** Records and directories start at a multiple of four; their offsets leave the padding out. */
const align = (offset: number): number => (offset + 3) & ~3;
const wide = (id: number): number => (id === 0xffff ? NONE : id);

/** Start of a pointer table: where it is, then the numbers of ordered and of all entries. */
function tableHead(count: number, ordered = 0): Uint8Array {
	const head = new Uint8Array(20);
	const view = dataView(head);
	view.setUint32(0, 12, true);
	view.setUint32(8, ordered, true);
	view.setUint32(12, count, true);
	return head;
}

/** Whether a block holds chunks. */
const isStream = (format: number): boolean => STREAMS.has((format >>> 4) & 15);

/** Whether the size of a master is that of a table with the number of pointers it names. */
function holdsPointers5(bytes: Uint8Array): boolean {
	const start = TABLES[MASTER]!;
	return bytes.length > start && dataView(bytes).getUint16(start - 2, true) * 16 === bytes.length - start;
}

/** Place of the pointers of a table in version 6, and how many there are. */
function tableOf(bytes: Uint8Array): { table: number; count: number } {
	if (bytes.length < 4) throw new VsdError('record-bounds');
	const view = dataView(bytes);
	const table = view.getUint32(0, true) - 4;
	if (table < 0 || table + 12 > bytes.length) throw new VsdError('record-bounds');
	const count = view.getInt32(table + 4, true);
	if (count < 0 || count > (bytes.length - table - 12) / POINTER) throw new VsdError('pointer-count');
	return { table, count };
}

class Converter {
	readonly #parts: Uint8Array[] = [];
	readonly #fonts = new Map<number, number>();
	readonly #active = new Set<number>();
	readonly #codePage: number;
	/** Red, green, blue and an unused byte for each colour. */
	#colors: Uint8Array = new Uint8Array(0);
	#size = HEADER;
	#budget: number;
	/** Texts in the string table, and names of rows to add to them. */
	#strings = 0;
	#rowNames = 0;
	#records = 0;

	constructor(
		readonly stream: Uint8Array,
		/** 5 stands for the versions before it as well. */
		readonly version: 5 | 6,
		codePage: number | undefined,
		readonly note?: VsdLegacyNote,
		/** Versions 2 and 3, whose names have a block type of their own. */
		readonly oldNames = false,
	) {
		this.#codePage = codePage ?? 1252;
		this.#budget = VSD_MAX_BYTES;
	}

	convert(): Uint8Array {
		const head = new Uint8Array(HEADER);
		head.set(this.stream.subarray(0, TRAILER));
		const pointer = this.#pointer(this.stream, TRAILER);
		if (pointer.type !== ROOT) throw new VsdError('trailer-type');
		head.set(this.#block(pointer, 0), TRAILER);
		const view = dataView(head);
		view.setUint32(26, 11, true);
		view.setUint32(28, this.#size, true);
		return concat([head, ...this.#parts]);
	}

	#pointer(bytes: Uint8Array, at: number): Pointer {
		const legacy = this.version === 5;
		if (at + (legacy ? 16 : POINTER) > bytes.length) throw new VsdError('record-bounds');
		const view = dataView(bytes);
		return {
			type: legacy ? view.getUint16(at, true) : view.getUint32(at, true),
			offset: view.getUint32(at + 8, true),
			length: view.getUint32(at + 12, true),
			// Versions 2 to 4 keep something else in the upper byte.
			format: view.getUint16(legacy ? at + 2 : at + 16, true) & (legacy ? 0xff : 0xffff),
		};
	}

	/** Store an uncompressed block and return the pointer to it. */
	#store(type: number, format: number, bytes: Uint8Array): Uint8Array {
		const result = new Uint8Array(POINTER);
		const view = dataView(result);
		view.setUint32(0, type, true);
		view.setUint32(8, this.#size, true);
		view.setUint32(12, bytes.length, true);
		view.setUint16(16, format & ~2, true);
		this.#size += bytes.length;
		if (this.#size > VSD_MAX_BYTES) throw new VsdError('decoded-budget');
		this.#parts.push(bytes);
		return result;
	}

	/** Decode a block and hand it to `use`, which may follow its pointers. */
	#open<T>({ type, offset, length, format }: Pointer, depth: number, use: (bytes: Uint8Array) => T): T {
		if (depth > MAX_DEPTH || ++this.#records > MAX_RECORDS) throw new VsdError('traversal-limit');
		const size = dataView(this.stream).getUint32(28, true);
		if (offset < (this.version === 5 ? OLD_HEADER : HEADER) || offset > size || length > size - offset) {
			throw new VsdError('pointer-bounds');
		}
		if (this.#active.has(offset)) throw new VsdError('pointer-cycle');
		this.#active.add(offset);
		const source = this.stream.subarray(offset, offset + length);
		const compressed = !!(format & 2);
		let bytes = compressed ? decodeVsdBlock(source, this.#budget) : new Uint8Array(source);
		this.#budget -= bytes.length;
		if (this.#budget < 0) throw new VsdError('decoded-budget');
		// Only plain blocks and tables start with their decoded size.
		if (compressed && !isStream(format)) bytes = bytes.subarray(4);
		this.note?.({ type, format, offset, length, data: bytes });
		try {
			return use(bytes);
		} finally {
			this.#active.delete(offset);
		}
	}

	/** Copy a block and what it points to, children first; returns the new pointer. */
	#block(pointer: Pointer, depth: number): Uint8Array {
		const { type, length, format } = pointer;
		if (!type || !length) return new Uint8Array(POINTER);
		return this.#open(pointer, depth, (bytes) => {
			if (isStream(format)) {
				const records = this.version === 5 ? this.#records5(bytes) : this.#records6(bytes);
				if (type === FONTS) return this.#storeFonts(records);
				return this.#store(type, format, this.#chunks(records, type));
			}
			if (this.version === 5 && OLD_TABLES[type] !== undefined) return this.#oldTable(type, format, bytes, depth);
			if (this.oldNames && type === OLD_NAMES) return this.#store(NAMES, format, this.#oldNames(bytes));
			if (type === COLORS) {
				this.#colors = bytes.subarray(4, 4 + (bytes[2] ?? 0) * 4);
				return this.#store(type, 0x40, bytes);
			}
			if (SHAPES.has(type) || type === PAGE_SHEET) {
				const records = this.#sheetBlocks(type, NONE, bytes, 0, depth);
				return this.#store(type, STREAM_FORMAT | (format & 15), this.#chunks(records, type));
			}
			if (type === STRINGS && this.version === 5) return this.#strings5(bytes);
			if (this.version === 5 && (type === WINDOWS || type === EVENTS)) return this.#parts5(type, bytes);
			if (this.version === 5 && type === HEADINGS) return this.#headings5(bytes);
			if (this.version === 5 && type === MASTER && holdsPointers5(bytes)) return this.#table(type, TABLE_FORMAT | (format & 15), bytes, depth);
			// A few blocks of this mode are tables from version 6 on and hold their parts before.
			if (this.version === 5 && type !== ROOT && !((format >>> 4) & 15)) return this.#store(type, 0x40 | (format & 15), this.#plain(type, bytes));
			if (isVsdTable(type, format)) return this.#table(type, format, bytes, depth);
			return this.#store(type, format, this.#plain(type, bytes));
		});
	}

	/** What later versions keep in one stream. The parts of its shapes and styles are blocks as well. */
	#oldTable(type: number, format: number, bytes: Uint8Array, depth: number): Uint8Array {
		const { head, pointers } = this.#pointers5(bytes, OLD_TABLES[type]!);
		const children = this.#members(pointers, 0, depth);
		if (type === FONTS) return this.#storeFonts(children);
		const data = type === PAGE ? this.#data5(PAGE, head) : head;
		const records = [{ type, id: NONE, level: 0, marker: 0x50, list: 0, data, trailer: 0 }, ...children];
		return this.#store(type, STREAM_FORMAT | (format & 15), this.#chunks(records, type));
	}

	#oldNames(bytes: Uint8Array): Uint8Array {
		const count = new Uint8Array(2);
		dataView(count).setUint16(0, bytes.length >>> 2, true);
		return widenVsd5Names(concat([count, bytes]), UNNAMED);
	}

	/** The records of a shape or a list that is kept as a table of blocks, as pictures of masters
	 * are. They are the same records that a stream of chunks has. */
	#sheetBlocks(type: number, id: number, bytes: Uint8Array, level: number, depth: number): LegacyRecord[] {
		const { head, pointers } = this.version === 5 ? this.#sheetTable5(type, bytes) : this.#sheetTable6(bytes);
		const record: LegacyRecord = this.version === 5
			? { type, id, level, marker: 0x50, list: 0, data: head, trailer: 0 }
			: { type, id, level, marker: level ? LIST_MARKER : 0, list: Math.max(pointers.length, 1), data: head, trailer: 8 };
		const children = this.#members(pointers, level, depth);
		if (this.version === 5 && type === OBJECT) return [this.#object5(id, level, bytes, children.length), ...children];
		if (this.version === 5 && !SHEETS.has(type)) return [this.#list(type, id, level, children.filter((child) => child.level === level + 1)), ...children];
		return [record, ...children];
	}

	/** Records of the blocks that a table points to. */
	#members(pointers: readonly Pointer[], level: number, depth: number): LegacyRecord[] {
		return pointers.flatMap((pointer, index) => {
			if (!pointer.type || !pointer.length) return [];
			if (isStream(pointer.format)) throw new VsdError('unsupported-sheet-block');
			return this.#open(pointer, depth + 1, (data) => {
				const kind = pointer.type;
				if (this.version === 5 && PACKED.has(kind)) {
					const rows = this.#unpack(data, level + 2);
					return [this.#list(kind, index, level + 1, rows), ...rows];
				}
				if (this.oldNames && kind === OLD_NAMES) return [{ type: NAMES, id: index, level: level + 1, marker: 0x50, list: 0, data: this.#oldNames(data), trailer: 0 }];
				if (BLOCK_LISTS.has(kind) || SHEETS.has(kind)) return this.#sheetBlocks(kind, index, data, level + 1, depth + 1);
				const row = this.version === 5 ? this.#data5(kind, data) : data;
				return [{ type: kind, id: index, level: level + 1, marker: 0x50, list: 0, data: row, trailer: 0 }];
			});
		});
	}

	/** Head and order of a table in version 6; a list in a stream of chunks starts with the same bytes. */
	#sheetTable6(bytes: Uint8Array): { head: Uint8Array; pointers: Pointer[] } {
		const { table, count } = tableOf(bytes);
		const ids = table + 12 + count * POINTER;
		const ordered = dataView(bytes).getUint32(table, true);
		if (ordered > (bytes.length - ids) / 4) throw new VsdError('pointer-order');
		const head = concat([bytes.subarray(0, table + 12), bytes.subarray(ids, ids + ordered * 4)]);
		dataView(head).setUint32(4, ordered * 4, true);
		return { head, pointers: Array.from({ length: count }, (_, i) => this.#pointer(bytes, table + 12 + i * POINTER)) };
	}

	#sheetTable5(type: number, bytes: Uint8Array): { head: Uint8Array; pointers: Pointer[] } {
		const sheet = SHEETS.has(type);
		const { head, pointers } = this.#pointers5(bytes, sheet ? SHEET_TABLE : (TABLES[type] ?? 12));
		return { head: sheet ? this.#data5(type, head) : new Uint8Array(0), pointers };
	}

	/** What stands in front of the pointers of a table, and the pointers. */
	#pointers5(bytes: Uint8Array, start: number): { head: Uint8Array; pointers: Pointer[] } {
		if (start > bytes.length) throw new VsdError('record-bounds');
		const count = dataView(bytes).getUint16(start - 2, true);
		if (count > (bytes.length - start) / 16) throw new VsdError('pointer-count');
		return { head: bytes.subarray(0, start), pointers: Array.from({ length: count }, (_, i) => this.#pointer(bytes, start + i * 16)) };
	}

	/** Header of an embedded object: its size and the number of its pieces. */
	#object5(id: number, level: number, bytes: Uint8Array, count: number): LegacyRecord {
		const data = new Uint8Array(40);
		const view = dataView(data);
		[28, 0, dataView(bytes).getUint32(0, true), count].forEach((value, i) => view.setUint32(i * 4, value, true));
		view.setUint32(28, count, true);
		return { type: OBJECT, id, level, marker: LIST_MARKER, list: count, data, trailer: 12 };
	}

	/** Version 5 keeps all texts in one block, where later versions have a table of blocks. */
	#strings5(bytes: Uint8Array): Uint8Array {
		const pointers = readVsd5Strings(bytes).map(({ uses, text }) => {
			if (++this.#records > MAX_RECORDS) throw new VsdError('record-count');
			const head = new Uint8Array(4);
			dataView(head).setUint32(0, uses, true);
			return this.#store(
				STRING,
				STRING_FORMAT,
				concat([head, utf16(`${this.#decode(text, this.#codePage)}\0`)]),
			);
		});
		const added = Array.from({ length: this.#rowNames }, (_, i) =>
			this.#store(STRING, STRING_FORMAT, concat([Uint8Array.of(1, 0, 0, 0), utf16(`Row_${i + 1}\0`)])),
		);
		const table = concat([tableHead(pointers.length + added.length), ...pointers, ...added]);
		return this.#store(STRINGS, 0x50, table);
	}

	/** Windows or events, which version 5 keeps in one block with a directory of them. */
	#parts5(type: number, bytes: Uint8Array): Uint8Array {
		const start = type === WINDOWS ? WINDOWS_HEAD : 4;
		// Without a directory there is nothing in it.
		const parts = bytes.length < start + 8 ? [] : this.#unpack(bytes, 0);
		const kind = type === WINDOWS ? WINDOW : EVENT;
		if (parts.some((part) => part.type !== kind)) throw new VsdError('list-bounds');
		const pointers = parts.map(({ data }) => this.#store(kind, STRING_FORMAT, this.#plain(kind, type === WINDOWS ? widenVsd5Window(data) : data)));
		// The size of the program's window comes first.
		return this.#storeParts(type, pointers, type === WINDOWS ? bytes.subarray(0, 4) : new Uint8Array(0));
	}

	#storeParts(type: number, pointers: readonly Uint8Array[], first: Uint8Array): Uint8Array {
		const head = new Uint8Array(40);
		const view = dataView(head);
		view.setUint32(0, 32, true);
		head.set(first, 8);
		view.setUint32(28, pointers.length, true);
		view.setUint32(32, pointers.length, true);
		const order = new Uint8Array(new Uint32Array(pointers.map((_, i) => i)).buffer);
		return this.#store(type, 0x50, concat([head, ...pointers, order]));
	}

	/** Records of a block; none if it is no list. */
	#partsOf(bytes: Uint8Array): LegacyRecord[] {
		try {
			return this.#unpack(bytes, 0);
		} catch (error) {
			if (!(error instanceof VsdError)) throw error;
			return [];
		}
	}

	/** Headers and footers, as later versions keep them if their form is the known one. */
	#headings5(bytes: Uint8Array): Uint8Array {
		const [texts, look, ...rest] = this.#partsOf(bytes);
		const known = texts?.type === HEADING_TEXTS && look?.type === HEADING_LOOK && look.data.length === HEADING_LOOK_LENGTH && !rest.length;
		if (!known || look.data.subarray(0, FACE_LENGTH).some(Boolean)) return this.#store(HEADINGS, 0x40, bytes);
		const wide = (text: Uint8Array): Uint8Array => utf16(this.#decode(text, this.#codePage));
		const face = new Uint8Array(FACE_LENGTH * 2);
		face.set(wide(beforeZero(look.data.subarray(HEADING_FACE, HEADING_FACE + FACE_LENGTH))).subarray(0, face.length - 2));
		const settings = concat([
			new Uint8Array(FACE_LENGTH),
			look.data.subarray(0, HEADING_FACE),
			face,
			look.data.subarray(HEADING_FACE + FACE_LENGTH),
		]);
		return this.#storeParts(HEADINGS, [
			this.#store(HEADING_TEXTS, STRING_FORMAT, concat([texts.data.subarray(0, 2), wide(texts.data.subarray(2))])),
			this.#store(HEADING_LOOK, STRING_FORMAT, settings),
		], new Uint8Array(0));
	}

	#plain(type: number, bytes: Uint8Array): Uint8Array {
		if (type === EVENT && bytes.length >= EVENT_HEAD) {
			const name = beforeZero(bytes.subarray(EVENT_HEAD));
			const rest = beforeZero(bytes.subarray(EVENT_HEAD + name.length + 1));
			return concat([bytes.subarray(0, EVENT_HEAD), ...[name, rest].flatMap((text) => [utf16(this.#decode(text, this.#codePage)), new Uint8Array(2)])]);
		}
		if (type === WINDOW && bytes.length >= VSD_WINDOW_LENGTH && bytes[2] === STENCIL_WINDOW) {
			const path = utf16(this.#decode(beforeZero(bytes.subarray(VSD_WINDOW_LENGTH)), this.#codePage));
			return concat([bytes.subarray(0, VSD_WINDOW_LENGTH), path, new Uint8Array(2)]);
		}
		if (type === STRING && this.version === 6) {
			return concat([
				bytes.subarray(0, 4),
				utf16(this.#decode(beforeZero(bytes.subarray(4)), this.#codePage)),
				new Uint8Array(2),
			]);
		}
		if (type === MASTER_TEXTS) {
			// Several texts, each ended by a zero, and one more zero.
			const texts = this.#decode(bytes, this.#codePage);
			return concat([utf16(texts), new Uint8Array(2)]);
		}
		return type === NAMES && this.version === 5 ? widenVsd5Names(bytes, UNNAMED) : bytes;
	}

	#table(type: number, format: number, bytes: Uint8Array, depth: number): Uint8Array {
		if (this.version === 5) return this.#table5(type, format, bytes, depth);
		const result = new Uint8Array(bytes);
		const { table, count } = tableOf(bytes);
		const pointers = Array.from({ length: count }, (_, i) => this.#pointer(bytes, table + 12 + i * POINTER));
		if (type === ROOT) this.#strings = this.#stringCount(pointers);
		// The names of rows are known when everything else has been read.
		const order = pointers.map((_, i) => i);
		order.sort((a, b) => +(pointers[a]!.type === STRINGS) - +(pointers[b]!.type === STRINGS));
		for (const i of order) result.set(this.#block(pointers[i]!, depth + 1), table + 12 + i * POINTER);
		if (type === STRINGS && this.#rowNames) return this.#store(type, format, this.#withRowNames(result, table, count));
		return this.#store(type, format, result);
	}

	/** A damaged part of a master is copied as it is; the reader then reports it as an issue of the master. */
	#masterPart(pointer: Pointer, depth: number): Uint8Array {
		try {
			return this.#block(pointer, depth);
		} catch (error) {
			if (!(error instanceof VsdError)) throw error;
			return this.#open(pointer, depth, (bytes) => this.#store(pointer.type, pointer.format, bytes));
		}
	}

	/** Number of texts in the string table. */
	#stringCount(pointers: readonly Pointer[]): number {
		const strings = pointers.find(({ type }) => type === STRINGS);
		if (!strings) throw new VsdError('missing-strings');
		const { offset, length, format } = strings;
		if (offset + length > this.stream.length) throw new VsdError('pointer-bounds');
		const stored = this.stream.subarray(offset, offset + length);
		const bytes = format & 2 ? decodeVsdBlock(stored, this.#budget).subarray(4) : stored;
		const view = dataView(bytes);
		if (this.version === 5) return readVsd5Strings(bytes).length;
		const table = bytes.length < 4 ? -1 : view.getUint32(0, true) - 4;
		if (table < 0 || table + 12 > bytes.length) throw new VsdError('record-bounds');
		return view.getUint32(table + 4, true);
	}

	#withRowNames(bytes: Uint8Array, table: number, count: number): Uint8Array {
		const end = table + 12 + count * POINTER;
		const ordered = dataView(bytes).getUint32(table, true);
		if (end + ordered * 4 > bytes.length) throw new VsdError('pointer-order');
		const head = new Uint8Array(bytes.subarray(0, table + 12));
		const added = Array.from({ length: this.#rowNames }, (_, i) => i);
		dataView(head).setUint32(table + 4, count + added.length, true);
		if (ordered) dataView(head).setUint32(table, ordered + added.length, true);
		const pointers = added.map((i) =>
			this.#store(STRING, STRING_FORMAT, concat([Uint8Array.of(1, 0, 0, 0), utf16(`Row_${i + 1}\0`)])),
		);
		const order = new Uint8Array(ordered ? added.length * 4 : 0);
		if (ordered) added.forEach((i) => dataView(order).setUint32(i * 4, count + i, true));
		return concat([head, bytes.subarray(table + 12, end), ...pointers, bytes.subarray(end, end + ordered * 4), order]);
	}

	#table5(type: number, format: number, bytes: Uint8Array, depth: number): Uint8Array {
		const start = TABLES[type] ?? 12;
		if (start > bytes.length) throw new VsdError('record-bounds');
		const view = dataView(bytes);
		const count = view.getUint16(start - 2, true);
		const end = start + count * 16;
		if (end > bytes.length) throw new VsdError('pointer-count');
		const ordered = type === 0x27 ? view.getUint16(start - 4, true) : 0;
		if (end + ordered * 2 > bytes.length) throw new VsdError('pointer-order');
		const sources = Array.from({ length: count }, (_, i) => this.#pointer(bytes, start + i * 16));
		if (type === ROOT) this.#strings = this.#stringCount(sources);
		// The names of rows are known when everything else has been read.
		const pointers = new Array<Uint8Array>(count);
		for (const last of [false, true]) {
			sources.forEach((source, i) => {
				if ((source.type === STRINGS) === last) pointers[i] = type === MASTER ? this.#masterPart(source, depth + 1) : this.#block(source, depth + 1);
			});
		}
		const order = new Uint8Array(ordered * 4);
		for (let i = 0; i < ordered; i++) {
			dataView(order).setUint32(i * 4, view.getUint16(end + i * 2, true), true);
		}
		return this.#store(type, format, concat([tableHead(count, ordered), ...pointers, order]));
	}

	#records6(bytes: Uint8Array): LegacyRecord[] {
		const view = dataView(bytes);
		const records: LegacyRecord[] = [];
		for (let at = 0; ; ) {
			while (at < bytes.length && !bytes[at]) at++;
			if (at === bytes.length) return records;
			if (at + VSD_CHUNK_HEADER > bytes.length) throw new VsdError('record-bounds');
			if (++this.#records > MAX_RECORDS) throw new VsdError('record-count');
			const type = view.getUint32(at, true);
			const list = view.getUint32(at + 8, true);
			const length = view.getUint32(at + 12, true);
			const trailer = !WITHOUT_TRAILER.has(type) && (list || LISTS.has(type)) ? 8 : 0;
			const start = at + VSD_CHUNK_HEADER;
			if (length + trailer > bytes.length - start) throw new VsdError('chunk-bounds');
			records.push({
				type,
				id: view.getUint32(at + 4, true),
				level: view.getUint16(at + 16, true),
				marker: bytes[at + 18]!,
				list,
				data: bytes.subarray(start, start + length + trailer),
				trailer,
			});
			at = start + length + trailer;
		}
	}

	#records5(bytes: Uint8Array): LegacyRecord[] {
		const view = dataView(bytes);
		const records: LegacyRecord[] = [];
		// Up to three bytes of padding follow the last chunk.
		for (let at = 0; at + 12 <= bytes.length; ) {
			if (++this.#records > MAX_RECORDS) throw new VsdError('record-count');
			const type = view.getUint16(at, true);
			if (!type && !bytes.subarray(at).some(Boolean)) break;
			const id = wide(view.getUint16(at + 2, true));
			const level = bytes[at + 4]!;
			const length = view.getUint32(at + 8, true);
			const start = at + 12;
			if (!type || length > bytes.length - start) throw new VsdError('chunk-bounds');
			const data = bytes.subarray(start, start + length);
			at = start + length;
			if (PACKED.has(type)) {
				const children = this.#unpack(data, level + 1);
				records.push(this.#list(type, id, level, children), ...children);
			} else if (type === OBJECT && data.length === OBJECT_LENGTH) {
				records.push(this.#object5(id, level, data, view.getUint16(start + 4, true)));
			} else {
				records.push({
					type: this.oldNames && type === OLD_NAMES ? NAMES : type,
					id,
					level,
					marker: 0x50,
					list: 0,
					data: this.#data5(type, data),
					trailer: 0,
				});
			}
		}
		return records;
	}

	/** Records inside a list of version 5, in the order of its directory. */
	#unpack(data: Uint8Array, level: number): LegacyRecord[] {
		if (data.length < 8) throw new VsdError('list-bounds');
		const view = dataView(data);
		const count = view.getUint16(data.length - 4, true);
		const recordsEnd = view.getUint16(data.length - 2, true);
		// Old bytes can stand in front of the directory, where a list became shorter.
		const directory = data.length - 4 - count * 4;
		if (recordsEnd < 4 || directory < align(recordsEnd)) throw new VsdError('list-bounds');
		this.#records += count;
		if (this.#records > MAX_RECORDS) throw new VsdError('record-count');
		const entries = Array.from({ length: count }, (_, i) => {
			const at = directory + (count - 1 - i) * 4;
			return { type: view.getUint16(at, true), offset: view.getUint16(at + 2, true) };
		});
		const ends = [...entries.map((entry) => entry.offset), recordsEnd].sort((a, b) => a - b);
		return entries.map(({ type, offset }, id) => {
			if (offset < 4 || offset > recordsEnd) throw new VsdError('list-bounds');
			const end = ends[ends.indexOf(offset) + 1] ?? recordsEnd;
			const record = data.subarray(Math.min(align(offset), end), end);
			return {
				type,
				id,
				level,
				marker: 0x50,
				list: 0,
				data: this.#data5(type, record),
				trailer: 0,
			};
		});
	}

	#list(type: number, id: number, level: number, children: readonly LegacyRecord[]): LegacyRecord {
		const data = new Uint8Array(36 + children.length * 4);
		const view = dataView(data);
		view.setUint32(0, 24, true);
		view.setUint32(4, children.length * 4, true);
		view.setUint32(20, children.length, true);
		view.setUint32(24, children.length, true);
		children.forEach((child, i) => view.setUint32(32 + i * 4, child.id, true));
		return { type, id, level, marker: 0x54, list: Math.max(children.length, 1), data, trailer: 12 };
	}

	#data5(type: number, data: Uint8Array): Uint8Array {
		const source = dataView(data);
		const need = (length: number): void => {
			if (data.length < length) throw new VsdError('record-bounds');
		};
		if (SHAPES.has(type) || type === PAGE_SHEET || type === STYLE_SHEET) {
			need(18);
			const result = new Uint8Array(68);
			const view = dataView(result);
			for (const at of [10, 18, 26, 34, 42, 50]) view.setUint32(at, NONE, true);
			if (type !== PAGE_SHEET) {
				view.setUint32(10, wide(source.getUint16(2, true)), true);
				view.setUint32(14, wide(source.getUint16(4, true)), true);
				view.setUint32(18, wide(source.getUint16(6, true)), true);
				view.setUint32(26, wide(source.getUint16(8, true)), true);
			}
			if (type !== PAGE_SHEET) {
				// Styles of lines, fills and text; later versions have the fill first.
				[42, 34, 50].forEach((at, i) =>
					view.setUint32(at, wide(source.getUint16(10 + i * 2, true)), true),
				);
			}
			return result;
		}
		if (type === PAGE) {
			need(2);
			const result = new Uint8Array(80);
			dataView(result).setUint32(8, wide(source.getUint16(0, true)), true);
			return result;
		}
		if (type === SHAPE_ID) {
			need(4);
			const result = new Uint8Array(10);
			const view = dataView(result);
			view.setUint32(0, source.getUint16(0, true), true);
			view.setUint32(4, source.getUint16(2, true), true);
			return result;
		}
		if (this.oldNames && type === OLD_NAMES) return this.#oldNames(data);
		return type === NAMES ? widenVsd5Names(data, UNNAMED) : widenVsd5Record(type, data);
	}

	/** Fonts are records of one block here, and blocks of their own in version 11. */
	#storeFonts(records: readonly LegacyRecord[]): Uint8Array {
		const fonts = new Map<number, Uint8Array>();
		for (const { type, id, data } of records) {
			if (type !== FONT || data.length < 5) continue;
			if (id > 0xffff || fonts.has(id)) throw new VsdError('font-record');
			const start = this.version === 5 ? 4 : 6;
			const charset = data[2]!;
			this.#fonts.set(id, charset);
			const name = this.#decode(beforeZero(data.subarray(start)), this.#codePageOf(id));
			fonts.set(id, concat([new Uint8Array(4), utf16(name), new Uint8Array(2)]));
		}
		const count = Math.max(-1, ...fonts.keys()) + 1;
		const pointers = Array.from({ length: count }, (_, id) => {
			const font = fonts.get(id);
			if (!font) return new Uint8Array(POINTER);
			return this.#store(FONT_BLOCK, 0x40, font);
		});
		return this.#store(FONTS, 0x50, concat([tableHead(count), ...pointers]));
	}

	#codePageOf(font: number): number {
		return CODE_PAGES.get(this.#fonts.get(font) ?? -1) ?? this.#codePage;
	}

	#decode(bytes: Uint8Array, codePage: number): string {
		const text = decodeCodePageText(bytes, codePage);
		if (text === undefined) throw new VsdError(`code-page-${codePage}`);
		return text;
	}

	#chunks(records: LegacyRecord[], block: number): Uint8Array {
		if (block !== 0x1a) this.#texts(records);
		if (this.version === 5) {
			this.#fieldFormats(records);
			this.#listHyperlinks(records);
		}
		this.#nameRows(records);
		for (const record of records) {
			record.data = growVsdRecord(record.type, record.data);
			this.#resolveColors(record);
			this.#complete(record);
		}
		return concat(
			records.flatMap(({ type, id, level, marker, list, data, trailer }) => {
				const head = new Uint8Array(VSD_CHUNK_HEADER);
				const view = dataView(head);
				const length = data.length - trailer;
				const padding = Math.max(0, vsdTrailerLength(type, list, level, marker) - trailer);
				[type, id, list, length].forEach((value, i) => view.setUint32(i * 4, value, true));
				view.setUint16(16, level, true);
				head[18] = marker;
				return [head, data, new Uint8Array(padding)];
			}),
		);
	}

	/** Later versions keep the format of a field as a text of the shape as well. Version 5 only has
	 * its formula, so the text is added where it is missing. */
	#fieldFormats(records: LegacyRecord[]): void {
		const shown = ({ data }: LegacyRecord): string => String.fromCharCode(...beforeZero(data));
		for (let i = 0; i < records.length; i++) {
			const { type, data } = records[i]!;
			if (type !== FIELD_RECORD || !hasFormatFormula(data)) continue;
			let start = i;
			while (start > 0 && !SHAPES.has(records[start]!.type)) start--;
			let end = i + 1;
			while (end < records.length && !SHAPES.has(records[end]!.type)) end++;
			const texts = records.slice(start, end).filter((item) => item.type === SHOWN_TEXT);
			const name = `esc(${data[26]})`;
			let text = texts.find((item) => shown(item) === name);
			const last = texts.at(-1);
			if (!text && last) {
				const id = Math.max(...texts.map((item) => item.id)) + 1;
				text = { ...last, id, data: Uint8Array.from(`${name}\0`, (char) => char.charCodeAt(0)) };
				records.splice(records.indexOf(last) + 1, 0, text);
				if (records.indexOf(last) < i) i++;
			}
			if (text) dataView(data).setUint32(18, text.id, true);
		}
	}

	/** Give the hyperlink of a shape a list of its own. */
	#listHyperlinks(records: LegacyRecord[]): void {
		for (let i = 0; i < records.length; i++) {
			const link = records[i]!;
			if (link.type !== HYPERLINK5) continue;
			const { level } = link;
			let start = i;
			while (start >= 0 && records[start]!.level >= level) start--;
			const list = records[start];
			if (!list || list.type !== PROPERTIES || list.level !== level - 1) throw new VsdError('list-bounds');
			const last = (from: number, depth: number): number => {
				let end = from;
				while (end < records.length && records[end]!.level > depth) end++;
				return end;
			};
			const end = last(start + 1, list.level);
			let first = start;
			while (first > 0 && records[first - 1]!.level >= list.level) first--;
			const ids = records.slice(first, last(end, list.level - 1)).filter((item) => item.level === list.level && item.id !== NONE).map(({ id }) => id);
			const rest = records.slice(start + 1, end).filter((item) => item !== link);
			const row: LegacyRecord = { ...link, type: HYPERLINK, id: 1 };
			records.splice(
				start,
				end - start,
				this.#list(PROPERTIES, list.id, list.level, rest),
				...rest,
				this.#list(HYPERLINKS, Math.max(-1, ...ids) + 1, list.level, [row]),
				row,
			);
		}
	}

	/** Rows of actions and controls go by the number of their name in version 11. */
	readonly #rowOf = (section: number, row: number): number => {
		if (![ACTION_SECTION, CONTROL_SECTION, HYPERLINK_SECTION].includes(section) || row >= NO_ROW) return row;
		if (row >= MAX_NAMED_ROWS) throw new VsdError('row-budget');
		this.#rowNames = Math.max(this.#rowNames, row + 1);
		return this.#strings + row;
	};

	/** Give the rows of actions and controls names, as version 11 does. */
	#nameRows(records: LegacyRecord[]): void {
		for (let i = 0; i < records.length; i++) {
			const list = records[i]!;
			const section = this.version === 5 && list.type === HYPERLINKS ? HYPERLINK_SECTION : NAMED_LISTS.get(list.type);
			if (section === undefined) continue;
			let end = i + 1;
			while (end < records.length && records[end]!.level > list.level) end++;
			const rows = records.slice(i + 1, end);
			if (!rows.length || rows.some(({ type }) => type === NAMES)) continue;
			const view = dataView(list.data);
			const ids = Array.from({ length: rows.length }, (_, k) =>
				36 + k * 4 <= list.data.length ? view.getUint32(32 + k * 4, true) : NONE,
			);
			const ordered = ids.flatMap((id) => rows.find((row) => row.id === id) ?? []);
			if (new Set(ordered).size !== rows.length) throw new VsdError('row-order');
			const names = new Uint8Array(4 + rows.length * 13);
			const entries = dataView(names);
			entries.setUint32(0, rows.length, true);
			ordered.forEach((row, k) => {
				const at = 4 + k * 13;
				const name = this.#rowOf(section, k);
				[name, name, k + 1].forEach((value, n) => entries.setUint32(at + n * 4, value, true));
				names[at + 12] = UNNAMED;
			});
			const data = new Uint8Array(36);
			dataView(data).setUint32(0, 24, true);
			dataView(data).setUint32(24, rows.length + 1, true);
			records.splice(
				i,
				end - i,
				{ ...list, list: rows.length + 1, data, trailer: 12 },
				{ type: NAMES, id: 0, level: list.level + 1, marker: 0x50, list: 0, data: names, trailer: 0 },
				...ordered.map((row, k) => ({ ...row, id: k + 1, marker: row.marker & ~1 })),
			);
			i = end;
		}
	}

	#formula(bytes: Uint8Array): Uint8Array {
		try {
			return widenVsdFormula(bytes, (text) => this.#decode(beforeZero(text), this.#codePage), this.#rowOf);
		} catch (error) {
			// The reader reports a formula that it cannot follow where it is asked for.
			if (!(error instanceof VsdError)) throw error;
			return bytes;
		}
	}

	/** Widen texts and formulas, and complete the header of a page. */
	#complete(record: LegacyRecord): void {
		const { type, data } = record;
		if (type === SHOWN_TEXT) {
			record.data = concat([utf16(this.#decode(beforeZero(data), this.#codePage)), new Uint8Array(2)]);
		} else if (DATA_FIELDS.has(type) && data.length >= 2) {
			record.data = concat([new Uint8Array(2), utf16(this.#decode(beforeZero(data.subarray(2)), this.#codePage)), new Uint8Array(2)]);
		} else if (type === PAGE && data.length - record.trailer === 80) {
			const head = new Uint8Array(96);
			head.set(data.subarray(0, 80));
			head[0] = 96;
			head.fill(0xff, 68, 76);
			record.data = concat([head, data.subarray(80)]);
		} else if (vsdCellLayout(type)) {
			const parts: Uint8Array[] = [];
			let at = 0;
			for (const { kind, offset, length } of readVsdRecordCells(type, data).blocks) {
				if (kind === 3 || kind === 5) {
					const block = new Uint8Array(data.subarray(offset, offset + length));
					const entries = dataView(block);
					// Sheet, row, section and cell of each reader.
					const size = kind === 3 ? 10 : 16;
					for (let i = BLOCK_HEAD; i + size <= length; i += size) {
						entries.setUint32(i + 4, this.#rowOf(block[i + 8]!, entries.getUint32(i + 4, true)), true);
					}
					parts.push(data.subarray(at, offset), block);
					at = offset + length;
				}
				if (kind !== 2) continue;
				const formula = this.#formula(data.subarray(offset + BLOCK_HEAD, offset + length));
				// The block starts with its own size, a kind and a cell.
				const head = new Uint8Array(data.subarray(offset, offset + BLOCK_HEAD));
				dataView(head).setUint32(0, BLOCK_HEAD + formula.length, true);
				parts.push(data.subarray(at, offset), head, formula);
				at = offset + length;
			}
			if (at) record.data = concat([...parts, data.subarray(at)]);
		}
	}

	#resolveColors(record: LegacyRecord): void {
		const fields = COLOR_FIELDS[record.type];
		if (!fields) return;
		record.data = new Uint8Array(record.data);
		for (const at of fields) {
			// The background of text is one more than its colour, or zero.
			const index = (record.data[at] ?? 0) - (record.type === TEXT_BLOCK ? 1 : 0);
			const color = this.#colors.subarray(index * 4, index * 4 + 3);
			if (index >= 0 && color.length === 3 && at + 5 <= record.data.length) {
				record.data.set(color, at + 1);
			}
		}
	}

	/** Decode texts with the character sets of their fonts. */
	#texts(records: LegacyRecord[]): void {
		records.forEach((record, index) => {
			if (record.type !== TEXT) return;
			if (record.data.length < 8) throw new VsdError('text-record');
			// A zero ends the text, where version 11 has a line feed.
			let bytes = beforeZero(record.data.subarray(8));
			if (this.version === 5) bytes = joinFields(bytes);
			let end = index + 1;
			while (end < records.length && records[end]!.level >= record.level) end++;
			const nested = records.slice(index + 1, end);
			const next = nested.findIndex((item) => SHAPES.has(item.type));
			const own = next < 0 ? nested : nested.slice(0, next);
			const runs = characterRuns(own);
			const pieces: { start: number; bytes: Uint8Array; codePage: number }[] = [];
			let start = 0;
			for (const { count, font } of runs) {
				if (start >= bytes.length) break;
				const stop = count ? Math.min(bytes.length, start + count) : bytes.length;
				pieces.push({
					start,
					bytes: bytes.subarray(start, stop),
					codePage: this.#codePageOf(font),
				});
				start = stop;
			}
			if (start < bytes.length) {
				const codePage = pieces.at(-1)?.codePage ?? this.#codePage;
				pieces.push({ start, bytes: bytes.subarray(start), codePage });
			}
			const texts = pieces.map((piece) => this.#decode(piece.bytes, piece.codePage));
			const text = texts.join('');
			// Runs count bytes, which is what a character is in all but the East Asian code pages.
			if (text.length !== bytes.length) this.#recount(own, pieces, texts);
			record.data = concat([
				record.data.subarray(0, 8),
				utf16(text.replaceAll(String.fromCharCode(FIELD), FIELD_CHARACTER) + '\n'),
			]);
		});
	}

	#recount(
		records: readonly LegacyRecord[],
		pieces: readonly { start: number; bytes: Uint8Array; codePage: number }[],
		texts: readonly string[],
	): void {
		const characterAt = (at: number): number => {
			let result = 0;
			for (const [i, piece] of pieces.entries()) {
				if (at >= piece.start + piece.bytes.length) {
					result += texts[i]!.length;
					continue;
				}
				const part = piece.bytes.subarray(0, Math.max(0, at - piece.start));
				return result + this.#decode(part, piece.codePage).length;
			}
			return result;
		};
		for (const type of [CHARACTER, PARAGRAPH]) {
			let at = 0;
			for (const row of records) {
				if (row.type !== type || row.data.length < 4) continue;
				const count = dataView(row.data).getUint32(0, true);
				if (!count) continue;
				row.data = new Uint8Array(row.data);
				const change = characterAt(at + count) - characterAt(at);
				dataView(row.data).setUint32(0, change, true);
				at += count;
			}
		}
	}
}

/** Three more bytes follow the mark of a field in version 5. */
function joinFields(bytes: Uint8Array): Uint8Array {
	const result: number[] = [];
	for (let i = 0; i < bytes.length; i++) {
		result.push(bytes[i]!);
		if (bytes[i] === FIELD) i += 3;
	}
	return Uint8Array.from(result);
}

function characterRuns(records: readonly LegacyRecord[]): { count: number; font: number }[] {
	return records.flatMap(({ type, data }) => {
		if (type !== CHARACTER || data.length < 6) return [];
		const view = dataView(data);
		return [{ count: view.getUint32(0, true), font: view.getUint16(4, true) }];
	});
}

export function convertVsdLegacyStream(
	stream: Uint8Array,
	version: VsdLegacyVersion,
	codePage: number | undefined,
	note?: VsdLegacyNote,
): Uint8Array {
	return new Converter(stream, version === 6 ? 6 : 5, codePage, note, version < 4).convert();
}
