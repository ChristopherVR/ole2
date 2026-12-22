/** Turns the drawing stream of Visio 5 or 2000 (versions 5 and 6) into an equal stream of
 * version 11, so that one reader serves all of them. Nothing is ever written back.
 *
 * Layout facts were read from sample drawings and checked against metafile
 * renderings that are published beside them. Both versions store text in a code page. Version 6 differs from
 * version 11 only in the padding after chunks. Version 5 has 16-byte pointers, 12-byte chunk
 * headers, 16-bit ids, and keeps the records of a list inside the list, followed by a directory
 * of `{type, offset}` pairs in reverse order, their count, and the offset of the directory. */
import { decodeCodePageText } from './ole-property-codec.js';
import { readVsdRecordCells } from './vsd-cells.js';
import { VSD_CHUNK_HEADER, vsdTrailerLength } from './vsd-chunks.js';
import { decodeVsdBlock } from './vsd-compression.js';
import { VSD_MAX_BYTES, VsdError } from './vsd-reader.js';

export type VsdLegacyVersion = 5 | 6;

const HEADER = 54;
const TRAILER = 36;
const POINTER = 18;
const MAX_RECORDS = 100_000;
const MAX_DEPTH = 64;
const NONE = 0xffffffff;

const ROOT = 0x14;
const COLORS = 0x16;
const FONTS = 0x18;
const FONT = 0x19;
const STRING = 0x33;
const NAMES = 0xc9;
const FONT_BLOCK = 0xd7;
const PAGE = 0x15;
const PAGE_SHEET = 0x46;
const TEXT = 0x0e;
const SHAPE_ID = 0x83;
const CHARACTER = 0x94;
const PARAGRAPH = 0x95;
const SHAPES = new Set([0x47, 0x48, 0x4d, 0x4e]);
/** Lists that hold their records in version 5. */
const PACKED = new Set([0x64, 0x65, 0x66, 0x68, 0x69, 0x6a, 0x6b, 0x6c, 0x6e, 0x6f, 0x70, 0x71]);
const LISTS = new Set([0x71, 0x70, 0x6b, 0x6a, 0x69, 0x66, 0x65, 0x2c]);
const WITHOUT_TRAILER = new Set([0x1f, NAMES, 0x2d, 0xd1]);
/** Layers, user cells and shape data. */
const WITH_STRINGS = new Set([0xa8, 0xb4, 0xb6]);
/** Offsets of the first pointer in version 5; the word before it counts them. */
const TABLES: Readonly<Record<number, number>> = { [ROOT]: 0x84, 0x1d: 0x20, 0x1e: 0x38 };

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

class Converter {
	readonly #parts: Uint8Array[] = [];
	readonly #fonts = new Map<number, number>();
	readonly #active = new Set<number>();
	readonly #codePage: number;
	/** Red, green, blue and an unused byte for each colour. */
	#colors: Uint8Array = new Uint8Array(0);
	#size = HEADER;
	#budget: number;
	#records = 0;

	constructor(
		readonly stream: Uint8Array,
		readonly version: VsdLegacyVersion,
		codePage: number | undefined,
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
			format: view.getUint16(legacy ? at + 2 : at + 16, true),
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

	/** Copy a block and what it points to, children first; returns the new pointer. */
	#block(pointer: Pointer, depth: number): Uint8Array {
		const { type, offset, length, format } = pointer;
		const empty = new Uint8Array(POINTER);
		if (!type || !length) return empty;
		if (depth > MAX_DEPTH || ++this.#records > MAX_RECORDS) throw new VsdError('traversal-limit');
		const size = dataView(this.stream).getUint32(28, true);
		if (offset < HEADER || offset > size || length > size - offset) {
			throw new VsdError('pointer-bounds');
		}
		if (this.#active.has(offset)) throw new VsdError('pointer-cycle');
		this.#active.add(offset);
		const source = this.stream.subarray(offset, offset + length);
		const compressed = !!(format & 2);
		let bytes = compressed ? decodeVsdBlock(source, this.#budget) : new Uint8Array(source);
		this.#budget -= bytes.length;
		if (this.#budget < 0) throw new VsdError('decoded-budget');
		const mode = (format >>> 4) & 15;
		let result: Uint8Array;
		if (mode === 8 || mode === 12 || mode === 13) {
			const records = this.version === 5 ? this.#records5(bytes) : this.#records6(bytes);
			result =
				type === FONTS
					? this.#storeFonts(records)
					: this.#store(type, format, this.#chunks(records, type));
		} else {
			// Only plain blocks and tables start with their decoded size.
			if (compressed) bytes = bytes.subarray(4);
			if (type === COLORS) {
				this.#colors = bytes.subarray(4, 4 + (bytes[2] ?? 0) * 4);
				result = this.#store(type, 0x40, bytes);
			}
			else if (mode === 5 || type === ROOT) result = this.#table(type, format, bytes, depth);
			else result = this.#store(type, format, this.#plain(type, bytes));
		}
		this.#active.delete(offset);
		return result;
	}

	#plain(type: number, bytes: Uint8Array): Uint8Array {
		if (type === STRING && this.version === 6) {
			return concat([
				bytes.subarray(0, 4),
				utf16(this.#decode(beforeZero(bytes.subarray(4)), this.#codePage)),
				new Uint8Array(2),
			]);
		}
		// Names lead to a string table with a layout of its own in version 5.
		return type === NAMES && this.version === 5 ? new Uint8Array(4) : bytes;
	}

	#table(type: number, format: number, bytes: Uint8Array, depth: number): Uint8Array {
		if (this.version === 5) return this.#table5(type, format, bytes, depth);
		if (bytes.length < 4) throw new VsdError('record-bounds');
		const result = new Uint8Array(bytes);
		const view = dataView(result);
		const table = view.getUint32(0, true) - 4;
		if (table < 0 || table + 12 > bytes.length) throw new VsdError('record-bounds');
		const count = view.getInt32(table + 4, true);
		if (count < 0 || count > (bytes.length - table - 12) / POINTER) {
			throw new VsdError('pointer-count');
		}
		for (let i = 0; i < count; i++) {
			const at = table + 12 + i * POINTER;
			result.set(this.#block(this.#pointer(bytes, at), depth + 1), at);
		}
		return this.#store(type, format, result);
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
		const pointers = Array.from({ length: count }, (_, i) =>
			this.#block(this.#pointer(bytes, start + i * 16), depth + 1),
		);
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
			} else {
				records.push({
					type,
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
		const directory = align(recordsEnd);
		if (recordsEnd < 4 || directory + count * 4 + 4 !== data.length) throw new VsdError('list-bounds');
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
		if (SHAPES.has(type) || type === PAGE_SHEET) {
			need(18);
			const result = new Uint8Array(68);
			const view = dataView(result);
			for (const at of [10, 18, 26, 34, 42, 50]) view.setUint32(at, NONE, true);
			if (type !== PAGE_SHEET) {
				view.setUint32(10, wide(source.getUint16(2, true)), true);
				view.setUint32(18, wide(source.getUint16(6, true)), true);
				view.setUint32(26, wide(source.getUint16(8, true)), true);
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
		return data;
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
			return font ? this.#store(FONT_BLOCK, 0x40, font) : new Uint8Array(POINTER);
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
		if (this.version === 6) {
			for (const record of records) {
				this.#resolveColors(record);
				if (WITH_STRINGS.has(record.type)) record.data = this.#widen(record.type, record.data);
			}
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

	/** String constants of rows: a length byte and as many characters. */
	#widen(type: number, data: Uint8Array): Uint8Array {
		const parts: Uint8Array[] = [];
		let at = 0;
		for (const { offset, length } of readVsdRecordCells(type, data).blocks) {
			const start = offset + 8;
			const end = start + (data[start - 1] ?? 0);
			if (length < 8 || data[start - 2] !== 0x60 || end > offset + length) continue;
			// The final zero, which stays behind the text, grows to two bytes.
			const text = this.#decode(beforeZero(data.subarray(start, end)), this.#codePage);
			const size = new Uint8Array(4);
			dataView(size).setUint32(0, length - (end - start) + text.length * 2 + 1, true);
			const head = data.subarray(offset + 4, start - 1);
			parts.push(data.subarray(at, offset), size, head);
			parts.push(Uint8Array.of(text.length), utf16(text), Uint8Array.of(0));
			at = end;
		}
		return at ? concat([...parts, data.subarray(at)]) : data;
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
			const runs = this.version === 6 ? characterRuns(own) : [];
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
): Uint8Array {
	return new Converter(stream, version, codePage).convert();
}
