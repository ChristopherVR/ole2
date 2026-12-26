/**
 * Editable record model of a BIFF8 `Workbook` stream.
 *
 * The stream is split into the globals substream and the sheet substreams it
 * lists, each an ordered list of physical records. Records are passed through
 * unchanged; edits replace, insert or remove entries of those lists. Every
 * absolute stream position MS-XLS defines is held as a reference to the record
 * it addresses and written again on serialization:
 *
 * - `BoundSheet8.lbPlyPos` (2.4.28): the `BOF` of the sheet,
 * - `Index.ibXF` and `Index.rgibRw` (2.4.144): `DefColWidth` and each `DBCell`,
 * - `ExtSST.rgISSTInf` (2.4.107): string positions, recomputed from the `SST`.
 *
 * `DBCell` offsets are relative to their own row block, so they stay valid when
 * a block only moves; a changed block is rebuilt by the cell table.
 *
 * @module legacy-excel-stream-model
 */
import { KNOWN_XLS_RECORDS, XLS_FRT_WRAPPER } from './legacy-excel-known-records.js';
import { readPreservedXlsSst } from './legacy-excel-preserved-sst.js';
import { model, reject } from './legacy-excel-record-edit-model.js';

/** One physical record. `CONTINUE` records are separate entries. */
export interface XlsRec {
	op: number;
	data: Uint8Array;
}

/** `INDEX` pointers of one worksheet, resolved to the records they address. */
export interface XlsIndexPointers {
	/** True when `ibXF` addressed the `DEFCOLWIDTH` record. */
	defaultWidth: boolean;
	blocks: XlsRec[];
}

export interface XlsSubstream {
	/** `BOF` substream type: 0x10 worksheet, 0x20 chart, 0x40 macro, 0x06 VBA module. */
	kind: number;
	/** Every record from `BOF` to `EOF`. */
	records: XlsRec[];
	index?: { record: XlsRec; pointers: XlsIndexPointers };
}

export interface XlsStreamModel {
	globals: XlsRec[];
	/** Physical order. */
	substreams: XlsSubstream[];
	/** The substream each `BOUNDSHEET` addresses. */
	bounds: Map<XlsRec, XlsSubstream>;
	/** Zero padding after the last substream. */
	padding: number;
}

/** A refused edit with a specific reason; nothing has been written. */
export class XlsRefusal extends Error {
	constructor(readonly reason: string) {
		super(reason);
		this.name = 'XlsRefusal';
	}
}
export function refuse(reason: string): never {
	throw new XlsRefusal(reason);
}

export const MAX_RECORD_DATA = 8224;
const RSTRING = 0x00d6;
const CONTINUE = 0x003c;
/** Largest stream and record count the editor accepts. */
const MAX_STREAM = 256 * 1024 * 1024;
const MAX_RECORDS = 8_000_000;

export function rec(op: number, data: ArrayLike<number>): XlsRec {
	return { op, data: data instanceof Uint8Array ? data : Uint8Array.from(data) };
}

export function viewOf(data: Uint8Array): DataView {
	return new DataView(data.buffer, data.byteOffset, data.byteLength);
}

/** Growable little-endian byte writer. */
export class ByteWriter {
	#bytes = new Uint8Array(64);
	#length = 0;
	get length(): number {
		return this.#length;
	}
	#room(count: number): void {
		if (this.#length + count <= this.#bytes.length) return;
		const next = new Uint8Array(Math.max(this.#bytes.length * 2, this.#length + count));
		next.set(this.#bytes.subarray(0, this.#length));
		this.#bytes = next;
	}
	u8(value: number): this {
		this.#room(1);
		this.#bytes[this.#length++] = value;
		return this;
	}
	u16(value: number): this {
		return this.u8(value & 0xff).u8((value >>> 8) & 0xff);
	}
	u32(value: number): this {
		return this.u16(value & 0xffff).u16(value >>> 16);
	}
	f64(value: number): this {
		const data = new Uint8Array(8);
		viewOf(data).setFloat64(0, value, true);
		return this.bytes(data);
	}
	bytes(data: Uint8Array): this {
		this.#room(data.length);
		this.#bytes.set(data, this.#length);
		this.#length += data.length;
		return this;
	}
	/** Characters without a length, one byte each unless `wide`. */
	chars(text: string, wide: boolean): this {
		for (let i = 0; i < text.length; i++) {
			if (wide) this.u16(text.charCodeAt(i));
			else this.u8(text.charCodeAt(i));
		}
		return this;
	}
	/** Overwrite an already written u16. */
	patch16(at: number, value: number): void {
		this.#bytes[at] = value & 0xff;
		this.#bytes[at + 1] = (value >>> 8) & 0xff;
	}
	done(): Uint8Array {
		return this.#bytes.slice(0, this.#length);
	}
}

/** True when a string needs UTF-16 storage. */
export function needsWide(text: string): boolean {
	for (let i = 0; i < text.length; i++) if (text.charCodeAt(i) > 0xff) return true;
	return false;
}

/** Split plain payload bytes over a record and its `CONTINUE` records. */
export function splitRecord(op: number, data: Uint8Array): XlsRec[] {
	const out: XlsRec[] = [];
	for (let at = 0; at === 0 || at < data.length; at += MAX_RECORD_DATA)
		out.push({ op: at === 0 ? op : CONTINUE, data: data.slice(at, at + MAX_RECORD_DATA) });
	return out;
}

/** The record at `index` with the payload of its `CONTINUE` records appended. */
export function joinRecord(records: readonly XlsRec[], index: number): Uint8Array {
	const out = new ByteWriter().bytes(records[index]!.data);
	for (let i = index + 1; records[i]?.op === CONTINUE; i++) out.bytes(records[i]!.data);
	return out.done();
}

/** Number of records at `index` including its `CONTINUE` records. */
export function recordSpan(records: readonly XlsRec[], index: number): number {
	let count = 1;
	while (records[index + count]?.op === CONTINUE) count++;
	return count;
}

/** Whether a record is known to hold no stream offset besides those this model rewrites. */
function relocatable(
	bytes: Uint8Array,
	record: { opcode: number; dataOffset: number; length: number },
): boolean {
	if (record.opcode === XLS_FRT_WRAPPER) {
		// The wrapped record follows a 4-byte header.
		if (record.length < 8) return false;
		const at = record.dataOffset + 4;
		const inner = bytes[at]! | (bytes[at + 1]! << 8);
		return KNOWN_XLS_RECORDS.has(inner) && ![0x0085, 0x020b, 0x00ff, XLS_FRT_WRAPPER].includes(inner);
	}
	return record.opcode === RSTRING || KNOWN_XLS_RECORDS.has(record.opcode);
}

/**
 * Whether records of unknown types can be moved. An offset is a 4-byte position in the stream,
 * or a 2- or 4-byte distance to another record. A record without a value that could be either
 * holds nothing that a move makes wrong; any doubt counts as an offset.
 */
function holdsNoOffset(
	bytes: Uint8Array,
	records: readonly { opcode: number; headerOffset: number; dataOffset: number; length: number }[],
	unknown: readonly { opcode: number; headerOffset: number; dataOffset: number; length: number }[],
): boolean {
	const view = viewOf(bytes);
	const starts = new Set<number>();
	for (const { headerOffset, dataOffset } of records) starts.add(headerOffset).add(dataOffset);
	const first = records[0]!.length + 4;
	const bases = records.filter(({ opcode }) => opcode === 0x0809).map(({ headerOffset }) => headerOffset);
	return unknown.every(({ opcode, headerOffset, dataOffset, length }) => {
		if (opcode === XLS_FRT_WRAPPER || length > 8224) return false;
		const base = bases.filter((at) => at < headerOffset).at(-1) ?? 0;
		const near = (distance: number): boolean =>
			distance >= 4 && [headerOffset, dataOffset, dataOffset + length, base].some((at) => starts.has(at + distance) || starts.has(at - distance));
		// Future records repeat their own type first, which is no distance.
		const from = length >= 2 && view.getUint16(dataOffset, true) === opcode ? 2 : 0;
		for (let at = dataOffset + from; at + 2 <= dataOffset + length; at++) {
			if (near(view.getUint16(at, true))) return false;
			if (at + 4 > dataOffset + length) continue;
			const value = view.getUint32(at, true);
			if ((value >= first && value < bytes.length) || near(value)) return false;
		}
		return true;
	});
}

/**
 * Refuse a change of string or sheet numbers when a record of an unknown type might use them.
 * Moving such a record is a smaller step, which `parseXlsStream` has checked.
 */
export function refuseUnknownRecords(stream: XlsStreamModel): void {
	const known = ({ op }: XlsRec): boolean => op === RSTRING || KNOWN_XLS_RECORDS.has(op);
	if (![stream.globals, ...stream.substreams.map(({ records }) => records)].every((records) => records.every(known)))
		reject('unsupported-pointer-record');
}

/** Parse and validate a whole workbook stream. Throws `EditError` for unsafe input. */
export function parseXlsStream(bytes: Uint8Array): XlsStreamModel {
	if (bytes.length > MAX_STREAM) reject('unsupported-workbook');
	const checked = model(bytes);
	if (checked.records.length > MAX_RECORDS) reject('unsupported-workbook');
	const unknown = checked.records.filter((r) => !relocatable(bytes, r));
	if (unknown.length && !holdsNoOffset(bytes, checked.records, unknown)) reject('unsupported-pointer-record');
	const view = viewOf(bytes);
	const globals: XlsRec[] = [];
	const substreams: XlsSubstream[] = [];
	const byStart = new Map<number, XlsSubstream>();
	const byOffset = new Map<number, XlsRec>();
	const boundOffsets: [XlsRec, number][] = [];
	const indexes: { sheet: XlsSubstream; record: XlsRec }[] = [];
	let current: XlsRec[] = globals;
	let end = 0;
	for (const r of checked.records) {
		const record: XlsRec = {
			op: r.opcode,
			data: bytes.slice(r.dataOffset, r.dataOffset + r.length),
		};
		if (r.opcode === 0x0809 && r.depth === 1 && r.headerOffset > 0) {
			const sheet: XlsSubstream = { kind: view.getUint16(r.dataOffset + 2, true), records: [] };
			substreams.push(sheet);
			byStart.set(r.headerOffset, sheet);
			current = sheet.records;
		}
		current.push(record);
		byOffset.set(r.headerOffset, record);
		if (r.opcode === 0x0085)
			boundOffsets.push([record, view.getUint32(r.dataOffset, true)]);
		if (r.opcode === 0x020b) {
			const sheet = substreams.at(-1);
			if (!sheet || r.depth !== 1 || r.length < 16 || (r.length - 16) % 4 !== 0)
				reject('malformed-records');
			if (indexes.some((item) => item.sheet === sheet)) reject('malformed-records');
			indexes.push({ sheet, record });
		}
		end = r.dataOffset + r.length;
	}
	const bounds = new Map<XlsRec, XlsSubstream>();
	for (const [record, offset] of boundOffsets) {
		const sheet = byStart.get(offset);
		if (!sheet || !globals.includes(record)) reject('malformed-records');
		bounds.set(record, sheet);
	}
	for (const { sheet, record } of indexes) {
		const owned = new Set(sheet.records);
		const data = viewOf(record.data);
		const width = byOffset.get(data.getUint32(12, true));
		const blocks: XlsRec[] = [];
		for (let p = 16; p < record.data.length; p += 4) {
			const target = byOffset.get(data.getUint32(p, true));
			if (!target || target.op !== 0x00d7 || !owned.has(target) || blocks.includes(target))
				reject('malformed-records');
			blocks.push(target);
		}
		sheet.index = {
			record,
			pointers: { defaultWidth: width?.op === 0x0055 && owned.has(width), blocks },
		};
	}
	return { globals, substreams, bounds, padding: bytes.length - end };
}

/** Rebuilt `EXTSST` payload, with positions relative to the `SST` record header. */
function extSst(sst: Uint8Array): { data: Uint8Array; entries: number[] } {
	const { entries } = readPreservedXlsSst(sst);
	const interval = Math.max(Math.floor(entries.length / 128) + 1, 8);
	const out = new ByteWriter().u16(interval);
	const positions: number[] = [];
	for (let i = 0; i < entries.length; i += interval) {
		const entry = entries[i]!;
		positions.push(entry.offset);
		out
			.u32(entry.offset)
			.u16(entry.offset - entry.recordOffset)
			.u16(0);
	}
	return { data: out.done(), entries: positions };
}

function writeRecords(out: Uint8Array, start: number, records: readonly XlsRec[]): number {
	const view = viewOf(out);
	let at = start;
	for (const record of records) {
		view.setUint16(at, record.op, true);
		view.setUint16(at + 2, record.data.length, true);
		out.set(record.data, at + 4);
		at += 4 + record.data.length;
	}
	return at;
}

function sizeOf(records: readonly XlsRec[]): number {
	return records.reduce((sum, record) => sum + 4 + record.data.length, 0);
}

/** Write the stream, resolving every absolute position. The model is not changed. */
export function serializeXlsStream(stream: XlsStreamModel): Uint8Array {
	const globals = [...stream.globals];
	const sstAt = globals.findIndex((record) => record.op === 0x00fc);
	let positions: number[] = [];
	let extension: XlsRec | undefined;
	if (sstAt >= 0) {
		const extAt = globals.findIndex((record) => record.op === 0x00ff);
		if (extAt >= 0) {
			const span = recordSpan(globals, sstAt);
			// A single-substream view of the table: SST, CONTINUE records, EOF.
			const table = new Uint8Array(sizeOf(globals.slice(sstAt, sstAt + span)) + 4);
			writeRecords(table, 0, [...globals.slice(sstAt, sstAt + span), rec(0x000a, [])]);
			const rebuilt = extSst(table);
			positions = rebuilt.entries;
			extension = { op: 0x00ff, data: rebuilt.data };
			globals.splice(extAt, recordSpan(globals, extAt), extension);
		}
	}
	const offsets = new Map<XlsRec, number>();
	let total = 0;
	for (const records of [globals, ...stream.substreams.map((sheet) => sheet.records)]) {
		for (const record of records) {
			if (record.data.length > MAX_RECORD_DATA) reject('malformed-records');
			offsets.set(record, total);
			total += 4 + record.data.length;
		}
	}
	if (total + stream.padding > 0x7fffffff) reject('malformed-records');
	const out = new Uint8Array(total + stream.padding);
	let at = writeRecords(out, 0, globals);
	for (const sheet of stream.substreams) at = writeRecords(out, at, sheet.records);
	const view = viewOf(out);
	const position = (record: XlsRec): number => {
		const offset = offsets.get(record);
		if (offset === undefined) reject('malformed-records');
		return offset;
	};
	for (const [record, sheet] of stream.bounds)
		view.setUint32(position(record) + 4, position(sheet.records[0]!), true);
	if (extension) {
		const base = position(globals[sstAt]!);
		const ext = position(extension) + 4;
		positions.forEach((relative, i) => view.setUint32(ext + 2 + i * 8, base + relative, true));
	}
	for (const sheet of stream.substreams) {
		if (!sheet.index) continue;
		const { record, pointers } = sheet.index;
		const start = position(record) + 4;
		if (record.data.length !== 16 + pointers.blocks.length * 4) reject('malformed-records');
		const width = pointers.defaultWidth && sheet.records.find((item) => item.op === 0x0055);
		view.setUint32(start + 12, width ? position(width) : 0, true);
		pointers.blocks.forEach((block, i) => view.setUint32(start + 16 + i * 4, position(block), true));
	}
	return out;
}
