/**
 * Lists of a sheet, which Excel 2007 calls tables: `Feature11` and `Feature12`
 * records (MS-XLS 2.4.114, 2.5.266) and the records that refer to them by number.
 *
 * @module legacy-excel-list-record
 */
import type { XlsListColumn, XlsListStyle } from './legacy-excel-list-codec.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	refuse,
	viewOf,
	type XlsRec,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

const FEATURE_HEADER = 0x0871;
const FEATURE11 = 0x0872;
const FEATURE12 = 0x0878;
const LIST_STYLE = 0x0877;
const FILTER = 0x087e;
const SORT = 0x0895;
const QUERY_FIELD = 0x0807;
/** Header sizes of continuations. Excel 16 writes the first kind, MS-XLS describes the second. */
const CONTINUED: Readonly<Record<number, number>> = { 0x0812: 4, 0x0875: 12 };
const CONTINUE_FRT = 0x0812;
const CONTINUE_HEADER = 4;
const DISPLAY_NAME = 2;
const TABLE_SORT = 1;
const SHAREPOINT = 1;
const EXTERNAL = 3;
/** A copied list has to be refreshed from its server before it can be edited. */
const REFRESH_COPY = 1;
const NO_LIST = 0xffffffff;
const SOURCES: readonly XlsList['source'][] = ['range', 'sharePoint', 'xml', 'query'];

/** A list of a sheet; Excel 2007 and later call it a table. */
export interface XlsList {
	/** Number of the list in the workbook. */
	id: number;
	name: string;
	/** With the header and total rows. */
	range: XlsRange;
	headerRow: boolean;
	totalRow: boolean;
	/** Where the data comes from: the sheet itself, a SharePoint server, an XML map or a query. */
	source: 'range' | 'sharePoint' | 'xml' | 'query';
	/** Names of the columns. */
	columns: string[];
	/** Whether the header cells have filter buttons. */
	filterButtons?: boolean;
	/** The looks of the list in Excel 2007 and later. */
	style?: XlsListStyle;
	/** Total, filter and button of each column; absent when the list has parts that are not read. */
	fields?: XlsListColumn[];
}

interface Span {
	start: number;
	length: number;
}

interface ListLayout {
	source: number;
	id: number;
	idAt: number;
	name: string;
	nameSpan: Span;
	/** The number of the list as text. */
	entry?: Span;
	formulas: Span[];
	/** Where the state of the link to a server stands. */
	modeAt: number;
	list: XlsList;
}

export const isListContinuation = (op: number): boolean => op in CONTINUED;
export const isListRecord = (op: number): boolean => op === FEATURE11 || op === FEATURE12;

/** Number of records of the list at `index`. */
export function listSpan(records: readonly XlsRec[], index: number): number {
	let count = 1;
	while (records[index + count] && isListContinuation(records[index + count]!.op)) count++;
	return count;
}

/** The data of the list at `index` in one piece. */
export function joinList(records: readonly XlsRec[], index: number): XlsRec {
	const { op, data } = records[index]!;
	const count = listSpan(records, index);
	if (count === 1) return { op, data };
	const out = new ByteWriter().bytes(data);
	for (const next of records.slice(index + 1, index + count)) out.bytes(next.data.subarray(CONTINUED[next.op]));
	return rec(op, out.done());
}

/** Put changed bytes of a joined list back; the length has to be the same. */
export function writeJoined(records: readonly XlsRec[], index: number, data: Uint8Array): void {
	let at = 0;
	for (const record of records.slice(index, index + listSpan(records, index))) {
		const from = CONTINUED[record.op] ?? 0;
		const next = at + record.data.length - from;
		record.data.set(data.subarray(at, next), from);
		at = next;
	}
}

export function splitList(op: number, data: Uint8Array): XlsRec[] {
	const out = [rec(op, data.slice(0, MAX_RECORD_DATA))];
	const size = MAX_RECORD_DATA - CONTINUE_HEADER;
	for (let at = MAX_RECORD_DATA; at < data.length; at += size) {
		const header = new ByteWriter().u16(CONTINUE_FRT).u16(0);
		out.push(rec(CONTINUE_FRT, header.bytes(data.subarray(at, at + size)).done()));
	}
	return out;
}

/** Bytes of a text with its length at `at`. */
function textSize(data: Uint8Array, at: number): number {
	return 3 + viewOf(data).getUint16(at, true) * (viewOf(data).getUint8(at + 2) & 1 ? 2 : 1);
}

/** Bytes of the default value of a column by its type on the server; the others are texts. */
const DEFAULT_SIZE: Readonly<Record<number, number>> = { 2: 8, 3: 4, 4: 8, 5: 0, 6: 8, 7: 0, 9: 0, 10: 0 };

/** Bytes of the settings that a column of a SharePoint list has at `at` (MS-XLS 2.5.129). */
export function serverFieldSize(data: Uint8Array, at: number, type: number): number {
	const flags = viewOf(data).getUint8(at + 12);
	let size = 16;
	if (flags & 0x10) size += DEFAULT_SIZE[type] ?? textSize(data, at + size);
	if (flags & 0x40) size += textSize(data, at + size);
	return size + 4;
}

/** Bytes of the numbers of deleted and changed rows and refused cells behind the columns of a SharePoint list. */
export function serverTailSize(data: Uint8Array, at: number, flags: number): number {
	let size = 0;
	for (const [flag, item] of [[0x20, 4], [0x8000, 4], [0x200000, 8]] as const)
		if (flags & flag) size += 2 + viewOf(data).getUint16(at + size, true) * item;
	return size;
}

/** Undefined when the record does not have the expected layout. */
export function listLayout({ data }: XlsRec): ListLayout | undefined {
	const view = viewOf(data);
	let at = 0;
	const u16 = (): number => view.getUint16((at += 2) - 2, true);
	const u32 = (): number => view.getUint32((at += 4) - 4, true);
	const skip = (length: number): Span => {
		const start = at;
		at += length;
		if (at > data.length) throw new RangeError('list');
		return { start, length };
	};
	const text = (): Span => {
		const start = at;
		const count = u16();
		skip(count * (view.getUint8(at++) & 1 ? 2 : 1));
		return { start, length: at - start };
	};
	const read = ({ start }: Span): string => {
		const wide = data[start + 2]! & 1;
		return Array.from({ length: view.getUint16(start, true) }, (_, i) =>
			String.fromCharCode(wide ? view.getUint16(start + 3 + i * 2, true) : data[start + 3 + i]!),
		).join('');
	};
	try {
		at = 19;
		const ranges = u16();
		at += 6;
		skip(ranges * 8);
		const range = {
			firstRow: view.getUint16(27, true),
			lastRow: view.getUint16(29, true),
			firstCol: view.getUint16(31, true),
			lastCol: view.getUint16(33, true),
		};
		if (!ranges) return undefined;
		const base = at;
		const source = u32();
		const idAt = at;
		const id = u32();
		const headers = u32();
		const totals = u32();
		at += 12;
		const flags = u32();
		const autoFilter = (flags & 0x02) !== 0;
		const singleCell = (flags & 0x0200) !== 0;
		at = base + 64;
		const nameSpan = text();
		const columns = u16();
		if (flags & 0x4000) text();
		const entry = flags & 0x100000 ? text() : undefined;
		const formulas: Span[] = [];
		const name = read(nameSpan);
		const list: XlsList = {
			id,
			name,
			range,
			headerRow: headers !== 0,
			totalRow: totals !== 0,
			source: SOURCES[source] ?? 'range',
			columns: [],
		};
		const layout = { source, id, idAt, modeAt: base + 44, name, nameSpan, ...(entry ? { entry } : {}), formulas, list };
		for (let column = 0; column < columns; column++) {
			at += 16;
			const type = view.getUint32(at - 12, true);
			const total = u32();
			at += 4;
			const field = u32();
			const insert = u32();
			at += 4;
			const stored = text();
			list.columns.push(read(singleCell ? stored : text()));
			skip(total);
			skip(insert);
			if (autoFilter) {
				const length = u32();
				skip(2 + length);
			}
			if (field & 0x04)
				for (let count = u16(); count > 0; count--) {
					skip(8);
					text();
				}
			if (field & 0x08) formulas.push(skip(u16()));
			if (field & 0x80) formulas.push(skip(u16()));
			// Constants of an array formula follow it, and their length is not stored.
			if (field & 0x100) return undefined;
			if (field & 0x0400) text();
			if (source === SHAREPOINT) skip(serverFieldSize(data, at, type));
			if (source === EXTERNAL) skip(4);
			if (!headers && !singleCell) {
				skip(u32());
				if (field & 0x0200) text();
			}
		}
		if (source === SHAREPOINT) skip(serverTailSize(data, at, flags));
		return at <= data.length ? layout : undefined;
	} catch (error) {
		if (error instanceof RangeError) return undefined;
		throw error;
	}
}

function layoutOf(records: readonly XlsRec[], index: number): ListLayout {
	const record = joinList(records, index);
	return listLayout(record) ?? refuse('list-not-supported');
}

const stringBytes = (value: string): Uint8Array => {
	const wide = needsWide(value);
	return new ByteWriter().u16(value.length).u8(wide ? 1 : 0).chars(value, wide).done();
};

/**
 * Give the lists of a copied sheet numbers and names of their own, as Excel
 * does: the old name with a number that no other list or name has.
 */
export function renumberLists(
	sheets: readonly XlsSubstream[],
	copy: XlsRec[],
	names: readonly string[],
): void {
	if (!copy.some(({ op }) => isListRecord(op))) return;
	const used = new Set(names.map((name) => name.toLowerCase()));
	let highest = 0;
	const headers: XlsRec[] = [];
	for (const { records } of [...sheets, { records: copy }])
		records.forEach((record, index) => {
			if (record.op === FEATURE_HEADER && record.data.length >= 27) headers.push(record);
			if (!isListRecord(record.op)) return;
			const { id, name } = layoutOf(records, index);
			highest = Math.max(highest, id);
			used.add(name.toLowerCase());
		});
	const ids = new Map<number, { id: number; name: string }>();
	for (let index = 0; index < copy.length; index++) {
		const { op } = copy[index]!;
		if (!isListRecord(op)) continue;
		const { data } = joinList(copy, index);
		const { id, idAt, modeAt, name, nameSpan, entry, source } = layoutOf(copy, index);
		const next = ++highest;
		if (next === NO_LIST) refuse('list-not-supported');
		let number = next;
		let label = name;
		while (used.has(label.toLowerCase())) {
			const suffix = String(number++);
			label = name.slice(0, 255 - suffix.length) + suffix;
		}
		used.add(label.toLowerCase());
		ids.set(id, { id: next, name: label });
		const out = new ByteWriter()
			.bytes(data.subarray(0, idAt))
			.u32(next)
			.bytes(data.subarray(idAt + 4, modeAt))
			.u32(source === SHAREPOINT ? viewOf(data).getUint32(modeAt, true) || REFRESH_COPY : viewOf(data).getUint32(modeAt, true))
			.bytes(data.subarray(modeAt + 4, nameSpan.start))
			.bytes(stringBytes(label));
		let at = nameSpan.start + nameSpan.length;
		if (entry) {
			out.bytes(data.subarray(at, entry.start)).bytes(stringBytes(String(next)));
			at = entry.start + entry.length;
		}
		const pieces = splitList(op, out.bytes(data.subarray(at)).done());
		copy.splice(index, listSpan(copy, index), ...pieces);
		index += pieces.length - 1;
	}
	for (const record of copy) relink(record, ids);
	for (const record of headers) {
		record.data = record.data.slice();
		viewOf(record.data).setUint32(23, highest + 1, true);
	}
}

/** Change the number of the list in a record that belongs to one. */
function relink(record: XlsRec, ids: ReadonlyMap<number, { id: number; name: string }>): void {
	const { op, data } = record;
	const view = viewOf(data);
	let at: number | undefined;
	if (op === LIST_STYLE) at = 14;
	else if (op === FILTER) at = 40;
	else if (op === QUERY_FIELD) at = 12;
	else if (op === SORT && data.length >= 14 && ((view.getUint16(12, true) >> 3) & 7) === TABLE_SORT) at = 34;
	if (at === undefined || at + 4 > data.length) return;
	const next = ids.get(view.getUint32(at, true));
	if (!next) return;
	record.data = data.slice();
	viewOf(record.data).setUint32(at, next.id, true);
	if (op !== LIST_STYLE || view.getUint16(12, true) !== DISPLAY_NAME || data.length < 21) return;
	const rest = 18 + 3 + view.getUint16(18, true) * (data[20]! & 1 ? 2 : 1);
	record.data = new ByteWriter()
		.bytes(record.data.subarray(0, 18))
		.bytes(stringBytes(next.name))
		.bytes(data.subarray(rest))
		.done();
}

