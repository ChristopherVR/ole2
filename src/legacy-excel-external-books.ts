/**
 * Other workbooks that formulas refer to: `SUPBOOK` with an encoded path and
 * sheet names, and the cell values Excel keeps from the last update of the
 * links in `XCT` and `CRN` records (MS-XLS 2.4.271, 2.4.353 and 2.4.65).
 *
 * @module legacy-excel-external-books
 */
import {
	ByteWriter,
	joinRecord,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	recordSpan,
	refuse,
	splitRecord,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type {
	XlsCellValue,
	XlsErrorCode,
	XlsExternalBook,
	XlsExternalCell,
	XlsExternalName,
	XlsRange,
} from './legacy-excel-workbook-types.js';

const SUPBOOK = 0x01ae;
const EXTERNNAME = 0x0023;
const XCT = 0x0059;
const CRN = 0x005a;
const CONTINUE = 0x003c;
const BOOKBOOL = 0x00da;
const EXTERNSHEET = 0x0017;
/** Cells kept in the model for each workbook; a cached sheet is far smaller. */
const MAX_CELLS = 1_000_000;

/**
 * `VirtualPath` (MS-XLS 2.5.277) as a file path; undefined for DDE and OLE links,
 * which name a program and a topic.
 */
export function decodeBookPath(raw: string): string | undefined {
	if (raw[0] !== '\u0001') return /[\u0000-\u0008]/.test(raw) || raw === ' ' ? undefined : raw;
	const rest = raw.slice(2).replace(/\u0003/g, '\\').replace(/\u0004/g, '..\\');
	switch (raw.charCodeAt(1)) {
		case 1:
			return raw[2] === '@' ? `\\\\${rest.slice(1)}` : `${rest[0] ?? ''}:\\${rest.slice(1)}`;
		case 2:
			return `\\${rest}`;
		case 5:
			return raw.slice(3);
		case 6:
		case 7:
		case 8:
			return rest;
	}
	return raw.slice(1).replace(/\u0003/g, '\\').replace(/\u0004/g, '..\\');
}

export function encodeBookPath(path: string): string {
	const invalid = (): never => refuse('invalid-external-path');
	if (typeof path !== 'string' || !path || /[\u0000-\u001f"*?<>|[\]]/.test(path)) invalid();
	const url = /^(?:https?|ftp):\/\//i.test(path);
	const parts = path.replace(/\//g, '\\');
	const encode = (text: string): string => {
		const names = text.split('\\');
		// Excel stores a path outside this workbook's folder in full; it does not follow `..`.
		if (names.some((name) => /^\.{0,2}$/.test(name) || name.includes(':'))) invalid();
		return names.join('\u0003');
	};
	const out = url
		? `\u0001\u0005${String.fromCharCode(path.length)}${path}`
		: /^[a-z]:\\/i.test(parts)
			? `\u0001\u0001${parts[0]}${encode(parts.slice(3))}`
			: parts.startsWith('\\\\')
				? `\u0001\u0001@${encode(parts.slice(2))}`
				: parts.startsWith('\\')
					? `\u0001\u0002${encode(parts.slice(1))}`
					: `\u0001${encode(parts)}`;
	return out.length > 255 ? invalid() : out;
}

/** File name of a path, as formulas show it in brackets. */
export const bookName = (path: string): string => path.split(/[\\/]/).pop() ?? path;

/** One `SUPBOOK` of the workbook with the records that belong to it. */
export interface ExternalBookEntry {
	/** Position in the table that `EXTERNSHEET` indexes. */
	index: number;
	/** Position of the `SUPBOOK` in the records. */
	at: number;
	book: XlsExternalBook;
}

/** `SerAr`: one cached value. */
function readValue(r: ByteReader): XlsCellValue | undefined {
	const type = r.u8();
	if (type === 1) return r.f64();
	if (type === 2) return r.xlString();
	const value = r.u8();
	r.skip(7);
	if (type === 4) return value !== 0;
	if (type === 0x10) return { error: (BIFF_ERRORS[value] ?? '#N/A') as XlsErrorCode };
	return undefined;
}

/** `ExternDocName` (MS-XLS 2.5.106) and the range it stands for. */
function readName(data: Uint8Array, book: XlsExternalBook): XlsExternalName {
	const r = new ByteReader(data, 2);
	const scope = r.u16();
	r.skip(2);
	const out: XlsExternalName = { name: r.shortXlString() };
	const owner = scope ? book.sheets[scope - 1]?.name : undefined;
	if (owner !== undefined) out.sheet = owner;
	if (r.remaining < 4) return out;
	r.skip(2);
	const ptg = r.u8();
	// `PtgErr` with `#REF!`.
	if (ptg === 0x1c && r.remaining > 0 && r.u8() === 0x17) out.lost = true;
	if ((ptg !== 0x3a || r.remaining < 8) && (ptg !== 0x3b || r.remaining < 12)) return out;
	const [first, last] = [r.u16(), r.u16()];
	const sheet = book.sheets[first]?.name;
	if (first !== last || sheet === undefined) return out;
	const area = ptg === 0x3b;
	const firstRow = r.u16();
	const lastRow = area ? r.u16() : firstRow;
	const firstCol = r.u16() & 0xff;
	const lastCol = area ? r.u16() & 0xff : firstCol;
	if (lastRow >= firstRow && lastCol >= firstCol)
		out.refersTo = { sheet, range: { firstRow, lastRow, firstCol, lastCol } };
	return out;
}

/** `data` is joined with its continuations; `at` counts the records given. */
export function readExternalBooks(
	records: Iterable<{ op: number; data: Uint8Array }>,
): ExternalBookEntry[] {
	const out: ExternalBookEntry[] = [];
	let index = -1;
	let at = -1;
	let current: XlsExternalBook | undefined;
	let cells: XlsExternalCell[] | undefined;
	let room = MAX_CELLS;
	for (const { op, data } of records) {
		at++;
		if (op === SUPBOOK) {
			index++;
			current = cells = undefined;
			const r = new ByteReader(data);
			const count = r.u16();
			if (data.length <= 4) continue;
			const path = decodeBookPath(r.xlString());
			if (path === undefined) continue;
			current = { path, sheets: [] };
			for (let i = 0; i < count && r.remaining > 0; i++) current.sheets.push({ name: r.xlString() });
			out.push({ index, at, book: current });
		} else if (op === EXTERNNAME && current) {
			(current.names ??= []).push(readName(data, current));
		} else if (op === XCT && current) {
			const sheet = current.sheets[new ByteReader(data, 2).u16()];
			cells = sheet && (sheet.cells ??= []);
		} else if (op === CRN && cells) {
			const r = new ByteReader(data);
			const last = r.u8();
			const first = r.u8();
			const row = r.u16();
			for (let col = first; col <= last && r.remaining > 0 && room > 0; col++, room--) {
				const value = readValue(r);
				if (value !== undefined) cells.push({ row, col, value });
			}
		}
	}
	return out;
}

/** The books of an editable globals substream. */
export function externalBooks(globals: readonly XlsRec[]): ExternalBookEntry[] {
	return readExternalBooks(
		globals.map((record, at) => ({
			op: record.op,
			data: [SUPBOOK, CRN].includes(record.op) ? joinRecord(globals, at) : record.data,
		})),
	);
}

function supBook({ path, sheets }: XlsExternalBook, open = false): XlsRec[] {
	const out = new ByteWriter().u16(sheets.length);
	for (const text of [open ? path : encodeBookPath(path), ...sheets.map((sheet) => sheet.name)]) {
		const wide = needsWide(text);
		out
			.u16(text.length)
			.u8(wide ? 1 : 0)
			.chars(text, wide);
	}
	return splitRecord(SUPBOOK, out.done());
}

const fold = (text: string): string => text.toLowerCase();

/**
 * The table index of a book and the index of one of its sheets, both added when
 * the workbook has not referred to them yet. A path without a folder also means
 * a known book of that name in any folder. `open` is for a file that is expected to be open
 * rather than in the folder of this one; its path has no folder.
 */
export function externalSheet(
	globals: XlsRec[],
	path: string,
	sheet: string,
	open = false,
): { book: number; sheet: number } {
	if (typeof sheet !== 'string' || !sheet || sheet.length > 31 || /[\u0000-\u001f:\\/?*[\]]/.test(sheet))
		refuse('invalid-sheet-name');
	const entry = findBook(globals, path);
	if (!entry) {
		const records = supBook({ path, sheets: [{ name: sheet }] }, open);
		const count = globals.filter((record) => record.op === SUPBOOK).length;
		let at = globals.findIndex((record) => record.op === EXTERNSHEET);
		if (at < 0) at = endOfBooks(globals);
		globals.splice(at, 0, ...records);
		return { book: count, sheet: 0 };
	}
	const found = entry.book.sheets.findIndex(({ name }) => fold(name) === fold(sheet));
	if (found >= 0) return { book: entry.index, sheet: found };
	// Sheets are only appended, so the indices of existing references stay valid.
	const data = joinRecord(globals, entry.at);
	const wide = needsWide(sheet);
	const next = new ByteWriter()
		.bytes(data)
		.u16(sheet.length)
		.u8(wide ? 1 : 0)
		.chars(sheet, wide)
		.done();
	viewOf(next).setUint16(0, entry.book.sheets.length + 1, true);
	globals.splice(entry.at, recordSpan(globals, entry.at), ...splitRecord(SUPBOOK, next));
	return { book: entry.index, sheet: entry.book.sheets.length };
}

function endOfBooks(globals: readonly XlsRec[]): number {
	const before = [SUPBOOK, EXTERNNAME, XCT, CRN, 0x0085, 0x008c];
	for (let at = globals.length - 1; at >= 0; at--)
		if (before.includes(globals[at]!.op)) return at + recordSpan(globals, at);
	return refuse('malformed-records');
}

/** The book that `path` means, by its full path or, without a folder, by its file name. */
function findBook(globals: readonly XlsRec[], path: string): ExternalBookEntry | undefined {
	const wanted = fold(path.replace(/\//g, '\\'));
	const known = externalBooks(globals);
	return (
		known.find(({ book }) => fold(book.path.replace(/\//g, '\\')) === wanted) ??
		(/[\\/]/.test(path)
			? undefined
			: known.find(({ book }) => fold(bookName(book.path)) === wanted))
	);
}

const sameName = (item: XlsExternalName, name: string, sheet: string | undefined): boolean =>
	fold(item.name) === fold(name) && fold(item.sheet ?? '') === fold(sheet ?? '');

/** Table index of the book and one-based index of a name that the file already has. */
export function externalName(
	globals: readonly XlsRec[],
	path: string,
	name: string,
	sheet?: string,
): { book: number; index: number } | undefined {
	const entry = findBook(globals, path);
	const at = entry?.book.names?.findIndex((item) => sameName(item, name, sheet)) ?? -1;
	return entry && at >= 0 ? { book: entry.index, index: at + 1 } : undefined;
}

/** Add a name of another workbook, or change the range it stands for. */
export function setExternalName(
	globals: XlsRec[],
	path: string,
	{ name, sheet, refersTo }: XlsExternalName & { refersTo: { sheet: string; range: XlsRange } },
): void {
	const { firstRow, lastRow, firstCol, lastCol } = refersTo.range;
	const target = externalSheet(globals, path, refersTo.sheet);
	const scope = sheet === undefined ? 0 : externalSheet(globals, path, sheet).sheet + 1;
	const entry = externalBooks(globals).find(({ index }) => index === target.book)!;
	const known = entry.book.names?.findIndex((item) => sameName(item, name, sheet)) ?? -1;
	// The spelling that formulas show stays.
	const text = entry.book.names?.[known]?.name ?? name;
	let at = entry.at + recordSpan(globals, entry.at);
	for (let left = known < 0 ? Infinity : known; left > 0 && globals[at]?.op === EXTERNNAME; left--)
		at += recordSpan(globals, at);
	const wide = needsWide(text);
	const single = firstRow === lastRow && firstCol === lastCol;
	const body = new ByteWriter()
		.u16(0)
		.u16(scope)
		.u16(0)
		.u8(text.length)
		.u8(wide ? 1 : 0)
		.chars(text, wide)
		.u16(single ? 9 : 13)
		.u8(single ? 0x3a : 0x3b)
		.u16(target.sheet)
		.u16(target.sheet);
	if (single) body.u16(firstRow).u16(firstCol);
	else body.u16(firstRow).u16(lastRow).u16(firstCol).u16(lastCol);
	globals.splice(at, known < 0 ? 0 : recordSpan(globals, at), ...splitRecord(EXTERNNAME, body.done()));
}

/** Remove the cached cells of all other workbooks, and tell Excel not to store them again. */
export function dropExternalValues(globals: XlsRec[]): void {
	for (let i = 0; i < globals.length; ) {
		if (globals[i]!.op === XCT || globals[i]!.op === CRN) globals.splice(i, recordSpan(globals, i));
		else i++;
	}
	const settings = globals.find(({ op, data }) => op === BOOKBOOL && data.length >= 2);
	if (!settings) return;
	settings.data = settings.data.slice();
	settings.data[0]! |= 1;
}

/** Replace the cached cells of one sheet of another workbook. */
export function setExternalCells(
	globals: XlsRec[],
	path: string,
	sheet: string,
	cells: readonly XlsExternalCell[],
): void {
	if (!Array.isArray(cells)) refuse('invalid-external-cells');
	const target = externalSheet(globals, path, sheet);
	const rows = new Map<number, Map<number, XlsCellValue>>();
	for (const { row, col, value } of cells) {
		const valid =
			Number.isInteger(row) && row >= 0 && row < 65536 && Number.isInteger(col) && col >= 0 && col < 256;
		if (!valid) refuse('invalid-cell-coordinate');
		if (value === null) continue;
		const list = rows.get(row) ?? new Map<number, XlsCellValue>();
		list.set(col, value);
		rows.set(row, list);
	}
	const lines: XlsRec[] = [];
	for (const [row, list] of [...rows].sort((a, b) => a[0] - b[0])) {
		const cols = [...list.keys()].sort((a, b) => a - b);
		for (let i = 0; i < cols.length; ) {
			const first = cols[i]!;
			let last = first;
			const body = new ByteWriter();
			for (; i < cols.length && cols[i]! <= last + 1; i++) {
				const value = encodeValue(list.get(cols[i]!)!);
				if (body.length + value.length + 4 > MAX_RECORD_DATA) break;
				body.bytes(value);
				last = cols[i]!;
			}
			lines.push(rec(CRN, new ByteWriter().u8(last).u8(first).u16(row).bytes(body.done()).done()));
		}
	}
	if (lines.length > 0x7fff) refuse('external-cell-limit');
	const entry = externalBooks(globals).find(({ index }) => index === target.book)!;
	let at = entry.at + recordSpan(globals, entry.at);
	// Names come first, then the cache of each sheet.
	while (globals[at]?.op === EXTERNNAME || globals[at]?.op === CONTINUE) at++;
	let end = at;
	for (let i = at; [XCT, CRN, CONTINUE].includes(globals[i]?.op ?? 0); i++) {
		if (globals[i]!.op !== XCT) continue;
		at = end = i;
		if (viewOf(globals[i]!.data).getUint16(2, true) !== target.sheet) {
			for (at = i + 1; [CRN, CONTINUE].includes(globals[at]?.op ?? 0); ) at++;
			end = at;
			continue;
		}
		for (end = i + 1; [CRN, CONTINUE].includes(globals[end]?.op ?? 0); ) end++;
		break;
	}
	const head = rec(XCT, new ByteWriter().u16(lines.length).u16(target.sheet).done());
	globals.splice(at, end - at, head, ...lines);
}

function encodeValue(value: XlsCellValue): Uint8Array {
	const out = new ByteWriter();
	if (typeof value === 'number' && Number.isFinite(value)) return out.u8(1).f64(value).done();
	if (typeof value === 'string' && value.length <= 255) {
		const wide = needsWide(value);
		return out
			.u8(2)
			.u16(value.length)
			.u8(wide ? 1 : 0)
			.chars(value, wide)
			.done();
	}
	if (typeof value === 'boolean') return out.u8(4).u8(value ? 1 : 0).bytes(new Uint8Array(7)).done();
	const code =
		value && typeof value === 'object'
			? Object.entries(BIFF_ERRORS).find(([, text]) => text === value.error)?.[0]
			: undefined;
	if (code === undefined) refuse('invalid-external-cells');
	return out.u8(0x10).u8(Number(code)).bytes(new Uint8Array(7)).done();
}
