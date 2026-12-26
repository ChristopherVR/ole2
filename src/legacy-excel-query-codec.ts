/**
 * Query tables: `QSI` with the connection, text import settings and column records after
 * it (MS-XLS 2.1.7.20.5, `QUERYTABLE`), as Excel 16 writes them.
 *
 * @module legacy-excel-query-codec
 */
import { QUERY_LIST, readList } from './legacy-excel-list-codec.js';
import { isListRecord, joinList } from './legacy-excel-list-record.js';
import { parseFormula } from './legacy-excel-formula-parse.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsName, XlsRange } from './legacy-excel-workbook-types.js';

export const QUERY = 0x01ad;
const PARAMETERS = 0x00dc;
const TEXT_PART = 0x00cd;
const TAG = 0x0802;
const EXTENSION = 0x0803;
const OLEDB_PART = 0x0804;
const TEXT_IMPORT = 0x0805;
export const COLUMNS = 0x0806;
export const COLUMN = 0x0807;
const OLEDB = 0x080a;
const PARTS: ReadonlySet<number> = new Set([PARAMETERS, TEXT_PART, TAG, EXTENSION, OLEDB_PART, TEXT_IMPORT, COLUMNS, COLUMN, OLEDB]);

const HEADERS = 0x01;
const ROW_NUMBERS = 0x02;
const ON_OPEN = 0x20;
const SHRINK = 0x40;
const FILL = 0x80;
const FORMATTED = 0x0100;
const OVERWRITE = 0x2000;

export interface XlsTextDelimiters {
	tab?: boolean;
	comma?: boolean;
	semicolon?: boolean;
	space?: boolean;
	/** One more character. */
	other?: string;
}

/** Where the rows of a query table come from. */
export type XlsQuerySource =
	| {
			type: 'text';
			path: string;
			/** Absent for a file with columns of a fixed width. */
			delimiters?: XlsTextDelimiters;
			/** Several delimiters in a row count as one. */
			joinDelimiters?: boolean;
			/** Quotation mark around texts; empty for none. */
			qualifier?: '"' | "'" | '';
			/** Windows code page of the file, such as 65001; absent for the one of the system. */
			codePage?: number;
			/** First line to import, counted from 1. */
			startLine?: number;
			decimal?: string;
			thousands?: string;
	  }
	| { type: 'web'; url: string }
	| { type: 'odbc' | 'oledb'; connection: string; command: string }
	| { type: 'other' };

export interface XlsQueryTable {
	name: string;
	/** Cells of the last refresh; absent when the hidden name of the query is missing. */
	range?: XlsRange;
	source: XlsQuerySource;
	/** The first row holds the names of the fields. */
	headerRow: boolean;
	/** The first column counts the rows from 0. */
	rowNumbers: boolean;
	refreshOnOpen: boolean;
	/** Name of the list that shows the rows. */
	list?: string;
}

/** Code pages by the number `TXTQRY` gives them in Excel 16. */
const CODE_PAGES: Readonly<Record<number, number>> = {
	7: 1256, 10: 1257, 14: 1250, 16: 936, 19: 950, 29: 1251, 37: 1253, 43: 1255, 72: 932, 73: 949,
	82: 437, 91: 874, 95: 1254, 98: 65001, 100: 1258, 102: 850, 104: 28591, 106: 1252,
};
const SYSTEM_PAGE = 1;
const MAX_TEXT = 32767;
const CHUNK = 127;

export const isQueryPart = (op: number): boolean => PARTS.has(op);

/** Number of records of the query that starts at `at`. */
export function querySpan(records: readonly XlsRec[], at: number): number {
	let count = 1;
	while (records[at + count] && PARTS.has(records[at + count]!.op)) count++;
	return count;
}

function textAt(data: Uint8Array, at: number, count: number): string {
	const wide = data[at]! & 1;
	if (at + 1 + count * (wide ? 2 : 1) > data.length) throw new RangeError('query');
	return Array.from({ length: count }, (_, i) =>
		String.fromCharCode(wide ? data[at + 1 + i * 2]! | (data[at + 2 + i * 2]! << 8) : data[at + 1 + i]!),
	).join('');
}

const countedText = (data: Uint8Array, at: number): string => textAt(data, at + 2, viewOf(data).getUint16(at, true));
const counted = (text: string): Uint8Array => {
	const wide = needsWide(text);
	return new ByteWriter().u16(text.length).u8(wide ? 1 : 0).chars(text, wide).done();
};

/** The defined name that a query keeps its range in. */
export const rangeName = (query: string): string => query.replace(/[^\p{L}\p{N}_.]/gu, '_');

function rangeOf(names: readonly XlsName[], tab: number, query: string): XlsRange | undefined {
	const wanted = rangeName(query).toLowerCase();
	const known = names.find(({ localSheet, name }) => localSheet === tab && name.toLowerCase() === wanted);
	if (!known?.formula) return undefined;
	try {
		const node = parseFormula(known.formula);
		if (node.type !== 'ref') return undefined;
		const { first, last = first } = node;
		return { firstRow: first.row, lastRow: last.row, firstCol: first.col, lastCol: last.col };
	} catch {
		return undefined;
	}
}

function readText(data: Uint8Array): XlsQuerySource {
	const view = viewOf(data);
	const flags = view.getUint16(4, true);
	const marks = view.getUint32(12, true);
	const formats = view.getUint32(16, true);
	const path = countedText(data, 22 + formats * 8);
	const codePage = CODE_PAGES[(flags >>> 5) & 0x3ff];
	return {
		type: 'text',
		path,
		...(flags & 2
			? {
					delimiters: {
						...(marks & 1 ? { tab: true } : {}),
						...(marks & 2 ? { space: true } : {}),
						...(marks & 4 ? { comma: true } : {}),
						...(marks & 8 ? { semicolon: true } : {}),
						...(marks & 16 ? { other: String.fromCharCode((marks >>> 8) & 0xff) } : {}),
					},
				}
			: {}),
		...(marks & 32 ? { joinDelimiters: true } : {}),
		qualifier: marks & 0x80 ? '' : marks & 0x40 ? "'" : '"',
		...(codePage ? { codePage } : {}),
		startLine: view.getUint32(8, true),
		decimal: String.fromCharCode(data[20]!),
		thousands: String.fromCharCode(data[21]!),
	};
}

function readSource(parts: readonly XlsRec[]): XlsQuerySource {
	const settings = parts.find(({ op }) => op === PARAMETERS);
	const type = settings && settings.data.length >= 12 ? settings.data[0]! & 7 : 0;
	const texts = parts.filter(({ op }) => op === TEXT_PART).map(({ data }) => countedText(data, 0));
	const commands = settings ? viewOf(settings.data).getUint16(4, true) : 0;
	const command = texts.slice(0, commands).join('');
	if (type === 6) {
		const text = parts.find(({ op }) => op === TEXT_IMPORT);
		if (text) return readText(text.data);
	}
	if (type === 4) return { type: 'web', url: command };
	if (type === 1) return { type: 'odbc', connection: texts.slice(commands).join(''), command };
	if (type === 5) {
		const connection = parts.filter(({ op }) => op === OLEDB_PART).map(({ data }) => countedText(data, 4)).join('');
		return { type: 'oledb', connection, command };
	}
	return { type: 'other' };
}

/** The query tables of a sheet. */
export function readQueries(records: readonly XlsRec[], names: readonly XlsName[], tab: number): XlsQueryTable[] {
	const out: XlsQueryTable[] = [];
	const lists = new Map<number, string>();
	records.forEach(({ op }, at) => {
		if (!isListRecord(op)) return;
		const list = readList(joinList(records, at));
		if (list?.source === QUERY_LIST) lists.set(list.id, list.name);
	});
	for (let at = 0; at < records.length; at++) {
		const { op, data } = records[at]!;
		if (op !== QUERY || data.length < 13) continue;
		try {
			const parts = records.slice(at, at + querySpan(records, at));
			const flags = viewOf(data).getUint16(0, true);
			const name = countedText(data, 10);
			const range = rangeOf(names, tab, name);
			const list = lists.get(listOf(parts));
			let source: XlsQuerySource = { type: 'other' };
			try {
				source = readSource(parts);
			} catch (error) {
				if (!(error instanceof RangeError)) throw error;
			}
			out.push({
				name,
				...(range ? { range } : {}),
				source,
				headerRow: (flags & HEADERS) !== 0,
				rowNumbers: (flags & ROW_NUMBERS) !== 0,
				refreshOnOpen: (flags & ON_OPEN) !== 0,
				...(list !== undefined ? { list } : {}),
			});
		} catch (error) {
			if (!(error instanceof RangeError)) throw error;
		}
	}
	return out;
}

/** Number of the list a query belongs to, or 0. */
export function listOf(parts: readonly XlsRec[]): number {
	const columns = parts.find(({ op }) => op === COLUMNS);
	return columns && columns.data.length >= 44 ? viewOf(columns.data).getUint32(40, true) : 0;
}

/** A column of a query as `QSIF` has it. */
export interface QueryColumn {
	id: number;
	/** Number of the field of the list. */
	field: number;
	/** A column that the user added next to the query. */
	added: boolean;
	name: string;
	flags: number;
}

export function readColumns(parts: readonly XlsRec[]): QueryColumn[] {
	return parts.filter(({ op }) => op === COLUMN).map(({ data }) => {
		if (data.length < 19) refuse('malformed-records');
		const view = viewOf(data);
		const flags = view.getUint32(4, true);
		return { id: view.getUint32(8, true), field: view.getUint32(12, true), added: (flags & 1) !== 0, name: countedText(data, 16), flags };
	});
}

/** `QSIR` and `QSIF`: the cells of the query without a total row, and its columns. */
export function columnRecords(range: XlsRange, columns: readonly QueryColumn[], headers: boolean, list: number): XlsRec[] {
	const head = new ByteWriter().u16(COLUMNS).u16(1).u16(range.firstRow).u16(range.lastRow).u16(range.firstCol).u16(range.lastCol);
	head.u16(28).u16(12).u16(list ? 7 : 0).u16(headers ? 0x0200 : 0).u32(0).u32(columns.length).u32(0);
	head.u32(Math.max(0, ...columns.map(({ id }) => id)) + 1).u16(0).u16(columns.filter(({ added }) => added).length).u32(list);
	return [
		rec(COLUMNS, head.done()),
		...columns.map(({ id, field, name, flags }) =>
			rec(COLUMN, new ByteWriter().u16(COLUMN).u16(0).u32(flags).u32(id).u32(field).bytes(counted(name)).done())),
	];
}

const checkText = (value: unknown, empty = false): string =>
	typeof value === 'string' && (empty || value) && value.length <= MAX_TEXT && !value.includes('\0') ? value : refuse('invalid-query-source');

function chunks(text: string): string[] {
	const out: string[] = [];
	for (let at = 0; at < text.length; at += CHUNK) out.push(text.slice(at, at + CHUNK));
	return out;
}

const single = (value: string | undefined, fallback: string): number => {
	const text = value ?? fallback;
	if (typeof text !== 'string' || text.length !== 1 || text.charCodeAt(0) > 0xff) refuse('invalid-query-source');
	return text.charCodeAt(0);
};

function textRecord(source: XlsQuerySource & { type: 'text' }): XlsRec {
	const { delimiters = { tab: true }, codePage, startLine = 1, qualifier = '"' } = source;
	const path = checkText(source.path);
	if (path.length > 255 || !Number.isInteger(startLine) || startLine < 1 || startLine > MAX_TEXT) refuse('invalid-query-source');
	const page = codePage === undefined ? SYSTEM_PAGE : Number(Object.keys(CODE_PAGES).find((key) => CODE_PAGES[Number(key)] === codePage) ?? refuse('invalid-query-source'));
	let marks = (delimiters.tab ? 1 : 0) | (delimiters.space ? 2 : 0) | (delimiters.comma ? 4 : 0) | (delimiters.semicolon ? 8 : 0);
	if (delimiters.other) marks |= 16 | (single(delimiters.other, '') << 8);
	if (source.joinDelimiters) marks |= 32;
	if (qualifier !== '"') marks |= qualifier === "'" ? 0x40 : qualifier === '' ? 0x80 : refuse('invalid-query-source');
	const out = new ByteWriter().u16(TEXT_IMPORT).u16(0).u16(0x8007 | (page << 5)).u16(0).u32(startLine).u32(marks).u32(1);
	out.u8(single(source.decimal, '.')).u8(single(source.thousands, ','));
	// One column format, General, which holds for all columns.
	return rec(TEXT_IMPORT, out.u32(0).u32(0).bytes(counted(path)).done());
}

export interface QuerySettings {
	name: string;
	headerRow: boolean;
	refreshOnOpen: boolean;
	overwrite: boolean;
	/** With the row for a list. */
	list: boolean;
}

/** The records of a new query, those of its columns apart. */
export function queryRecords(source: XlsQuerySource, settings: QuerySettings): XlsRec[] {
	const { name, headerRow, refreshOnOpen, overwrite, list } = settings;
	const flags = 0x0208 | (headerRow ? HEADERS : 0) | (refreshOnOpen ? ON_OPEN : 0) | (overwrite ? OVERWRITE : SHRINK);
	const title = counted(name);
	const head = rec(QUERY, new ByteWriter().u16(flags).u16(0).u16(0x12).u32(0).bytes(title).u16(0).done());
	const settingsOf = (kind: number, commands: number, connections: number): XlsRec =>
		rec(PARAMETERS, new ByteWriter().u16(kind).u16(0).u16(commands).u32(0).u16(connections).done());
	const tag = rec(TAG, new ByteWriter().u16(TAG).u16(0).u32(0).u32(list ? 0x13 : 3).u16(0).u16(0x10).bytes(title).u16(0).done());
	const extension = (values: readonly number[]): XlsRec => {
		const out = new ByteWriter().u16(EXTENSION).u16(0);
		for (const value of values) out.u16(value);
		return rec(EXTENSION, out.done());
	};
	const texts = (values: readonly string[]): XlsRec[] => values.map((value) => rec(TEXT_PART, counted(value)));
	switch (source.type) {
		case 'text':
			return [head, settingsOf(6, 0, 0), tag, extension([6, 0, 0, 1, 0x0400, 0, 0, 0, 0, 0, 0, 0]), textRecord(source)];
		case 'web': {
			const url = chunks(checkText(source.url));
			return [head, settingsOf(0x0144, url.length, 0), ...texts(url), tag, extension([4, 0, 0x20, 0, 0x0400, 0, 0, 0, 0, 0, 3, 0])];
		}
		case 'odbc': {
			const command = chunks(checkText(source.command));
			const connection = chunks(checkText(source.connection).replace(/^odbc;/i, ''));
			return [
				head, settingsOf(0x19, command.length, connection.length), ...texts(command), ...texts(connection), tag,
				extension([1, 0, 0, 0, 0x0400, 0, 0, 0, 0, 0, 0, 0]),
			];
		}
		case 'oledb': {
			const command = chunks(checkText(source.command));
			const connection = chunks(checkText(source.connection).replace(/^oledb;/i, ''));
			return [
				head, settingsOf(0x15, command.length, 0), ...texts(command), tag,
				extension([5, 1, 2, 0, 0x0400, 0, 0, 1, 0, 0, 0, 0]),
				rec(OLEDB, new ByteWriter().u16(OLEDB).u16(0).u16(0).u16(connection.length).u32(0).done()),
				...connection.map((part) => rec(OLEDB_PART, new ByteWriter().u16(OLEDB_PART).u16(0).bytes(counted(part)).done())),
			];
		}
		default:
			return refuse('invalid-query-source');
	}
}

/** Settings of a stored query that matter for a refresh. */
export function queryFlags(data: Uint8Array): { headerRow: boolean; rowNumbers: boolean; overwrite: boolean; moveCells: boolean; fill: boolean; formatted: boolean } {
	const flags = viewOf(data).getUint16(0, true);
	return {
		headerRow: (flags & HEADERS) !== 0, rowNumbers: (flags & ROW_NUMBERS) !== 0, overwrite: (flags & OVERWRITE) !== 0, moveCells: (flags & SHRINK) !== 0,
		fill: (flags & FILL) !== 0, formatted: (flags & FORMATTED) !== 0,
	};
}

/** Name in a `QSI` record. */
export const queryName = (data: Uint8Array): string => countedText(data, 10);
