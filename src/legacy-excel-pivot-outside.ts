/**
 * Pivot tables on data outside the workbook: cells of another workbook (`DConRef` and
 * `DConName` with a path, MS-XLS 2.4.84 and 2.4.86) and external queries (`DBQUERY`,
 * 2.1.7.20.3). The data comes from the caller; nothing is opened or connected here.
 *
 * @module legacy-excel-pivot-outside
 */
import type { XlsLinkedWorkbook } from './legacy-excel-calc-links.js';
import { bookName, decodeBookPath, encodeBookPath } from './legacy-excel-external-books.js';
import type { XlsLocaleInput } from './legacy-excel-locale.js';
import type { XlsPivotCube } from './legacy-excel-pivot-cube.js';
import type { PivotItem } from './legacy-excel-pivot-items.js';
import type { Item } from './legacy-excel-pivot-source.js';
import { ByteWriter, needsWide, refuse } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue, XlsRange } from './legacy-excel-workbook-types.js';

const QUERY = 0x00dc;
const STRING = 0x00cd;
const CONTINUE = 0x003c;
const ERRORS: ReadonlySet<unknown> = new Set(Object.values(BIFF_ERRORS));
/** Longest piece of a query or connection text; Excel splits longer ones. */
const PIECE = 127;

/** Data for a pivot table whose source this package does not read. */
export interface XlsPivotData {
	/**
	 * Rows of an external query or of a range in another workbook: first the names of the fields, then
	 * one row for each record. A `Date` is taken by its local date and time.
	 */
	data?: readonly (readonly (XlsCellValue | Date)[])[];
	/**
	 * Results for a table on an OLAP cube, which this package neither queries nor adds up. Without them
	 * such a table is refused with `pivot-cube-needs-cells`.
	 */
	cube?: XlsPivotCube;
	/** Gives the workbook that a source or a consolidated range lies in, by its path. */
	externalWorkbook?: (path: string) => XlsLinkedWorkbook | undefined;
	/**
	 * Regional settings for the captions of groups: names of months, short dates and decimals. Without
	 * them new groups have English captions and groups of the file keep theirs.
	 */
	locale?: XlsLocaleInput;
}

/** A query on a database through ODBC. This package never runs it; the rows come with `data`. */
export interface XlsPivotQueryInput {
	/** Text of the query, such as `SELECT * FROM Sales`. */
	query: string;
	/** ODBC connection, such as `DSN=Sales;` or `Driver={…};DBQ=…;`. */
	connection: string;
}

/** Place of a source in another workbook. */
export interface OutsidePlace {
	workbook: string;
	sheet?: string;
}

/** Splits `DConFile` of another workbook: `path[Book.xls]Sheet`, or only a path for a name of the whole workbook. */
export function outsidePlace(file: string): OutsidePlace | undefined {
	if (file[0] !== '\u0001') return undefined;
	const match = /^(\u0001[^[]*)\[([^\]]+)\](.*)$/su.exec(file);
	const workbook = decodeBookPath(match ? match[1]! + match[2]! : file);
	return workbook ? { workbook, ...(match?.[3] ? { sheet: match[3] } : {}) } : undefined;
}

/** `DConFile` for a sheet, or without one for a name of the whole workbook. */
export function outsideFile({ workbook, sheet }: OutsidePlace): string {
	const raw = encodeBookPath(workbook);
	if (sheet === undefined) return raw;
	if (!sheet || typeof sheet !== 'string' || sheet.length > 31 || /[\u0000-\u001f:\\/?*[\]]/.test(sheet)) refuse('invalid-sheet-name');
	const file = bookName(workbook);
	return `${raw.slice(0, raw.length - file.length)}[${file}]${sheet}`;
}

/** Text and connection of an external query. A record set given by a program has neither. */
export function readQuery(items: readonly Item[], at: number): { query?: string; connection?: string } {
	const head = items[at];
	if (head?.op !== QUERY || head.data.length < 12) return {};
	const r = new ByteReader(head.data);
	const flags = r.u16();
	r.skip(2);
	const query = r.u16();
	r.skip(4);
	const connection = r.u16();
	let next = at + 1;
	const text = (count: number): string => {
		let out = '';
		for (let i = 0; i < count && items[next]; ) {
			const { op, data } = items[next]!;
			next++;
			if (op === CONTINUE) continue;
			if (op !== STRING || data.length < 3) break;
			const s = new ByteReader(data);
			const length = s.u16();
			const wide = (s.u8() & 1) !== 0;
			out += length * (wide ? 2 : 1) <= s.remaining ? s.chars(length, wide) : '';
			i++;
		}
		return out;
	};
	const command = text(query);
	const link = flags & 8 ? text(connection) : '';
	return { ...(command ? { query: command } : {}), ...(link ? { connection: link } : {}) };
}

/** `DBQUERY` for a query through ODBC. */
export function queryRecords({ query, connection }: XlsPivotQueryInput): Item[] {
	const pieces = (text: string): string[] => {
		if (typeof text !== 'string' || !text || text.length > 32000 || /[\u0000]/.test(text)) refuse('invalid-pivot-source');
		return text.match(new RegExp(`[^]{1,${PIECE}}`, 'g'))!;
	};
	const [command, link] = [pieces(query), pieces(typeof connection === 'string' ? connection.replace(/^ODBC;/i, '') : connection)];
	// `dbt` ODBC, `fOdbcConn` and `fSql`.
	const head = [0x19, 0, command.length, 0, 0, link.length].reduce((out, value) => out.u16(value), new ByteWriter());
	return [
		{ op: QUERY, data: head.done() },
		...[...command, ...link].map((text) => {
			const wide = needsWide(text);
			return { op: STRING, data: new ByteWriter().u16(text.length).u8(wide ? 1 : 0).chars(text, wide).done() };
		}),
	];
}

/** The caller's rows as items, the header row first. */
export function dataRows(data: NonNullable<XlsPivotData['data']>): PivotItem[][] {
	const bad = (): never => refuse('invalid-pivot-data');
	if (!Array.isArray(data) || data.length < 2) bad();
	if (data.length > 65536) refuse('pivot-source-too-large');
	const width = data[0]?.length ?? 0;
	if (!width || width > 256) bad();
	return data.map((row) => {
		if (!Array.isArray(row) || row.length !== width) bad();
		return Array.from(row as readonly (XlsCellValue | Date | undefined)[], (value): PivotItem => {
			if (value === null || value === undefined || typeof value === 'boolean') return value ?? null;
			if (typeof value === 'number') return Number.isFinite(value) ? value : bad();
			if (typeof value === 'string') return value.length <= 255 ? value : bad();
			if (value instanceof Date) {
				const time = Date.UTC(value.getFullYear(), value.getMonth(), value.getDate(), value.getHours(), value.getMinutes(), value.getSeconds());
				const date = time / 86400000 + 25569;
				return date >= 1 && date < 2958466 ? { date } : bad();
			}
			return ERRORS.has(value.error) ? { error: value.error } : bad();
		});
	});
}

/** The range that a name of another workbook stands for, by its formula. */
export function linkedName(book: XlsLinkedWorkbook, name: string, sheet: string | undefined, parse: (formula: string) => { sheet: string; range: XlsRange } | undefined): { sheet: string; range: XlsRange } {
	const fold = (text: string): string => text.toLowerCase();
	const owner = sheet === undefined ? undefined : book.sheets.findIndex((item) => fold(item.name) === fold(sheet));
	const found = book.names?.find((item) => fold(item.name) === fold(name) && item.localSheet === owner);
	if (!found?.formula) return refuse('name-not-found');
	return parse(found.formula) ?? refuse('pivot-source-not-supported');
}
