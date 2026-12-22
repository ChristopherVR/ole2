/**
 * Reads the definition of pivot tables (MS-XLS 2.1.7.20.3 and 2.1.7.12) and changes where
 * they take their data from. Their items, cached records and formats stay as they are:
 * Excel rebuilds them when it refreshes the table.
 *
 * @module legacy-excel-pivots
 */
import {
	ByteWriter,
	needsWide,
	refuse,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type {
	XlsPivotField,
	XlsPivotFunction,
	XlsPivotSource,
	XlsPivotTable,
	XlsPivotValue,
	XlsRange,
	XlsWorkbook,
} from './legacy-excel-workbook-types.js';

const STREAM_ID = 0x00d5;
const SOURCE_KIND = 0x00e3;
const RANGE = 0x0051;
const NAMED = 0x0052;
const BUILTIN = 0x01b5;
const VIEW = 0x00b0;
const FIELD = 0x00b1;
const VALUE = 0x00c5;
const AXIS = 0x00b4;
const PAGES = 0x00b6;
/** Records of a cache stream. */
const CACHE = 0x00c6;
const CACHE_FIELD = 0x00c7;
/** `fRefreshOnLoad` in the flags of `SXDB`. */
const REFRESH = 0x04;
/** Position of the data fields among the fields of an axis. */
const VALUES = -2;

const FUNCTIONS: readonly XlsPivotFunction[] = [
	'sum',
	'count',
	'average',
	'max',
	'min',
	'product',
	'countNumbers',
	'stdDev',
	'stdDevP',
	'var',
	'varP',
];

/** Where the pivot table takes its data from now on. */
export interface XlsPivotTableInput {
	/** Cells including the header row, or a defined name. */
	source?: { range: XlsRange; sheet: string } | { name: string };
	/** Rebuild the table when Excel opens the file. Default when `source` is given: true. */
	refreshOnLoad?: boolean;
}

/** A record, however the caller stores it. */
interface Item {
	op: number;
	data: Uint8Array;
}

interface PivotCache {
	/** Name of the cache's stream in the `_SX_DB_CUR` storage. */
	stream: string;
	source: XlsPivotSource;
	/** Index of the record that names the source, or -1. */
	record: number;
	/** Fields of the source data; calculated and grouping fields follow them. */
	sourceFields: number;
	fields: string[];
	refreshOnLoad: boolean;
}

/** Reads a stream of the `_SX_DB_CUR` storage. */
export type PivotStreams = (name: string) => Uint8Array | undefined;

/** `XLUnicodeStringNoCch`. */
function characters(r: ByteReader, count: number): string {
	const wide = (r.u8() & 1) !== 0;
	return count * (wide ? 2 : 1) > r.remaining ? '' : r.chars(count, wide);
}

const INTERNAL = '\u0002';

function readSource(kind: number, item: Item | undefined): XlsPivotSource {
	if (kind !== 1 || !item) return { type: kind === 4 ? 'consolidation' : kind === 2 ? 'query' : 'other' };
	const r = new ByteReader(item.data);
	if (item.op === RANGE) {
		const [firstRow, lastRow, firstCol, lastCol] = [r.u16(), r.u16(), r.u8(), r.u8()];
		const file = characters(r, r.u16());
		if (file[0] !== INTERNAL) return { type: 'other' };
		return { type: 'range', sheet: file.slice(1), range: { firstRow, lastRow, firstCol, lastCol } };
	}
	if (item.op !== NAMED) return { type: 'other' };
	const name = characters(r, r.u16());
	const length = r.u16();
	if (!length) return { type: 'name', name };
	const file = characters(r, length);
	return file[0] === INTERNAL ? { type: 'name', name, sheet: file.slice(1) } : { type: 'other' };
}

function readCache(items: readonly Item[], at: number, streams: PivotStreams): PivotCache {
	const id = new ByteReader(items[at]!.data).u16();
	const cache: PivotCache = {
		stream: id.toString(16).toUpperCase().padStart(4, '0'),
		source: { type: 'other' },
		record: -1,
		sourceFields: 0,
		fields: [],
		refreshOnLoad: false,
	};
	const kind = items[at + 1];
	if (kind?.op === SOURCE_KIND) {
		const next = items[at + 2];
		const named = next && [RANGE, NAMED, BUILTIN].includes(next.op) ? next : undefined;
		cache.source = readSource(new ByteReader(kind.data).u16(), named);
		if (named) cache.record = at + 2;
	}
	const bytes = streams(cache.stream);
	if (!bytes) return cache;
	const r = new ByteReader(bytes);
	while (r.remaining >= 4) {
		const [op, size] = [r.u16(), r.u16()];
		if (size > r.remaining) break;
		const data = new ByteReader(bytes.subarray(r.pos, r.pos + size));
		r.skip(size);
		if (op === CACHE && size >= 20) {
			data.skip(6);
			cache.refreshOnLoad = (data.u16() & REFRESH) !== 0;
			data.skip(4);
			cache.sourceFields = data.u16();
		} else if (op === CACHE_FIELD) {
			data.skip(14);
			cache.fields.push(characters(data, data.u16()));
		} else if (op === 0x00c8 || op === 0x000a) break;
	}
	return cache;
}

function readCaches(globals: readonly Item[], streams: PivotStreams): PivotCache[] {
	// Damaged files can name one stream many times; it is read once.
	const known = new Map<string, Uint8Array | undefined>();
	const once: PivotStreams = (name) => {
		if (known.has(name)) return undefined;
		const bytes = streams(name);
		known.set(name, bytes);
		return bytes;
	};
	return globals.flatMap((item, at) => (item.op === STREAM_ID ? [readCache(globals, at, once)] : []));
}

interface View {
	cache: number;
	table: XlsPivotTable;
}

function readViews(records: readonly Item[], caches: readonly PivotCache[]): View[] {
	const views: View[] = [];
	let axes: ('rows' | 'columns')[] = [];
	let count = 0;
	for (const { op, data } of records) {
		const r = new ByteReader(data);
		if (op === VIEW) {
			if (data.length < 46) continue;
			const [firstRow, lastRow, firstCol, lastCol] = [r.u16(), r.u16(), r.u16(), r.u16()];
			r.skip(6);
			const cache = r.u16();
			r.skip(2);
			const valuesAxis = r.u16();
			r.skip(2);
			count = r.u16();
			const [rows, columns] = [r.u16(), r.u16()];
			axes = [...(rows ? (['rows'] as const) : []), ...(columns ? (['columns'] as const) : [])];
			r.skip(2);
			const values = r.u16();
			r.skip(8);
			const [nameLength, dataLength] = [r.u16(), r.u16()];
			const name = characters(r, nameLength);
			views.push({
				cache,
				table: {
					name,
					range: { firstRow, lastRow, firstCol, lastCol },
					source: caches[cache]?.source ?? { type: 'other' },
					refreshOnLoad: caches[cache]?.refreshOnLoad ?? false,
					fields: [],
					rows: [],
					columns: [],
					pages: [],
					values: [],
					...(values > 1
						? { valuesAxis: valuesAxis & 2 ? ('columns' as const) : ('rows' as const) }
						: {}),
				},
			});
			if (dataLength > r.remaining) count = 0;
			continue;
		}
		const view = views.at(-1);
		if (!view) continue;
		const { table } = view;
		const name = (index: number): string =>
			table.fields[index]?.name ?? caches[view.cache]?.fields[index] ?? '';
		if (op === FIELD && table.fields.length < count) {
			const axis = r.u16();
			r.skip(6);
			const length = r.u16();
			const field: XlsPivotField = {
				name: caches[view.cache]?.fields[table.fields.length] ?? '',
				used: (axis & 0x0f) !== 0,
			};
			if (length !== 0xffff) field.caption = characters(r, length);
			table.fields.push(field);
		} else if (op === AXIS) {
			const axis = axes.shift();
			while (axis && r.remaining >= 2) {
				const index = r.i16();
				if (index !== VALUES) table[axis].push(name(index));
			}
		} else if (op === PAGES) {
			while (r.remaining >= 6) {
				table.pages.push(name(r.u16()));
				r.skip(4);
			}
		} else if (op === VALUE && data.length >= 14) {
			const [field, kind] = [r.u16(), r.u16()];
			r.skip(8);
			const length = r.u16();
			const value: XlsPivotValue = {
				name: length === 0xffff ? name(field) : characters(r, length),
				field: name(field),
				function: FUNCTIONS[kind] ?? 'sum',
			};
			table.values.push(value);
		}
	}
	return views;
}

/** Whether a record is part of what `readPivotTables` decodes. */
export const isPivotRecord = (op: number): boolean =>
	[STREAM_ID, SOURCE_KIND, RANGE, NAMED, BUILTIN, VIEW, FIELD, VALUE, AXIS, PAGES].includes(op);

/** Pivot tables of every sheet, by the records of the globals and of each tab. */
export function readPivotTables(
	globals: readonly Item[],
	sheets: readonly (readonly Item[])[],
	streams: PivotStreams,
): XlsPivotTable[][] {
	if (!sheets.some((records) => records.some((record) => record.op === VIEW))) return sheets.map(() => []);
	const caches = readCaches(globals, streams);
	return sheets.map((records) => readViews(records, caches).map((view) => view.table));
}

const sameText = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

/** Header texts of a source range. Excel needs one for every column. */
function headers(workbook: XlsWorkbook, sheet: string, range: XlsRange): string[] {
	const cells = workbook.sheets.find((item) => sameText(item.name, sheet))!.cells;
	const found = new Map(
		cells.filter((cell) => cell.row === range.firstRow).map((cell) => [cell.col, cell.value]),
	);
	return Array.from({ length: range.lastCol - range.firstCol + 1 }, (_, i) => {
		const value = found.get(range.firstCol + i);
		if (value === undefined || value === null || value === '') return refuse('pivot-header-missing');
		return typeof value === 'object' ? value.error : String(value).toUpperCase();
	});
}

function sourceRecord(workbook: XlsWorkbook, source: NonNullable<XlsPivotTableInput['source']>): Item {
	if ('name' in source) {
		const known = workbook.names.find(
			(item) => item.localSheet === undefined && sameText(item.name, source.name),
		);
		if (!known) refuse('name-not-found');
		const wide = needsWide(known.name);
		const out = new ByteWriter().u16(known.name.length).u8(wide ? 1 : 0).chars(known.name, wide);
		return { op: NAMED, data: out.u16(0).done() };
	}
	const { firstRow, lastRow, firstCol, lastCol } = source.range;
	const whole = [firstRow, lastRow, firstCol, lastCol].every(Number.isInteger);
	if (!whole || firstRow < 0 || firstCol < 0 || lastRow > 65535 || lastCol > 255) refuse('invalid-range');
	// A header row and at least one row of data.
	if (lastRow <= firstRow || lastCol < firstCol) refuse('invalid-range');
	const sheet = workbook.sheets.find((item) => sameText(item.name, source.sheet));
	if (sheet?.kind !== 'worksheet') refuse('sheet-not-found');
	const wide = needsWide(sheet.name);
	const out = new ByteWriter().u16(firstRow).u16(lastRow).u8(firstCol).u8(lastCol);
	out.u16(sheet.name.length + 1).u8(wide ? 1 : 0).chars(INTERNAL + sheet.name, wide);
	return { op: RANGE, data: out.done() };
}

/** Changes the cache of a pivot table; tables that share the cache change with it. */
export function editPivotTable(
	workbook: XlsWorkbook,
	globals: XlsRec[],
	records: readonly XlsRec[],
	name: string,
	input: XlsPivotTableInput,
	streams: PivotStreams,
): { stream: string; bytes: Uint8Array } {
	const caches = readCaches(globals, streams);
	const view = readViews(records, caches).find((item) => sameText(item.table.name, name));
	if (!view) refuse('pivot-table-not-found');
	const cache = caches[view.cache];
	const old = cache && streams(cache.stream);
	if (!cache || !old || !cache.fields.length) refuse('pivot-cache-not-supported');
	if (input.source) {
		if (cache.record < 0) refuse('pivot-source-not-supported');
		const record = sourceRecord(workbook, input.source);
		if (!('name' in input.source)) {
			const titles = headers(workbook, input.source.sheet, input.source.range);
			const missing = view.table.fields
				.slice(0, cache.sourceFields)
				.some((field) => field.used && !titles.includes(field.name.toUpperCase()));
			if (missing) refuse('pivot-field-not-in-source');
		}
		globals[cache.record] = record;
	}
	const bytes = new Uint8Array(old);
	const refresh = input.refreshOnLoad ?? (input.source ? true : cache.refreshOnLoad);
	const flags = 4 + 6;
	if (viewOf(bytes).getUint16(0, true) !== CACHE) refuse('pivot-cache-not-supported');
	bytes[flags] = refresh ? bytes[flags]! | REFRESH : bytes[flags]! & ~REFRESH;
	return { stream: cache.stream, bytes };
}
