/**
 * Reads the definition of pivot tables (MS-XLS 2.1.7.20.3 and 2.1.7.12) and changes where
 * they take their data from. Their items, cached records and formats stay as they are:
 * Excel rebuilds them when it refreshes the table.
 *
 * @module legacy-excel-pivots
 */
import {
	rec,
	refuse,
	viewOf,
	XlsRefusal,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { axisItems, readPivotCache, type PivotCacheData } from './legacy-excel-pivot-cache.js';
import { calculatedText } from './legacy-excel-pivot-formula-codec.js';
import type { FieldGroup } from './legacy-excel-pivot-groups.js';
import { describeCube } from './legacy-excel-pivot-cube.js';
import type { XlsPivotCubeSource } from './legacy-excel-pivot-cube-source.js';
import { itemName, type PivotItem } from './legacy-excel-pivot-items.js';
import { readNewer } from './legacy-excel-pivot-newer.js';
import { sortValue, type PivotSort } from './legacy-excel-pivot-rules.js';
import {
	ADDL,
	ALL_ITEMS,
	FIELD_BITS,
	NEXT,
	PIVOT_OPS,
	PREVIOUS,
	isCube,
	axisFields,
	readPivotView,
	viewRanges,
	type PivotView,
} from './legacy-excel-pivot-view.js';
import { readQuery, type XlsPivotData, type XlsPivotQueryInput } from './legacy-excel-pivot-outside.js';
import {
	characters,
	CONSOLIDATED,
	describeConsolidation,
	readSource,
	SOURCE_OPS,
	sourceRecord,
	type Item,
	type XlsConsolidationInput,
	type XlsPivotSourceCells,
} from './legacy-excel-pivot-source.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type {
	XlsCellValue,
	XlsPivotField,
	XlsPivotFieldInput,
	XlsPivotFunction,
	XlsPivotGroup,
	XlsPivotShow,
	XlsPivotSource,
	XlsPivotTable,
	XlsPivotValue,
	XlsPivotValueInput,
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

export const PIVOT_FUNCTIONS: readonly XlsPivotFunction[] = [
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

/** Calculations of `SXDI.df`. */
export const PIVOT_SHOW: readonly (XlsPivotShow | undefined)[] = [
	undefined,
	'difference',
	'percentOf',
	'percentDifference',
	'runningTotal',
	'percentOfRow',
	'percentOfColumn',
	'percentOfTotal',
	'index',
];

/**
 * What to change in a pivot table. With only `source` and `refreshOnLoad`, the cells keep their
 * old results until Excel opens the file; any other setting rebuilds them from the source cells.
 */
export interface XlsPivotTableInput extends XlsPivotData {
	/**
	 * Cells including the header row, a defined name, several ranges to consolidate or an external query.
	 * A table on another workbook or a query needs `data` or `externalWorkbook` to be built.
	 */
	source?: XlsPivotSourceCells | XlsConsolidationInput | XlsPivotQueryInput;
	/** Rebuild the table when Excel opens the file. Default when `source` is given: true. */
	refreshOnLoad?: boolean;
	/** Names of the fields on an axis, from the outside in. They replace the fields that were there. */
	rows?: readonly string[];
	columns?: readonly string[];
	/** Fields above the table that filter it, with the only item to show; `null` shows all. */
	pages?: readonly (string | { field: string; item?: XlsCellValue })[];
	/** The summaries. */
	values?: readonly XlsPivotValueInput[];
	/** Where several summaries are listed. */
	valuesAxis?: 'rows' | 'columns';
	/** `rows` is the last column, with a total for every row; `columns` is the last row. */
	grandTotals?: { rows?: boolean; columns?: boolean };
	/** Settings of fields, by name. */
	fields?: Readonly<Record<string, XlsPivotFieldInput>>;
	/** Formulas over the sums of other fields, by the name of the new field; `null` removes one. */
	calculatedFields?: Readonly<Record<string, string | null>>;
	/**
	 * Turn a table that Excel 2007 or later made into one of Excel 97-2003, at the cost of what only
	 * the later versions have: its style, compact layout and newer filters. Applies to all tables on
	 * the same data. Without it these settings are kept.
	 */
	classic?: boolean;
}

/** A new pivot table. `row` and `col` are its top left cell; page fields go above it. */
export interface XlsNewPivotTableInput extends Omit<XlsPivotTableInput, 'source'> {
	name: string;
	/** Also an OLAP cube, with its results in `cube`. Every table on a cube has data of its own, as in Excel. */
	source: NonNullable<XlsPivotTableInput['source']> | XlsPivotCubeSource;
	row: number;
	col: number;
	values: readonly XlsPivotValueInput[];
}

/** Whether an input needs the cells of the table to be written again. */
export const rebuildsPivot = (input: XlsPivotTableInput): boolean =>
	(input.source !== undefined && input.source !== null && ('ranges' in input.source || 'query' in input.source)) ||
	Object.entries(input).some(([key, value]) => key !== 'source' && key !== 'refreshOnLoad' && value !== undefined);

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
	bytes?: Uint8Array;
}

/** Reads a stream of the `_SX_DB_CUR` storage. */
export type PivotStreams = (name: string) => Uint8Array | undefined;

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
		const type = new ByteReader(kind.data).u16();
		cache.source = type === CONSOLIDATED ? describeConsolidation(items, at + 2) : type === 2 ? { type: 'query', ...readQuery(items, at + 2) } : readSource(type, named);
		if (named) cache.record = at + 2;
	}
	const bytes = streams(cache.stream);
	if (!bytes) return cache;
	cache.bytes = bytes;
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
				function: PIVOT_FUNCTIONS[kind] ?? 'sum',
			};
			table.values.push(value);
		}
	}
	return views;
}

/** Whether a record is part of what `readPivotTables` decodes. */
export const isPivotRecord = (op: number): boolean =>
	op === STREAM_ID || op === SOURCE_KIND || op === 0x00dc || SOURCE_OPS.has(op) || PIVOT_OPS.has(op);

function attempt<T>(run: () => T): T | undefined {
	try {
		return run();
	} catch (error) {
		if (error instanceof XlsRefusal) return undefined;
		throw error;
	}
}

const plain = (value: PivotItem | undefined): XlsCellValue | undefined =>
	typeof value === 'object' && value && 'date' in value ? value.date : value;

function groupOf({ base, items, range, map }: FieldGroup, cache: PivotCacheData): XlsPivotGroup {
	const field = cache.fields[base]!;
	if (range) {
		const { kind, start, end, step, autoStart, autoEnd } = range;
		return {
			field: field.name,
			...(kind === 'numbers' ? {} : { period: kind }),
			...(kind === 'numbers' || step !== 1 ? { every: step } : {}),
			...(autoStart ? {} : { start }),
			...(autoEnd ? {} : { end }),
		};
	}
	const groups: Record<string, XlsCellValue[]> = {};
	items.forEach((caption, index) => {
		const members = field.items!.filter((_, i) => map[i] === index);
		// A value in no group stands for itself.
		if (typeof caption !== 'string' || (members.length === 1 && members[0] === caption)) return;
		Object.defineProperty(groups, caption, {
			value: members.map((item) => plain(item)!),
			enumerable: true,
			configurable: true,
			writable: true,
		});
	});
	return { field: field.name, groups };
}

/** Settings that `readViews` leaves out, as far as the table can be decoded in full. */
function describe(
	table: XlsPivotTable,
	view: PivotView,
	cache: PivotCacheData | undefined,
	formats: (id: number) => string,
): void {
	const item = (field: number, at: number): XlsCellValue | undefined => {
		const entry = view.fields[field]?.items?.[at];
		const owner = cache?.fields[field];
		return entry && owner && plain(axisItems(owner)?.[entry.cache]);
	};
	const names = cache?.fields.map((field) => field.name) ?? [];
	const { pages, values } = view;
	const [rows, columns] = [axisFields(view, view.rows), axisFields(view, view.columns)];
	const newer = attempt(() => readNewer(view));
	const sortedAt = (sort: PivotSort): { by: string; at?: Record<string, XlsCellValue> } => {
		const places = sort.rule.filters.filter(({ field, items }) => field >= 0 && items.length === 1);
		const at = places.map(({ field, items }) => [names[field] ?? '', item(field, view.fields[field]!.items!.indexOf(items[0]!)) ?? null] as const);
		return { by: values[sortValue(sort)]?.name ?? '', ...(cache ? { at: Object.fromEntries(at) } : {}) };
	};
	view.fields.forEach((field, index) => {
		const out = table.fields[index]!;
		const by = (at: number): string => values[at]?.name ?? '';
		const source = cache?.fields[index];
		if (source?.group && cache) out.group = groupOf(source.group, cache);
		if (source?.calculated) {
			const formula = calculatedText(source.calculated, names);
			if (formula !== undefined) out.formula = formula;
		}
		if (source?.formulas) {
			const items = source.items!.map(itemName);
			out.calculatedItems = Object.fromEntries(
				source.formulas.map(({ item, formula }) => [items[item]!, calculatedText(formula, items) ?? '']),
			);
		}
		if (rows.includes(index)) {
			if (field.flags & FIELD_BITS.outline) {
				out.layout = 'outline';
				out.subtotalsAtTop = (field.flags & FIELD_BITS.subtotalsAtTop) !== 0;
			}
			if (field.flags & FIELD_BITS.blankRow) out.blankLines = true;
		}
		const sort = newer?.sorts.find((entry) => entry.field === index);
		if (sort) out.sort = { order: sort.up ? 'ascending' : 'descending', ...sortedAt(sort) };
		else if (field.flags & FIELD_BITS.autoSort)
			out.sort = {
				order: field.flags & FIELD_BITS.ascending ? 'ascending' : 'descending',
				...(field.sortBy >= 0 ? { by: by(field.sortBy) } : {}),
			};
		const hidden = (field.items ?? []).flatMap((entry, at) => {
			const value = entry.hidden ? item(index, at) : undefined;
			return value === undefined ? [] : [value];
		});
		if (hidden.length) out.hidden = hidden;
		if (field.flags & FIELD_BITS.autoShow && field.showBy >= 0)
			out.top = {
				count: field.flags >>> 24,
				by: by(field.showBy),
				...(field.flags & FIELD_BITS.top ? {} : { bottom: true }),
			};
		const placed = rows.includes(index) || columns.includes(index);
		if (placed && field.subtotals !== 1)
			out.subtotals = field.subtotals ? PIVOT_FUNCTIONS.filter((_, at) => field.subtotals & (2 << at)) : false;
	});
	values.forEach(({ show, baseField, baseItem, numFmt }, i) => {
		const out = table.values[i];
		if (!out) return;
		const code = formats(numFmt);
		if (code !== 'General') out.numFmt = code;
		const type = PIVOT_SHOW[show];
		if (!type) return;
		out.showAs = { type };
		if (show > 4) return;
		out.showAs.field = table.fields[baseField]?.name ?? '';
		if (show === 4) return;
		const base =
			baseItem === PREVIOUS || baseItem === NEXT
				? { relative: baseItem === PREVIOUS ? ('previous' as const) : ('next' as const) }
				: item(baseField, baseItem);
		if (base !== undefined) out.showAs.item = base;
	});
	const chosen = pages.flatMap((page): [string, XlsCellValue][] => {
		const value = page.item === ALL_ITEMS ? undefined : item(page.field, page.item);
		return value === undefined ? [] : [[table.fields[page.field]!.name, value]];
	});
	if (chosen.length) table.pageItems = Object.fromEntries(chosen);
	if ((view.flags & 3) !== 3) table.grandTotals = { rows: (view.flags & 2) !== 0, columns: (view.flags & 1) !== 0 };
}

/** Records of the workbook that describe the fields of a cache on a cube. */
function cubeRecords(globals: readonly Item[], cache: number): XlsRec[] {
	const starts = globals.flatMap(({ op }, at) => (op === STREAM_ID ? [at] : []));
	let from = starts[cache] ?? globals.length;
	const isAddl = (at: number): boolean => globals[at]?.op === ADDL;
	while (from < globals.length && !isAddl(from) && !starts.includes(from, cache + 1)) from++;
	let to = from;
	while (isAddl(to)) to++;
	return globals.slice(from, to).map(({ op, data }) => rec(op, data));
}

/** Pivot tables of every sheet, by the records of the globals and of each tab. */
export function readPivotTables(
	globals: readonly Item[],
	sheets: readonly (readonly Item[])[],
	streams: PivotStreams,
	formats: (id: number) => string = () => 'General',
): XlsPivotTable[][] {
	if (!sheets.some((records) => records.some((record) => record.op === VIEW))) return sheets.map(() => []);
	const caches = readCaches(globals, streams);
	const data = new Map<number, PivotCacheData | undefined>();
	/** Parsed at most once per cache; undefined for what this package cannot rebuild. */
	const cacheData = (index: number): PivotCacheData | undefined => {
		if (!data.has(index)) data.set(index, caches[index]?.bytes && attempt(() => readPivotCache(caches[index]!.bytes!)));
		return data.get(index);
	};
	return sheets.map((records) => {
		const tables = readViews(records, caches);
		const ranges = tables.length ? viewRanges(records) : [];
		return tables.map(({ cache, table }, i) => {
			const range = ranges.length === tables.length ? ranges[i] : undefined;
			const view = range && attempt(() => readPivotView(records.slice(range.start, range.end)));
			if (view && view.fields.length === table.fields.length) describe(table, view, cacheData(cache), formats);
			if (view && isCube(view)) table.cube = attempt(() => describeCube(view, cubeRecords(globals, cache), caches[cache]?.bytes));
			if (table.cube === undefined) delete table.cube;
			return table;
		});
	});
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
		if ('ranges' in input.source || 'query' in input.source) refuse('pivot-source-not-supported');
		const record = sourceRecord(workbook, input.source);
		if ('range' in input.source && input.source.workbook === undefined) {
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
