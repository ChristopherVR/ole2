/**
 * Creates, changes, refreshes and removes pivot tables. Every table of a cache is
 * rebuilt together from the source cells, as Excel does when it refreshes one.
 *
 * @module legacy-excel-pivot-edit
 */
import { calculatedNameRange } from './legacy-excel-calculate.js';
import { XlsFormulaError, parseFormula } from './legacy-excel-formula-parse.js';
import { XlsDrawing } from './legacy-excel-drawing.js';
import { addDropDown } from './legacy-excel-drop-down.js';
import { mergeRanges } from './legacy-excel-layout-edit.js';
import { removeObject } from './legacy-excel-shape-edit.js';
import { axisItems, cacheFrom, readPivotCache, recordValue, writePivotCache, type PivotCacheData } from './legacy-excel-pivot-cache.js';
import { detachPivotCharts, updatePivotCharts } from './legacy-excel-pivot-charts.js';
import { isOutside, sourceSheet } from './legacy-excel-pivot-names.js';
import { applyNewer, isNewer, newField, readNewer, type NewerView } from './legacy-excel-pivot-newer.js';
import { CubeTable } from './legacy-excel-pivot-cube.js';
import { cubeCache, cubeTail, emptyCubeStream } from './legacy-excel-pivot-cube-source.js';
import { conditionRanges, moveRule, placeSorts, sorts, type PivotCondition } from './legacy-excel-pivot-rules.js';
import { conditionGroups, moveConditionGroup, type ConditionGroup } from './legacy-excel-rules-edit.js';
import { fieldNames, planDerived, type DerivedPlan } from './legacy-excel-pivot-derived.js';
import { isDate, itemKey, type PivotItem } from './legacy-excel-pivot-items.js';
import { PivotLayout, sortedItems, type PivotCell } from './legacy-excel-pivot-layout.js';
import {
	ALL_ITEMS,
	CONNECTION,
	dropRules,
	FIELD_BITS,
	mergesLabels,
	ADDL,
	NEXT,
	pageLayout,
	PREVIOUS,
	isCube,
	readPivotView,
	VALUES,
	viewRanges,
	writePivotView,
	type PivotView,
	type ViewField,
} from './legacy-excel-pivot-view.js';
import { xlsLocale } from './legacy-excel-locale.js';
import type { XlsLinkedWorkbook } from './legacy-excel-calc-links.js';
import { dataRows, linkedName, type XlsPivotData } from './legacy-excel-pivot-outside.js';
import {
	CONSOLIDATED,
	consolidatedFields,
	readConsolidation,
	readSource,
	SOURCE_OPS,
	sourceRecords,
	type Consolidation,
	type Item,
} from './legacy-excel-pivot-source.js';
import { PIVOT_FUNCTIONS, PIVOT_SHOW, type PivotStreams, type XlsNewPivotTableInput, type XlsPivotTableInput } from './legacy-excel-pivots.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type {
	XlsCellValue,
	XlsPivotFieldInput,
	XlsPivotFunction,
	XlsPivotValueInput,
	XlsRange,
	XlsWorkbook,
} from './legacy-excel-workbook-types.js';

const STREAM_ID = 0x00d5;
const RANGE = 0x0051;
const NAMED = 0x0052;
const KIND = 0x00e3;
/** Records between the source and `SXADDLCACHE`: a query and what does not fit into one record. */
const isSource = ({ op }: XlsRec): boolean => op === KIND || op === 0x00dc || op === 0x003c || SOURCE_OPS.has(op);
const REFRESH = 0x04;
const ENABLE_REFRESH = 0x20;
/** Lines of classic tables. Earlier builds of Excel 16 drew them in the second colour, which a workbook then keeps. */
const LINE_COLORS = ['999999', 'ABABAB'] as const;
const EDGES = {
	white: { style: 'thin', color: { rgb: 'FFFFFF' } },
	auto: { style: 'thin', color: { index: 65 } },
	none: null,
} as const;
/** Fields allowed on every axis, subtotals above, ten items for a "top" filter. */
const FIELD_FLAGS = 0x0a80141e;
const within = (a: XlsRange, b: XlsRange): boolean =>
	a.firstRow >= b.firstRow && a.lastRow <= b.lastRow && a.firstCol >= b.firstCol && a.lastCol <= b.lastCol;
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
/** The stream of a cache under another number, which its first record names. */
function withStream(bytes: Uint8Array, id: number): Uint8Array {
	if (bytes.length < 10 || viewOf(bytes).getUint16(0, true) !== 0x00c6) refuse('pivot-cache-not-supported');
	const own = new Uint8Array(bytes);
	viewOf(own).setUint16(8, id, true);
	return own;
}
const hex = (text: string): Uint8Array => Uint8Array.from(text.match(/../g)!, (pair) => parseInt(pair, 16));

interface Cache {
	/** Position of `SXStreamID` in the globals. */
	at: number;
	stream: number;
	/** `SXVS`: 1 for cells, 2 for a query, 4 for consolidated ranges. */
	kind: number;
	/** Positions of the records that name the source, and of the first one after them. */
	source: number;
	sourceEnd: number;
}

interface Table {
	tab: number;
	records: XlsRec[];
	start: number;
	end: number;
	view: PivotView;
}

export interface PivotChanges {
	/** Cells that belong to a table before or after the edit, as `tab,row,col`. */
	cells: Set<string>;
	/** Cache streams to store, or to delete when undefined. */
	streams: Map<string, Uint8Array | undefined>;
}

const streamName = (id: number): string => id.toString(16).toUpperCase().padStart(4, '0');

/** Date formats have a day, month, year or time letter outside quotes and brackets. */
const isDateFormat = (code: string): boolean =>
	/[dmyhs]/i.test(code.replace(/"[^"]*"|\\.|_.|\*.|\[(?!h+\]|m+\]|s+\])[^\]]*\]/gi, '').replace(/general|e[+-]/gi, ''));

/** The one range that a formula stands for. */
function plainRange(formula: string): { sheet: string; range: XlsRange } | undefined {
	try {
		const node = parseFormula(formula);
		if (node.type !== 'ref' || !node.sheets || node.sheets.book || node.sheets.first !== node.sheets.last) return undefined;
		const { first, last = first } = node;
		return { sheet: node.sheets.first, range: { firstRow: first.row, lastRow: last.row, firstCol: first.col, lastCol: last.col } };
	} catch (error) {
		if (error instanceof XlsFormulaError) return undefined;
		throw error;
	}
}

/** `SXAddl_SXCCache_SXDVer10Info` repeats the time of the refresh; other records stay as they are. */
function refreshed(record: XlsRec, serial: number): XlsRec {
	if (record.op !== ADDL || record.data.length < 28 || record.data[4] !== 3 || record.data[5] !== 2) return record;
	const data = new Uint8Array(record.data);
	viewOf(data).setFloat64(18, serial, true);
	return rec(ADDL, data);
}

export class PivotEditor {
	readonly changes: PivotChanges = { cells: new Set(), streams: new Map() };
	readonly #formats = new Map<string, number>();
	#data: XlsPivotData = {};

	constructor(
		private readonly editor: XlsWorkbookEditor,
		private readonly workbook: XlsWorkbook,
		private readonly streams: PivotStreams,
		private readonly now: Date,
	) {}

	#caches(): Cache[] {
		const { globals } = this.editor.stream;
		return globals.flatMap(({ op, data }, at) => {
			if (op !== STREAM_ID || data.length < 2) return [];
			const head = globals[at + 1];
			const kind = head?.op === KIND && head.data.length >= 2 ? viewOf(head.data).getUint16(0, true) : 0;
			const source = at + (kind ? 2 : 1);
			let sourceEnd = source;
			while (sourceEnd < globals.length && isSource(globals[sourceEnd]!)) sourceEnd++;
			return [{ at, stream: viewOf(data).getUint16(0, true), kind, source, sourceEnd }];
		});
	}

	#tables(): Table[] {
		return this.workbook.sheets.flatMap((sheet, tab) => {
			if (sheet.kind !== 'worksheet' || !sheet.pivotTables?.length) return [];
			const { records } = this.editor.sheet(tab);
			return viewRanges(records).map(({ start, end }) => ({
				tab,
				records,
				start,
				end,
				view: readPivotView(records.slice(start, end)),
			}));
		});
	}

	#find(tab: number, name: string): Table {
		if (typeof name !== 'string') refuse('pivot-table-not-found');
		return this.#tables().find((item) => item.tab === tab && same(item.view.name, name)) ?? refuse('pivot-table-not-found');
	}

	/** Header texts and values of the source cells. */
	#source([head, ...rows]: PivotItem[][]): { names: string[]; rows: PivotItem[][] } {
		const shift = this.workbook.date1904 ? 1462 : 0;
		const names = head!.map((item) =>
			item === null ? '' : typeof item !== 'object' ? String(item) : isDate(item) ? String(item.date - shift) : item.error,
		);
		if (names.some((item) => !item)) refuse('pivot-header-missing');
		const taken = new Set<string>();
		const unique = names.map((item) => {
			const base = item.slice(0, 255);
			let next = base;
			for (let i = 2; taken.has(next.toLowerCase()); i++) next = `${base}${i}`;
			taken.add(next.toLowerCase());
			return next;
		});
		return { names: unique, rows };
	}

	/** One record for every value of the ranges, blank ones included, with its row, its column and the items of its range. */
	#consolidate({ sources, items, pages }: Consolidation): { names: string[]; rows: PivotItem[][] } {
		const rows: PivotItem[][] = [];
		sources.forEach((source, i) => {
			const [head, ...lines] = this.#cells(source, true);
			if (head!.length < 2) refuse('invalid-range');
			if (rows.length + lines.length * (head!.length - 1) > 65535) refuse('pivot-source-too-large');
			for (const [label, ...values] of lines)
				values.forEach((value, col) => rows.push([label!, head![col + 1]!, value, ...items[i]!]));
		});
		return { names: consolidatedFields(pages), rows };
	}

	/** Values of a source range by row, the first row included. */
	#cells(record: Item, consolidated = false): PivotItem[][] {
		const outside = this.#outside(record);
		const { sheet: name, range } = outside ?? this.#sourceRange(record);
		const book: XlsLinkedWorkbook = outside?.book ?? this.workbook;
		const sheet = outside
			? book.sheets.find((item) => same(item.name, name))
			: this.workbook.sheets.find((item) => item.kind === 'worksheet' && same(item.name, name));
		if (!sheet) return refuse('sheet-not-found');
		const { firstRow, lastRow, firstCol, lastCol } = range;
		if (lastRow <= firstRow) refuse('invalid-range');
		const width = lastCol - firstCol + 1;
		// A reference to whole columns ends with the last row that has a value.
		const cells = sheet.cells.filter(
			({ row, col, value }) => value !== null && row >= firstRow && row <= lastRow && col >= firstCol && col <= lastCol,
		);
		const end = cells.reduce((max, { row }) => Math.max(max, row), firstRow);
		const blank = (): PivotItem[] => new Array<PivotItem>(width).fill(null);
		// Consolidated ranges mark all rows with the last row of Excel 95.
		const whole = lastRow === 65535 || (consolidated && firstRow === 0 && lastRow === 16383);
		const height = (whole ? Math.min(lastRow, end + 1) : lastRow) - firstRow + 1;
		const rows = Array.from({ length: height }, blank);
		const shift = book.date1904 ? 1462 : 0;
		const dated = new Map<number, boolean>();
		for (const { row, col, xf = -1, value } of cells) {
			let date = dated.get(xf);
			if (date === undefined) dated.set(xf, (date = isDateFormat(book.xfs?.[xf]?.numFmt ?? '')));
			const line = rows[row - firstRow];
			if (!line) continue;
			if (typeof value === 'number' && date && value + shift >= 0 && value + shift < 2958466)
				line[col - firstCol] = { date: value + shift };
			else line[col - firstCol] = value;
		}
		return rows;
	}

	/** Values of the source; those in the cache when this package cannot read the source and nobody asked to. */
	#rows({ kind, source }: Cache, old: PivotCacheData, stored: boolean): { names: string[]; rows: PivotItem[][]; kept?: boolean } {
		try {
			const { globals } = this.editor.stream;
			if (kind === CONSOLIDATED) {
				const { names, rows } = this.#consolidate(readConsolidation(globals, source));
				// Excel stores the names in the language it runs in.
				const known = old.source === CONSOLIDATED ? old.fields.slice(0, old.own) : [];
				const own = names.map((name, i) => known[i]?.name ?? name);
				return { names: new Set(own.map((name) => name.toLowerCase())).size < own.length ? names : own, rows };
			}
			const { data } = this.#data;
			if (data !== undefined) {
				const outside = kind === 2 || (kind === 1 && readSource(1, globals[source]).type === 'other');
				return outside ? this.#source(dataRows(data)) : refuse('invalid-pivot-source');
			}
			if (kind !== 1) refuse('pivot-source-not-supported');
			return this.#source(this.#cells(globals[source]!));
		} catch (error) {
			const outside = error instanceof XlsRefusal && error.reason === 'pivot-source-not-supported';
			// Worksheets of other workbooks and external queries; not scenarios.
			if (!outside || !stored || ![1, 2, CONSOLIDATED].includes(old.source) || !old.records.length) throw error;
			const fields = old.fields.slice(0, old.own);
			return {
				kept: true,
				names: fields.map(({ name }) => name),
				rows: old.records.map((record) => fields.map((_, field) => recordValue(old, record, field))),
			};
		}
	}

	/** Place of a source in another workbook, when the caller supplies that workbook. */
	#outside(record: Item): { book: XlsLinkedWorkbook; sheet: string; range: XlsRange } | undefined {
		const source = readSource(1, record);
		if (source.type !== 'other' || !source.workbook) return undefined;
		const book = this.#data.externalWorkbook?.(source.workbook);
		if (!book) return refuse('pivot-source-not-supported');
		if (!Array.isArray(book.sheets)) return refuse('invalid-pivot-source');
		if (source.range) return { book, sheet: source.sheet ?? '', range: source.range };
		return { book, ...linkedName(book, source.name ?? '', source.sheet, plainRange) };
	}

	#sourceRange(record: Item): { sheet: string; range: XlsRange } {
		const { op, data } = record;
		const text = (at: number, length: number): string => {
			const wide = (data[at]! & 1) !== 0;
			let out = '';
			for (let i = 0; i < length; i++)
				out += String.fromCharCode(wide ? data[at + 1 + i * 2]! | (data[at + 2 + i * 2]! << 8) : data[at + 1 + i]!);
			return out;
		};
		if (op !== RANGE && op !== NAMED) refuse('pivot-source-not-supported');
		const view = viewOf(data);
		if (op === RANGE) {
			const file = text(8, view.getUint16(6, true));
			if (file[0] !== '\u0002') refuse('pivot-source-not-supported');
			const [firstRow, lastRow] = [view.getUint16(0, true), view.getUint16(2, true)];
			return { sheet: file.slice(1), range: { firstRow, lastRow, firstCol: data[4]!, lastCol: data[5]! } };
		}
		const name = text(2, view.getUint16(0, true));
		// The name can belong to a sheet, or be one of another workbook.
		const sheet = sourceSheet(record);
		const tab = sheet === undefined ? undefined : this.workbook.sheets.findIndex((item) => same(item.name, sheet));
		if (sheet === undefined && isOutside(record)) refuse('pivot-source-not-supported');
		const known = this.workbook.names.find((item) => item.localSheet === tab && same(item.name, name));
		if (!known?.formula) refuse('name-not-found');
		const plain = plainRange(known.formula);
		if (plain) return plain;
		// A name that is calculated, for example with OFFSET.
		const found = calculatedNameRange(this.editor, this.workbook, name, tab);
		if (!found) return refuse('pivot-source-not-supported');
		return { sheet: this.workbook.sheets[found.tab]!.name, range: found.range };
	}

	/** Read the source of a cache again and rebuild all tables that use it. */
	refresh(tab: number, name: string, data: XlsPivotData = {}): void {
		this.#data = data;
		const table = this.#find(tab, name);
		if (isCube(table.view)) return this.#rebuildCube(tab, name, {});
		this.#rebuild(table.view.cache, this.#tables(), {});
	}

	update(tab: number, name: string, { data, externalWorkbook, locale, cube, ...input }: XlsPivotTableInput): void {
		this.#data = { data, externalWorkbook, locale, cube };
		const tables = this.#tables();
		const table = tables.find((item) => item.tab === tab && same(item.view.name, name)) ?? refuse('pivot-table-not-found');
		if (isCube(table.view)) return this.#rebuildCube(tab, name, input);
		const cache = this.#caches()[table.view.cache] ?? refuse('pivot-cache-not-supported');
		if (input.source) {
			if (![1, 2, CONSOLIDATED].includes(cache.kind)) refuse('pivot-source-not-supported');
			const { kind, records } = sourceRecords(this.workbook, input.source);
			const { globals } = this.editor.stream;
			globals.splice(cache.source, cache.sourceEnd - cache.source, ...records.map(({ op, data }) => rec(op, data)));
			globals[cache.at + 1] = rec(KIND, new ByteWriter().u16(kind).done());
		}
		this.#rebuild(table.view.cache, tables, { table, input });
	}

	add(tab: number, input: XlsNewPivotTableInput): void {
		const { name, row, col } = input;
		this.#data = input;
		if (typeof name !== 'string' || !name || name.length > 255) refuse('invalid-pivot-table-name');
		const records = this.editor.sheet(tab).records;
		const tables = this.#tables();
		if (tables.some((item) => item.tab === tab && same(item.view.name, name))) refuse('pivot-table-name-in-use');
		if (![row, col].every(Number.isInteger) || row < 0 || col < 0 || row > 65535 || col > 255) refuse('invalid-cell-coordinate');
		const onCube = input.source && 'cube' in input.source ? input.source : undefined;
		const { kind, records: from } = sourceRecords(this.workbook, input.source);
		const caches = this.#caches();
		const stream = caches.reduce((max, item) => Math.max(max, item.stream), 0) + 1;
		if (stream > 0xffff) refuse('pivot-cache-limit');
		const { globals } = this.editor.stream;
		let at = globals.findIndex((record) => [0x00b8, 0x01a9, 0x0160, 0x0085].includes(record.op));
		if (caches.length) {
			at = caches.at(-1)!.at + 1;
			while (globals[at] && (isSource(globals[at]!) || globals[at]!.op === ADDL)) at++;
		}
		if (at < 0) refuse('malformed-records');
		const id = new ByteWriter().u16(stream).done();
		globals.splice(at, 0, rec(STREAM_ID, id), rec(KIND, new ByteWriter().u16(kind).done()), ...from.map(({ op, data }) => rec(op, data)), ...(onCube ? cubeCache(stream, onCube) : cacheTail(stream, kind)));
		const view: PivotView = {
			name,
			cache: caches.length,
			row,
			col,
			lastRow: row,
			lastCol: col,
			firstHead: 0,
			firstData: 0,
			firstDataCol: 0,
			valuesAxis: onCube ? 2 : 1,
			valuesPosition: -1,
			flags: 0x020b,
			autoFormat: 1,
			valuesCaption: onCube ? 'Values' : 'Data',
			fields: [],
			rows: [],
			columns: [],
			pages: [],
			values: [],
			rowLines: [],
			columnLines: [],
			extra: emptyExtra(),
			rest: onCube ? cubeTail(name, onCube) : viewTail(name),
		};
		const last = viewRanges(records).at(-1)?.end;
		const before = records.findIndex((record) => [0x0050, 0x023e].includes(record.op));
		const start = last ?? (before < 0 ? refuse('malformed-records') : before);
		const table: Table = { tab, records, start, end: start, view };
		const { source: _, ...rest } = input;
		if (onCube) {
			const { name: __, row: ___, col: ____, data, externalWorkbook, locale, cube, ...settings } = rest;
			// Levels that come with the hierarchies stand for those of `cube.levels`.
			const levels = Object.fromEntries(onCube.hierarchies.flatMap(({ name: hierarchy, levels: own, kind: type }) => (own && type !== 'measure' ? [[hierarchy, own]] : [])));
			this.#data = { data, externalWorkbook, locale, ...(cube ? { cube: { ...cube, levels: { ...levels, ...cube.levels } } } : {}) };
			return this.#buildCube(table, [...tables, table], settings, emptyCubeStream(stream));
		}
		this.#rebuild(view.cache, [...tables, table], { table, input: { ...rest, source: input.source as XlsPivotTableInput['source'] & object }, created: true });
	}

	remove(tab: number, name: string): void {
		// Conditional formats that belong to the table leave with it; one that cannot be read keeps its cells.
		const { view: old } = this.#find(tab, name);
		let settings: NewerView | undefined;
		try {
			settings = readNewer(old);
		} catch (error) {
			if (!(error instanceof XlsRefusal)) throw error;
		}
		for (const [group] of this.#conditionGroups(tab, settings?.conditions ?? [])) moveConditionGroup(this.editor, tab, group, []);
		const table = this.#find(tab, name);
		const { view, records, start, end } = table;
		this.#clear(table);
		records.splice(start, end - start);
		for (const { object } of view.pages) this.#removeObject(tab, object);
		this.#detachCharts(table);
		this.#dropCache(view.cache);
	}

	#detachCharts({ tab, view }: Table): void {
		const known = this.workbook.sheets[tab]!.pivotTables!.find((table) => same(table.name, view.name));
		const [column, ...more] = view.columns;
		const single = column !== undefined && column !== VALUES && !more.length ? known?.fields[column] : undefined;
		const totals = view.rowLines.filter(({ type }) => type === 13).length;
		detachPivotCharts(this.editor, tab, view.name, { totals, field: single && (single.caption ?? single.name) });
	}

	/** Remove the data that only the tables of a sheet use, before the sheet goes. */
	leave(tab: number): void {
		for (const table of this.#tables()) if (table.tab === tab) this.#detachCharts(table);
		const { records } = this.editor.sheet(tab);
		const used = new Set(records.flatMap(({ op, data }) => (op === 0x00b0 && data.length >= 16 ? [viewOf(data).getUint16(14, true)] : [])));
		for (const index of [...used].sort((a, b) => b - a)) this.#dropCache(index, records);
	}

	/** Gives the tables on a cube of a sheet data of their own where others have it too, as in Excel. */
	separate(tab: number): void {
		const caches = this.#caches();
		const { substreams } = this.editor.stream;
		const uses = new Map<number, number>();
		const indexOf = ({ data }: XlsRec): number => viewOf(data).getUint16(14, true);
		for (const sheet of substreams) for (const record of sheet.records) if (record.op === 0x00b0 && record.data.length >= 16) uses.set(indexOf(record), (uses.get(indexOf(record)) ?? 0) + 1);
		const { records } = this.editor.sheet(tab);
		for (const { start, end } of viewRanges(records)) {
			const head = records[start]!;
			const index = indexOf(head);
			const cache = caches[index];
			if ((uses.get(index) ?? 0) < 2 || cache?.kind !== 2 || !isCube({ rest: records.slice(start, end) })) continue;
			head.data = new Uint8Array(head.data);
			viewOf(head.data).setUint16(14, this.#copyCache(cache), true);
			uses.set(index, uses.get(index)! - 1);
		}
	}

	/** Position of a copy of the data behind a table. */
	#copyCache({ at, stream, sourceEnd }: Cache): number {
		const { globals } = this.editor.stream;
		const caches = this.#caches();
		const id = caches.reduce((max, item) => Math.max(max, item.stream), 0) + 1;
		if (id > 0xffff) refuse('pivot-cache-limit');
		const endOf = (from: number): number => {
			while (globals[from] && (isSource(globals[from]!) || globals[from]!.op === ADDL)) from++;
			return from;
		};
		const bytes = this.changes.streams.get(streamName(stream)) ?? this.streams(streamName(stream)) ?? refuse('pivot-cache-not-supported');
		const records = globals.slice(at, endOf(sourceEnd)).map(({ op, data }) => {
			const own = new Uint8Array(data);
			if (op === STREAM_ID) viewOf(own).setUint16(0, id, true);
			// The newer records of a cache name its stream too.
			if (op === ADDL && own.length >= 8 && own[4] === 0x03 && own[5] === 0) viewOf(own).setUint32(6, id, true);
			return rec(op, own);
		});
		globals.splice(endOf(caches.at(-1)!.sourceEnd), 0, ...records);
		this.changes.streams.set(streamName(id), withStream(bytes, id));
		return caches.length;
	}

	#dropCache(index: number, leaving?: readonly XlsRec[]): void {
		if (this.editor.stream.substreams.some((sheet) => sheet.records !== leaving && sheet.records.some((record) => record.op === 0x00b0 && viewOf(record.data).getUint16(14, true) === index))) return;
		const cache = this.#caches()[index];
		if (!cache) return;
		const { globals } = this.editor.stream;
		let to = cache.at + 1;
		while (to < globals.length && (isSource(globals[to]!) || globals[to]!.op === ADDL)) to++;
		globals.splice(cache.at, to - cache.at);
		this.changes.streams.set(streamName(cache.stream), undefined);
		// Tables name their cache by position.
		for (const sheet of this.editor.stream.substreams)
			for (const record of sheet.records) {
				if (record.op !== 0x00b0) continue;
				const old = viewOf(record.data).getUint16(14, true);
				if (old <= index) continue;
				record.data = new Uint8Array(record.data);
				viewOf(record.data).setUint16(14, old - 1, true);
			}
	}

	#rebuild(
		index: number,
		tables: readonly Table[],
		{ table: target, input = {}, created = false }: { table?: Table; input?: XlsPivotTableInput; created?: boolean },
	): void {
		const cache = this.#caches()[index];
		if (!cache) return refuse('pivot-cache-not-supported');
		const stored = created ? undefined : this.streams(streamName(cache.stream));
		if (!stored && !created) refuse('pivot-cache-not-supported');
		const old: PivotCacheData = stored ? readPivotCache(stored) : { flags: cache.kind === 2 ? 3 : 0x21, source: cache.kind, fields: [], own: 0, records: [] };
		const { names, rows, kept } = this.#rows(cache, old, !created && !input.source && this.#data.data === undefined && Object.keys(input).length > 0);
		if (!rows.length) refuse('invalid-range');
		const users = tables.filter((item) => item.view.cache === index);
		const olds = users.map(({ view }) => structuredClone(view.pages));
		let classic = false;
		for (const item of users) {
			if (input.source) setConnection(item.view, cache.kind === 2);
			if (input.classic === true && item.view.rest.some(isNewer)) {
				item.view.rest = viewTail(item.view.name);
				item.view.extra = emptyExtra();
				classic = true;
			}
			if (!(item === target && created)) this.#clear(item);
		}
		if (!created && users.some(({ view }) => view.fields.length !== old.fields.length)) refuse('pivot-cache-not-supported');
		const plan = planDerived(old, names, input, this.#data.locale === undefined ? undefined : xlsLocale(this.#data.locale));
		const all = fieldNames(plan, names);
		// Fields follow their header text to a new column.
		const newer = new Map(users.flatMap((item) => {
			const settings = readNewer(item.view);
			if (settings) this.#checkConditions(item, settings.conditions);
			return settings ? [[item, { settings, fields: [...item.view.fields], values: [...item.view.values] }] as const] : [];
		}));
		if (created) target!.view.fields = all.map((_, i) => emptyField(plan.isCalculated(i)));
		else for (const item of users) moveFields(item.view, old, all, plan, item === target && input.values !== undefined);
		const own = target && new Setup(target.view, all, plan);
		own?.place(input);
		const placed = new Set<number>(plan.bases);
		for (const { view } of users)
			for (const field of [...view.rows, ...view.columns, ...view.pages.map((page) => page.field)]) placed.add(field);
		placed.delete(VALUES);
		const next = cacheFrom(rows, names, new Set([...placed].filter((field) => field < names.length)), { ...old, source: cache.kind });
		plan.apply(next);
		// The file notes on which axis a formula works.
		for (const [index, { formulas = [] }] of next.fields.entries()) {
			const across = users.some(({ view }) => view.columns.includes(index));
			for (const formula of formulas) formula.axis = across ? 2 : 1;
		}
		if (old.who !== undefined) next.who = old.who;
		next.extra = Math.max(0, ...users.map(({ view }) => calculatedCells(view, next)));
		const refresh = input.refreshOnLoad;
		if (refresh !== undefined) next.flags = refresh ? next.flags | REFRESH : next.flags & ~REFRESH;
		// Newer versions clear the flag that lets Excel 2003 refresh the table; without it no version refreshes a classic one.
		if (classic) next.flags |= ENABLE_REFRESH;
		for (const { view } of users) moveItems(view, old, next, all);
		own?.items(input, next, (code) => this.editor.styles.numberFormat(code));
		for (const [{ view }, { settings, fields, values }] of newer) {
			moveNewer(view, settings, fields, values);
			applyNewer(view, settings, all);
		}
		const now = this.now;
		// The data is only as recent as its last refresh.
		const age = kept && stored && stored.length > 4 ? viewOf(stored).getUint16(2, true) + 8 : 0;
		const last = age && stored!.length >= age + 8 ? viewOf(stored!).getFloat64(age, true) : undefined;
		const serial = last ?? (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) - Date.UTC(1899, 11, 30)) / 86400000;
		// Later tables are written first, so that positions in the records stay valid.
		const drawn = users.map((item) => {
			const layout = new PivotLayout(next, item.view, this.workbook.date1904, this.now);
			return { item, layout, cells: layout.run() };
		});
		this.changes.streams.set(streamName(cache.stream), writePivotCache(next, cache.stream, serial));
		if (classic) {
			const { globals } = this.editor.stream;
			let to = cache.sourceEnd;
			while (to < globals.length && [ADDL, 0x003c].includes(globals[to]!.op)) to++;
			globals.splice(cache.sourceEnd, to - cache.sourceEnd, ...cacheTail(cache.stream, cache.kind));
		}
		for (let at = cache.at; at < this.editor.stream.globals.length; at++) {
			const record = this.editor.stream.globals[at]!;
			if (at > cache.at && record.op === STREAM_ID) break;
			this.editor.stream.globals[at] = refreshed(record, serial);
		}
		for (const { item } of drawn) this.#checkArea(item, tables);
		drawn.sort((a, b) => b.item.start - a.item.start);
		for (const { item, layout, cells } of drawn) {
			if (item === target || item.view.fields.some((field) => field.items)) dropRules(item.view);
			const { high, wide } = pageLayout(item.view);
			viewOf(item.view.extra).setUint16(10, high, true);
			viewOf(item.view.extra).setUint16(12, wide, true);
			this.#draw(item, cells);
			const { records, start, end, view } = item;
			const settings = layout.settings;
			if (settings && newer.has(item)) {
				applyNewer(view, settings, all);
				this.#moveConditions(item.tab, view, settings.conditions);
			}
			for (const page of view.pages) page.object = 0;
			records.splice(start, end - start, ...writePivotView(view));
		}
		// Drop-downs of page fields are drawing objects; adding them moves records.
		users.forEach((item, i) => {
			for (const { object } of olds[i]!) this.#removeObject(item.tab, object);
			if (item.view.pages.length) this.#addObjects(item);
		});
		if (!created) for (const { item, layout } of drawn) updatePivotCharts(this.editor, item.tab, item.view.name, () => layout.chartData());
	}

	/** Lays out a table on a cube from the results that the caller has. */
	#rebuildCube(tab: number, name: string, input: XlsPivotTableInput): void {
		const tables = this.#tables();
		const item = tables.find((table) => table.tab === tab && same(table.view.name, name)) ?? refuse('pivot-table-not-found');
		this.#buildCube(item, tables, input);
	}

	/** `created` is the stream of a new cache. */
	#buildCube(item: Table, tables: readonly Table[], input: XlsPivotTableInput, created?: Uint8Array): void {
		const { cube } = this.#data;
		if (!cube || typeof cube !== 'object') return refuse('pivot-cube-needs-cells');
		for (const key of ['source', 'classic', 'calculatedFields', 'refreshOnLoad'] as const) if (input[key] !== undefined) refuse('invalid-pivot-cube');
		const { tab, view, records, start, end } = item;
		const newer = readNewer(view) ?? refuse('pivot-version-not-supported');
		this.#checkConditions(item, newer.conditions);
		// Excel has no tables that share the data of a cube.
		if (tables.some((other) => other !== item && other.view.cache === view.cache)) view.cache = this.#copyCache(this.#caches()[view.cache] ?? refuse('pivot-cache-not-supported'));
		const cache = this.#caches()[view.cache] ?? refuse('pivot-cache-not-supported');
		const { globals } = this.editor.stream;
		let to = cache.sourceEnd;
		while (to < globals.length && globals[to]!.op === ADDL) to++;
		const table = new CubeTable(view, newer, globals.slice(cache.sourceEnd, to), created ?? this.changes.streams.get(streamName(cache.stream)) ?? this.streams(streamName(cache.stream)) ?? refuse('pivot-cache-not-supported'));
		const formats = this.#cubeFormats(item, table);
		if (!created) this.#clear(item);
		const olds = structuredClone(view.pages);
		table.place(
			{
				rows: input.rows,
				columns: input.columns,
				valuesAxis: input.valuesAxis,
				...(input.pages ? { pages: Array.from(input.pages, (page) => (typeof page === 'string' ? page : page?.field)) } : {}),
				...(input.values ? { values: Array.from(input.values, ({ field, name: caption }) => ({ field, name: caption })) } : {}),
			},
			cube,
		);
		const data = table.fill(cube);
		const plan: DerivedPlan = { added: [], bases: [], removed: new Map(), isGroup: () => false, isCalculated: () => false, hasFormulas: () => false, apply: () => undefined };
		const setup = new Setup(view, table.names, plan);
		const { rows: _, columns: __, pages: ___, values: ____, valuesAxis: _____, ...rest } = input;
		if (Object.values(rest.fields ?? {}).some((field) => field.group !== undefined || field.hidden || field.calculatedItems)) refuse('invalid-pivot-cube');
		setup.place(rest);
		for (const [name, { top }] of Object.entries(rest.fields ?? {})) if (top === null) table.showAll(name);
		setup.items(rest, data, (code) => this.editor.styles.numberFormat(code));
		if (cube.calculatedMembers !== undefined && typeof cube.calculatedMembers !== 'boolean') refuse('invalid-pivot-cube');
		table.finish(cube.calculatedMembers);
		applyNewer(view, newer, table.names);
		// The formats of the results come from the cube, not from the settings of the table.
		const own = view.values.map(({ numFmt }) => numFmt);
		view.values.forEach((value) => (value.numFmt ||= formats(value.field)));
		const layout = new PivotLayout(data, view, this.workbook.date1904, this.now);
		const cells = layout.run();
		if (layout.settings) applyNewer(view, layout.settings, table.names);
		view.values.forEach((value, i) => (value.numFmt = own[i]!));
		this.#checkArea(item, tables);
		dropRules(view);
		const { high, wide } = pageLayout(view);
		viewOf(view.extra).setUint16(10, high, true);
		viewOf(view.extra).setUint16(12, wide, true);
		this.#draw(item, cells);
		this.#moveConditions(tab, view, layout.settings?.conditions ?? []);
		for (const page of view.pages) page.object = 0;
		records.splice(start, end - start, ...writePivotView(view));
		const { now } = this;
		const serial = (Date.UTC(now.getFullYear(), now.getMonth(), now.getDate(), now.getHours(), now.getMinutes(), now.getSeconds()) - Date.UTC(1899, 11, 30)) / 86400000;
		// Excel ignores the newer records of a cache whose two times differ.
		this.changes.streams.set(streamName(cache.stream), table.stream(serial));
		// New formats have moved the records of the cache.
		const from = this.#caches()[view.cache]!.sourceEnd;
		globals.splice(from, to - cache.sourceEnd, ...table.records.map((record) => refreshed(record, serial)));
		for (const { object } of olds) this.#removeObject(tab, object);
		if (view.pages.length) this.#addObjects(item);
	}

	/** Number formats of measures: what the caller says, or else what their cells have now. */
	#cubeFormats({ tab, view }: Table, table: CubeTable): (field: number) => number {
		const cells = new Map(this.workbook.sheets[tab]!.cells.map((cell) => [`${cell.row},${cell.col}`, cell.xf]));
		// Fields can change their places before the formats are asked for.
		const known = new Map<string, number>();
		const { names } = table;
		const listed = view.rows.includes(VALUES) || view.columns.includes(VALUES);
		view.rowLines.forEach((row, r) =>
			view.columnLines.forEach((column, c) => {
				const field = view.values[listed ? (view.rows.includes(VALUES) ? row : column).value : 0]?.field;
				if (field === undefined || known.has(names[field]!)) return;
				const xf = this.workbook.xfs[cells.get(`${view.firstData + r},${view.firstDataCol + c}`) ?? -1];
				if (xf && xf.numFmt !== 'General') known.set(names[field]!, this.editor.styles.numberFormat(xf.numFmt));
			}),
		);
		const given = Object.entries(this.#data.cube?.formats ?? {});
		return (field) => {
			const format = given.find(([name]) => same(name, table.names[field]!))?.[1];
			if (format !== undefined && typeof format !== 'string') refuse('invalid-pivot-cube');
			return format === undefined ? (known.get(table.names[field]!) ?? 0) : this.editor.styles.numberFormat(format);
		};
	}

	/** The conditional formats of a table by their group on the sheet; a group with others among them is refused. */
	#conditionGroups(tab: number, conditions: readonly PivotCondition[]): [ConditionGroup, PivotCondition[]][] {
		if (!conditions.length) return [];
		return conditionGroups(this.editor, tab).flatMap((group, at) => {
			const own = conditions.filter(({ priority }) => group.priorities.includes(priority));
			if (!own.length) return [];
			this.formats.set(tab, (this.formats.get(tab) ?? new Set()).add(at));
			if (own.length !== group.priorities.length) refuse('pivot-version-not-supported');
			return [[group, own] as [ConditionGroup, PivotCondition[]]];
		});
	}

	/** The rules of formats must give the cells that they have now, or a change would lose some. */
	#checkConditions({ tab, view }: Table, conditions: readonly PivotCondition[]): void {
		const groups = this.#conditionGroups(tab, conditions);
		if (new Set(groups.flatMap(([, own]) => own)).size !== conditions.length) refuse('pivot-version-not-supported');
		for (const [group, own] of groups)
			for (const condition of own) if (!sameCells(group.ranges, conditionRanges(view, condition))) refuse('pivot-version-not-supported');
		this.#conditions.set(view, groups.map(([group, own]) => [group, own.map(({ priority }) => priority)]));
	}

	/** Positions of the conditional formats that belong to tables, by sheet. */
	readonly formats = new Map<number, Set<number>>();
	readonly #conditions = new Map<PivotView, [ConditionGroup, number[]][]>();

	#moveConditions(tab: number, view: PivotView, conditions: readonly PivotCondition[]): void {
		for (const [group, priorities] of this.#conditions.get(view) ?? []) {
			const own = conditions.filter(({ priority }) => priorities.includes(priority));
			const areas = own.map((condition) => conditionRanges(view, condition));
			// The formats of a group cover the same cells.
			if (areas.length && (areas.length !== priorities.length || areas.some((area) => !sameCells(area, areas[0]!)))) refuse('pivot-version-not-supported');
			moveConditionGroup(this.editor, tab, group, areas[0] ?? []);
		}
	}

	/** Body and page fields of a table. */
	#areas(view: PivotView): XlsRange[] {
		const { row, col, lastRow, lastCol, pages } = view;
		const body = { firstRow: row, lastRow, firstCol: col, lastCol };
		if (!pages.length) return [body];
		const { high, wide } = pageLayout(view);
		const top = row - 1 - high;
		if (top < 0) refuse('pivot-page-fields-need-rows');
		return [body, { firstRow: top, lastRow: row - 2, firstCol: col, lastCol: col + wide * 3 - 2 }];
	}

	#clear({ tab, view }: Table): void {
		const cells = this.editor.cells(tab);
		if (mergesLabels(view)) {
			const areas = this.#areas(view);
			mergeRanges(this.editor, tab, (list) => list.filter((range) => !areas.some((area) => within(range, area))));
		}
		for (const { firstRow, lastRow, firstCol, lastCol } of this.#areas(view))
			for (let row = firstRow; row <= lastRow; row++)
				for (let col = firstCol; col <= lastCol; col++) {
					if (!cells.find(row, col)) continue;
					this.changes.cells.add(`${tab},${row},${col}`);
					this.editor.removeCell(tab, row, col);
				}
	}

	/** The new area must be free: other cells with a value, merged cells and other tables stop the edit. */
	#checkArea(table: Table, tables: readonly Table[]): void {
		const meets = (a: XlsRange, b: XlsRange): boolean =>
			a.firstRow <= b.lastRow && b.firstRow <= a.lastRow && a.firstCol <= b.lastCol && b.firstCol <= a.lastCol;
		const sheet = this.workbook.sheets[table.tab]!;
		for (const area of this.#areas(table.view)) {
			if (area.lastCol > 255) refuse('pivot-table-too-large');
			if (this.editor.merges(table.tab).some((range) => meets(range, area))) refuse('merged-cell');
			for (const other of tables)
				if (other !== table && other.tab === table.tab && this.#areas(other.view).some((range) => meets(range, area)))
					refuse('pivot-table-overlap');
			for (const { row, col, value, formula } of sheet.cells) {
				if (row < area.firstRow || row > area.lastRow || col < area.firstCol || col > area.lastCol) continue;
				if (value === null && formula === undefined) continue;
				if (!this.changes.cells.has(`${table.tab},${row},${col}`)) refuse('pivot-overlaps-cells');
			}
		}
	}

	#draw({ tab }: Table, cells: readonly PivotCell[]): void {
		const { styles } = this.editor;
		const rgb = [...LINE_COLORS].reverse().find((color) => this.workbook.xfs.some(({ border }) => border?.left?.color?.rgb === color || border?.top?.color?.rgb === color)) ?? LINE_COLORS[0];
		const line = { style: 'thin', color: { rgb } } as const;
		const edges = { ...EDGES, line };
		for (const { row, col, value, left, top, right, bottom, button, numFmt, date, align, middle, look } of cells) {
			const key = look ? JSON.stringify(look) : [left, top, right, bottom, button, numFmt, date, align, middle].join();
			let xf = this.#formats.get(key);
			if (xf === undefined && look) {
				xf = styles.pivotLook(styles.defaultFormat(), look);
				this.#formats.set(key, xf);
			} else if (xf === undefined) {
				const border = {
					left: edges[left],
					top: edges[top],
					...(right ? { right: line } : {}),
					...(bottom ? { bottom: line } : {}),
				};
				const plain = left === 'none' && top === 'none' && !right && !bottom;
				xf = styles.defaultFormat();
				if (!plain) xf = styles.format(xf, { border });
				if (button || numFmt !== undefined || date) xf = styles.pivotFormat(xf, numFmt || (date ? 14 : numFmt), button);
				if (align) xf = styles.pivotLook(xf, { align, middle: middle === true });
				this.#formats.set(key, xf);
			}
			this.changes.cells.add(`${tab},${row},${col}`);
			this.editor.setCell(tab, row, col, { value }, xf);
		}
		const merged = cells.flatMap(({ row, col, to }) =>
			to ? [{ firstRow: row, lastRow: to[0], firstCol: col, lastCol: to[1] }] : [],
		);
		if (merged.length) mergeRanges(this.editor, tab, (list) => [...list, ...merged]);
	}

	#removeObject(tab: number, id: number): void {
		if (!id) return;
		const shape = new XlsDrawing(this.editor.sheet(tab).records).find(id);
		if (shape) removeObject(this.editor, tab, id, () => true);
	}

	#addObjects({ tab, view }: Table): void {
		const sheet = this.editor.sheet(tab);
		const { high, places } = pageLayout(view);
		view.pages.forEach((page, i) => {
			const [down, across] = places[i]!;
			page.object = addDropDown(this.editor, tab, view.row - 1 - high + down, view.col + across * 3 + 1, { kind: 1 });
		});
		const { start, end } =
			viewRanges(sheet.records).find((range) => {
				const known = readPivotView(sheet.records.slice(range.start, range.end));
				return known.name === view.name && known.row === view.row && known.col === view.col;
			}) ?? refuse('malformed-records');
		sheet.records.splice(start, end - start, ...writePivotView(view));
	}
}

const emptyExtra = (): Uint8Array => hex('0000ffffffffffff00000000000000024f00ffffffffffff');

/** A calculated field can only be summarized. */
const emptyField = (calculated = false): ViewField => ({
	subtotals: calculated ? 0 : 1,
	flags: calculated ? (FIELD_FLAGS & ~0x0e) | FIELD_BITS.calculated : FIELD_FLAGS,
	sortBy: -1,
	showBy: -1,
	numFmt: 0,
	tail: hex('ffff0000000000000000'),
});

/** `SXADDLCACHE` for a cache of version 2000. */
export function cacheTail(stream: number, kind = 1): XlsRec[] {
	const id = [stream & 0xff, stream >>> 8].map((byte) => byte.toString(16).padStart(2, '0')).join('');
	return [`640800000300${id}00000000`, `640800000302000000000000ffffffff0400${'00'.repeat(8)}0000`, `6408000003180${kind === CONSOLIDATED ? 0 : 1}0000000000`, '6408000003ff000000000000'].map(
		(text) => rec(0x0864, hex(text)),
	);
}

/** Give a table the record of an ODBC query, or take that of its old source away. */
function setConnection(view: PivotView, query: boolean): void {
	view.rest = view.rest.filter(({ op }) => !CONNECTION.includes(op));
	if (query) view.rest.splice(view.rest.findIndex(({ op }) => op === 0x0802) + 1, 0, rec(CONNECTION[0]!, hex('03080000010000000000000000040000000000000000000000000000')));
}

/** `PIVOTFRT` for a table of version 2000. */
export function viewTail(name: string): XlsRec[] {
	const wide = needsWide(name);
	const string = (out: ByteWriter): ByteWriter => out.u16(name.length).u8(wide ? 1 : 0).chars(name, wide);
	return [
		rec(0x0802, string(new ByteWriter().bytes(hex('02080000010001000000000008001000'))).u16(1).done()),
		rec(0x0810, hex('1008000000000000200000000100000000')),
		rec(0x0864, string(new ByteWriter().bytes(hex('640800000000')).u32(name.length).u16(0)).done()),
		...['640800000002014100000000', '64080000001e00000000000033000000', '640800000001020000000000', '640800000001ff0000000000', '6408000000ff000000000000'].map(
			(text) => rec(0x0864, hex(text)),
		),
	];
}

/** Point the fields of a table at the columns that have their names now. `replaced` tells that new values follow. */
function moveFields(view: PivotView, old: PivotCacheData, names: readonly string[], plan: DerivedPlan, replaced: boolean): void {
	const to = old.fields.map((field, i) => (plan.removed.has(i) ? -1 : names.findIndex((name) => same(name, field.name))));
	// Removed groups leave the table; the field they came from takes the place of the first one.
	const onAxis = (field: number): boolean =>
		view.rows.includes(field) || view.columns.includes(field) || view.pages.some((page) => page.field === field);
	for (const [index, base] of plan.removed) {
		if (base !== undefined && onAxis(index) && !onAxis(base)) {
			view.rows = view.rows.map((field) => (field === index ? base : field));
			view.columns = view.columns.map((field) => (field === index ? base : field));
			for (const page of view.pages) if (page.field === index) Object.assign(page, { field: base, item: ALL_ITEMS });
		}
		view.rows = view.rows.filter((field) => field !== index);
		view.columns = view.columns.filter((field) => field !== index);
		view.pages = view.pages.filter((page) => page.field !== index);
		const kept = view.values.filter((value) => value.field !== index);
		if (kept.length < view.values.length) {
			if (!kept.length && !replaced) refuse('pivot-needs-value');
			const moved = new Map(view.values.map((value, i) => [i, kept.indexOf(value)]));
			view.values = kept;
			for (const field of view.fields) {
				if (field.sortBy >= 0) field.sortBy = moved.get(field.sortBy) ?? -1;
				if (field.showBy < 0) continue;
				field.showBy = moved.get(field.showBy) ?? -1;
				if (field.showBy < 0) field.flags &= ~FIELD_BITS.autoShow;
			}
			if (kept.length === 1) {
				view.rows = view.rows.filter((field) => field !== VALUES);
				view.columns = view.columns.filter((field) => field !== VALUES);
			}
		}
		for (const value of view.values)
			if (value.show >= 1 && value.show <= 4 && value.baseField === index) Object.assign(value, { show: 0, baseField: 0, baseItem: 0 });
	}
	const used = [...view.rows, ...view.columns, ...view.pages.map((page) => page.field), ...view.values.map((value) => value.field)];
	if (used.some((field) => field !== VALUES && to[field]! < 0)) refuse('pivot-field-not-in-source');
	const fields = names.map((_, i) => emptyField(plan.isCalculated(i)));
	view.fields.forEach((field, i) => {
		if (to[i]! >= 0) fields[to[i]!] = field;
	});
	const move = (field: number): number => (field === VALUES ? VALUES : to[field]!);
	view.fields = fields;
	view.rows = view.rows.map(move);
	view.columns = view.columns.map(move);
	for (const page of view.pages) page.field = move(page.field);
	for (const value of view.values) {
		value.field = move(value.field);
		if (value.show >= 1 && value.show <= 4) value.baseField = to[value.baseField] ?? -1;
		else value.baseField = 0;
	}
}

/** Whether two lists of ranges cover the same cells. */
function sameCells(a: readonly XlsRange[], b: readonly XlsRange[]): boolean {
	const [one, other] = [a, b].map((list) => {
		const cells = new Set<number>();
		for (const { firstRow, lastRow, firstCol, lastCol } of list)
			for (let row = firstRow; row <= lastRow; row++) for (let col = firstCol; col <= lastCol; col++) cells.add(row * 256 + col);
		return cells;
	}) as [Set<number>, Set<number>];
	return one.size === other.size && [...one].every((cell) => other.has(cell));
}

/** Settings of Excel 2007 stay with their fields and values. */
function moveNewer(view: PivotView, newer: NewerView, fields: readonly ViewField[], values: readonly PivotView['values'][number][]): void {
	const bits = newer.fields;
	newer.fields = view.fields.map((field) => {
		const from = fields.indexOf(field);
		if (from < 0 && newer.outline) field.flags |= FIELD_BITS.outline;
		return from < 0 ? newField(newer) : bits[from]!;
	});
	newer.filters = newer.filters.flatMap((filter) => {
		const field = view.fields.indexOf(fields[filter.field]!);
		const summary = values[filter.value];
		const value = summary ? view.values.findIndex(({ name }) => same(name, summary.name)) : filter.value;
		return field < 0 || (summary && value < 0) ? [] : [{ ...filter, field, value }];
	});
	const fieldAt = (old: number): number => view.fields.indexOf(fields[old]!);
	const valueAt = (old: number): number => view.values.findIndex(({ name }) => same(name, values[old]!.name));
	newer.sorts = newer.sorts.flatMap((sort) => {
		const field = fieldAt(sort.field);
		const target = view.fields[field];
		const rule = target && moveRule(sort.rule, view, fieldAt, valueAt);
		// Without the row or column, the items stay in the order of the field and are no longer sorted.
		return rule && target && !target.sortAt && sorts({ ...sort, field, rule }, view) ? [{ ...sort, field, rule }] : [];
	});
	placeSorts(view, newer);
	newer.conditions = newer.conditions.flatMap((condition) => {
		const rules = condition.rules.flatMap((rule) => moveRule(rule, view, fieldAt, valueAt) ?? []);
		return rules.length === condition.rules.length ? [{ ...condition, rules }] : [];
	});
}

/** Combinations of the items on the axes that have a calculated one among them. */
function calculatedCells(view: PivotView, cache: PivotCacheData): number {
	let [all, plain] = [1, 1];
	for (const index of [...view.rows, ...view.columns]) {
		const field = cache.fields[index];
		if (!field) continue;
		const { length } = axisItems(field)!;
		all *= length;
		plain *= length - (field.formulas?.length ?? 0);
	}
	return all - plain;
}

/** Give every placed field the items of the new cache, in the order it had; new ones follow. */
function moveItems(view: PivotView, old: PivotCacheData, next: PivotCacheData, names: readonly string[]): void {
	const placed = [...view.rows, ...view.columns, ...view.pages.map((page) => page.field)];
	view.fields.forEach((field, index) => {
		// Excel does not open a table that leaves the items of a field with calculated ones out.
		if (!placed.includes(index) && !next.fields[index]!.formulas) {
			delete field.items;
			return;
		}
		const source = next.fields[index]!;
		const items = axisItems(source)!;
		const stored = old.fields.find((item) => same(item.name, names[index]!));
		const before = (stored && axisItems(stored)) ?? [];
		// Periods and intervals are listed in their own order.
		const natural = source.group?.range !== undefined;
		const known = new Map(items.map((item, i) => [itemKey(item), i]));
		const kept = (field.items ?? []).flatMap((item, from) => {
			const value = before[item.cache];
			// Captions with the limits change with the data.
			const edge = natural && stored?.group?.range?.kind === source.group!.range!.kind && (item.cache === 0 || item.cache === before.length - 1);
			const cache = value === undefined ? undefined : edge ? (item.cache ? items.length - 1 : 0) : known.get(itemKey(value));
			if (cache === undefined) return [];
			const { missing: _, calculated: __, ...rest } = item;
			return [{ from, to: -1, item: { ...rest, cache } }];
		});
		const taken = new Set(kept.map(({ item }) => item.cache));
		if (natural && !stored?.group) kept.length = 0;
		const formulas = new Set(source.formulas?.map(({ item }) => item));
		const order = natural ? items.map((_, i) => i) : sortedItems(items);
		// Excel adds calculated items at the end.
		const added = [...order.filter((cache) => !formulas.has(cache)), ...formulas].filter((cache) => !taken.has(cache));
		field.items = [...kept.map(({ item }) => item), ...added.map((cache) => ({ cache, hidden: false, collapsed: false }))];
		if (natural && added.length) {
			const chosen = field.items;
			field.items = [...chosen].sort((a, b) => a.cache - b.cache);
			for (const entry of kept) entry.to = field.items.indexOf(entry.item);
		}
		for (const item of field.items) if (formulas.has(item.cache)) item.calculated = true;
		const moved = new Map(kept.map(({ from, to }, at) => [from, to < 0 ? at : to]));
		for (const page of view.pages)
			if (page.field === index && page.item !== ALL_ITEMS) page.item = moved.get(page.item) ?? ALL_ITEMS;
		for (const value of view.values)
			if (value.baseField === index && value.show >= 1 && value.show <= 3 && value.baseItem < NEXT - 1)
				value.baseItem = moved.get(value.baseItem) ?? refuse('pivot-item-not-found');
	});
}

/** Applies what a caller asks for to a table. */
class Setup {
	constructor(
		private readonly view: PivotView,
		private readonly names: readonly string[],
		private readonly plan: DerivedPlan,
	) {}

	#field(name: unknown): number {
		if (typeof name !== 'string') return refuse('pivot-field-not-found');
		const found = this.names.findIndex((item) => same(item, name));
		if (found >= 0) return found;
		const caption = this.view.fields.findIndex((field) => field.caption !== undefined && same(field.caption, name));
		return caption >= 0 ? caption : refuse('pivot-field-not-found');
	}

	/** Fields on the axes and the values, before the cache is built. */
	place(input: XlsPivotTableInput): void {
		const { view } = this;
		const list = (names: readonly string[] | undefined, old: readonly number[]): number[] =>
			names ? Array.from(names, (name) => this.#field(name)) : old.filter((field) => field !== VALUES);
		const rows = list(input.rows, view.rows);
		const columns = list(input.columns, view.columns);
		const pages = input.pages ? Array.from(input.pages, (page) => this.#field(typeof page === 'string' ? page : page?.field)) : view.pages.map((page) => page.field);
		const all = [...rows, ...columns, ...pages];
		if (new Set(all).size !== all.length) refuse('pivot-field-used-twice');
		if (all.some((field) => this.plan.isCalculated(field))) refuse('pivot-calculated-field-on-axis');
		if (pages.some((field) => this.plan.hasFormulas(field))) refuse('pivot-calculated-item-on-page');
		if (rows.length > 255 || columns.length > 255) refuse('pivot-table-too-large');
		if (input.pages) view.pages = pages.map((field) => view.pages.find((page) => page.field === field) ?? { field, item: ALL_ITEMS, object: 0 });
		if (input.values) {
			if (!input.values.length) refuse('pivot-needs-value');
			view.values = Array.from(input.values, (value) => this.#value(value));
		}
		const names = view.values.map((value) => value.name.toLowerCase());
		if (new Set(names).size !== names.length || names.some((name) => this.names.some((field) => same(field, name)))) refuse('pivot-value-name-in-use');
		const axis = input.valuesAxis ?? (view.columns.includes(VALUES) || view.valuesAxis === 2 ? 'columns' : 'rows');
		if (axis !== 'rows' && axis !== 'columns') refuse('invalid-pivot-table');
		const old = axis === 'rows' ? view.rows : view.columns;
		view.valuesAxis = axis === 'rows' ? 1 : 2;
		const target = axis === 'rows' ? rows : columns;
		if (view.values.length > 1) {
			const at = old.indexOf(VALUES);
			const inside = at < 0 || at === old.length - 1 || at > target.length;
			target.splice(inside ? target.length : at, 0, VALUES);
		}
		view.rows = rows;
		view.columns = columns;
		// The first bit stands for the last row, the total of each column.
		const totals = input.grandTotals;
		if (totals?.rows !== undefined) view.flags = totals.rows ? view.flags | 2 : view.flags & ~2;
		if (totals?.columns !== undefined) view.flags = totals.columns ? view.flags | 1 : view.flags & ~1;
		for (const [name, change] of Object.entries(input.fields ?? {})) this.#caption(this.#field(name), change);
	}

	#caption(index: number, { caption }: XlsPivotFieldInput): void {
		if (caption === undefined) return;
		const field = this.view.fields[index]!;
		if (caption === null || caption === '') {
			delete field.caption;
			return;
		}
		if (typeof caption !== 'string' || caption.length > 255) refuse('invalid-pivot-caption');
		const used =
			this.names.some((name, i) => i !== index && same(name, caption)) ||
			this.view.fields.some((other) => other !== field && other.caption !== undefined && same(other.caption, caption)) ||
			this.view.values.some((value) => same(value.name, caption));
		if (used) refuse('pivot-caption-in-use');
		field.caption = caption;
	}

	#value(input: XlsPivotValueInput): PivotView['values'][number] {
		const field = this.#field(input?.field);
		const fn = PIVOT_FUNCTIONS.indexOf(input.function ?? 'sum');
		if (fn < 0) refuse('invalid-pivot-function');
		if (this.plan.isGroup(field)) refuse('pivot-group-has-no-value');
		// The formula already works on sums.
		if (fn && this.plan.isCalculated(field)) refuse('invalid-pivot-function');
		const known = this.view.values.find((value) => value.field === field && value.fn === fn && (input.name === undefined || same(value.name, input.name)));
		const name = input.name ?? known?.name ?? `${LABELS[PIVOT_FUNCTIONS[fn]!]} of ${this.names[field]!}`;
		if (typeof name !== 'string' || !name || name.length > 255) refuse('invalid-pivot-caption');
		return { show: 0, baseField: 0, baseItem: 0, numFmt: 0, ...known, field, fn, name };
	}

	/** Settings that name items, once the cache has them. */
	items(input: XlsPivotTableInput, cache: PivotCacheData, numberFormat: (code: string) => number): void {
		const { view } = this;
		const item = (field: number, value: XlsCellValue): number => {
			const { items } = view.fields[field]!;
			if (!items) return refuse('pivot-field-not-on-axis');
			const at = items.findIndex((entry) => {
				const stored = axisItems(cache.fields[field]!)![entry.cache]!;
				const plain = typeof stored === 'object' && stored !== null && 'date' in stored ? stored.date : stored;
				return itemKey(plain) === itemKey(value) || (typeof value === 'string' && entry.name !== undefined && same(entry.name, value));
			});
			return at >= 0 ? at : refuse('pivot-item-not-found');
		};
		const value = (name: string): number => {
			const at = view.values.findIndex((entry) => typeof name === 'string' && same(entry.name, name));
			return at >= 0 ? at : refuse('pivot-value-not-found');
		};
		for (const [name, change] of Object.entries(input.fields ?? {})) {
			const index = this.#field(name);
			const field = view.fields[index]!;
			const bit = (mask: number, on: boolean): void => {
				field.flags = (on ? field.flags | mask : field.flags & ~mask) >>> 0;
			};
			if (change.order) {
				const first = Array.from(change.order, (entry) => item(index, entry));
				const rest = field.items!.map((_, i) => i).filter((i) => !first.includes(i));
				if (new Set(first).size !== first.length) refuse('pivot-item-used-twice');
				const items = field.items!;
				const order = [...first, ...rest];
				for (const page of view.pages) if (page.field === index && page.item !== ALL_ITEMS) page.item = order.indexOf(page.item);
				for (const entry of view.values)
					if (entry.baseField === index && entry.baseItem < PREVIOUS) entry.baseItem = Math.max(0, order.indexOf(entry.baseItem));
				field.items = order.map((i) => items[i]!);
				field.sortAt = [];
				bit(FIELD_BITS.autoSort, false);
			}
			if (change.sort !== undefined) {
				const by = typeof change.sort === 'string' ? { order: change.sort, by: undefined, at: undefined } : change.sort;
				if (!['ascending', 'descending', 'manual'].includes(by.order)) refuse('invalid-pivot-sort');
				bit(FIELD_BITS.autoSort, by.order !== 'manual');
				bit(FIELD_BITS.ascending, by.order !== 'descending');
				field.sortBy = by.order === 'manual' || by.by === undefined ? -1 : value(by.by);
				const at = by.at === undefined ? [] : Object.entries(by.at as Readonly<Record<string, XlsCellValue>>);
				if (at.length && (field.sortBy < 0 || !view.rest.some(isNewer))) refuse(field.sortBy < 0 ? 'invalid-pivot-sort' : 'pivot-version-not-supported');
				field.sortAt = at.map(([name, entry]) => {
					const place = this.#field(name);
					return { field: place, item: view.fields[place]!.items![item(place, entry)]! };
				});
			}
			if (change.hidden) {
				const hidden = new Set(Array.from(change.hidden, (entry) => item(index, entry)));
				if (!field.items || hidden.size >= field.items.length) refuse('pivot-needs-visible-item');
				field.items.forEach((entry, i) => (entry.hidden = hidden.has(i)));
			}
			if (change.collapsed) {
				const collapsed = new Set(Array.from(change.collapsed, (entry) => item(index, entry)));
				field.items!.forEach((entry, i) => (entry.collapsed = collapsed.has(i)));
			}
			if (change.showAll !== undefined) bit(FIELD_BITS.showAll, change.showAll === true);
			// The totals of a cube are its own. Excel drops other functions at the next refresh.
			if (typeof change.subtotals === 'object' && isCube(view)) refuse('pivot-cube-subtotal-function');
			if (change.subtotals !== undefined) field.subtotals = subtotalBits(change.subtotals);
			if (change.layout !== undefined) {
				if (!['tabular', 'outline'].includes(change.layout)) refuse('invalid-pivot-table');
				bit(FIELD_BITS.outline, change.layout === 'outline');
			}
			if (change.subtotalsAtTop !== undefined) bit(FIELD_BITS.subtotalsAtTop, change.subtotalsAtTop === true);
			if (change.blankLines !== undefined) bit(FIELD_BITS.blankRow, change.blankLines === true);
			if (change.top !== undefined) {
				bit(FIELD_BITS.autoShow, change.top !== null);
				field.showBy = change.top ? value(change.top.by) : -1;
				if (change.top) {
					const { count, bottom } = change.top;
					if (!Number.isInteger(count) || count < 1 || count > 255) refuse('invalid-pivot-filter');
					bit(FIELD_BITS.top, !bottom);
					field.flags = ((field.flags & 0xffffff) | (count << 24)) >>> 0;
				}
			}
		}
		Array.from(input.pages ?? []).forEach((page, i) => {
			if (typeof page === 'string' || page.item === undefined) return;
			view.pages[i]!.item = page.item === null && !axisItems(cache.fields[view.pages[i]!.field]!)!.includes(null) ? ALL_ITEMS : item(view.pages[i]!.field, page.item);
		});
		Array.from(input.values ?? []).forEach(({ numFmt, showAs }, i) => {
			const entry = view.values[i]!;
			if (numFmt !== undefined) entry.numFmt = numFmt === 'General' ? 0 : numberFormat(numFmt);
			if (showAs === undefined) return;
			if (showAs === null) {
				Object.assign(entry, { show: 0, baseField: 0, baseItem: 0 });
				return;
			}
			const show = PIVOT_SHOW.indexOf(showAs.type);
			if (show < 1) refuse('invalid-pivot-calculation');
			entry.show = show;
			entry.baseField = 0;
			entry.baseItem = 0;
			if (show > 4) return;
			entry.baseField = this.#field(showAs.field);
			if (!view.rows.includes(entry.baseField) && !view.columns.includes(entry.baseField)) refuse('pivot-field-not-on-axis');
			if (show === 4) return;
			if (showAs.item === undefined) refuse('pivot-item-not-found');
			const relative = typeof showAs.item === 'object' && showAs.item !== null && 'relative' in showAs.item ? showAs.item.relative : undefined;
			entry.baseItem = relative === 'previous' ? PREVIOUS : relative === 'next' ? NEXT : item(entry.baseField, showAs.item as XlsCellValue);
		});
		for (const field of view.fields) {
			if (field.sortBy >= view.values.length) field.sortBy = -1;
			if (field.showBy >= view.values.length) {
				field.showBy = -1;
				field.flags &= ~FIELD_BITS.autoShow;
			}
		}
		for (const entry of view.values)
			if (entry.show >= 1 && entry.show <= 4 && ![...view.rows, ...view.columns].includes(entry.baseField)) refuse('pivot-field-not-on-axis');
	}
}

const LABELS: Readonly<Record<XlsPivotFunction, string>> = {
	sum: 'Sum',
	count: 'Count',
	average: 'Average',
	max: 'Max',
	min: 'Min',
	product: 'Product',
	countNumbers: 'Count',
	stdDev: 'StdDev',
	stdDevP: 'StdDevp',
	var: 'Var',
	varP: 'Varp',
};

function subtotalBits(input: boolean | readonly XlsPivotFunction[]): number {
	if (typeof input === 'boolean') return input ? 1 : 0;
	return Array.from(input).reduce((bits, name) => {
		const at = PIVOT_FUNCTIONS.indexOf(name);
		return at >= 0 ? bits | (2 << at) : refuse('invalid-pivot-function');
	}, 0);
}
