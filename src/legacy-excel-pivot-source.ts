/**
 * Where the data of a pivot table comes from (`SXSRC`, MS-XLS 2.1.7.20.3): cells, a defined
 * name, or several ranges that are consolidated.
 *
 * @module legacy-excel-pivot-source
 */
import { cubeQuery, type XlsPivotCubeSource } from './legacy-excel-pivot-cube-source.js';
import { outsideFile, outsidePlace, queryRecords, type OutsidePlace, type XlsPivotQueryInput } from './legacy-excel-pivot-outside.js';
import { ByteWriter, needsWide, refuse, XlsRefusal } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsConsolidatedRange, XlsPivotSource, XlsRange, XlsWorkbook } from './legacy-excel-workbook-types.js';

const RANGE = 0x0051;
const NAMED = 0x0052;
const BUILTIN = 0x01b5;
const TABLE = 0x00d0;
const PAGE_LIST = 0x00d1;
const PAGE_ITEMS = 0x00d2;
const STRING = 0x00cd;
/** `SXVS` of consolidated ranges. */
export const CONSOLIDATED = 4;
const MAX_PAGES = 4;
const BLANK = 0xffff;
const AUTOMATIC = 0x8000;
/** Records that name a source of cells. */
export const SOURCE_OPS: ReadonlySet<number> = new Set([RANGE, NAMED, BUILTIN, TABLE, PAGE_LIST, PAGE_ITEMS, STRING]);
/** Excel's names of the fields; page fields are numbered. */
const FIELDS = ['Row', 'Column', 'Value'];

/** A record, however the caller stores it. */
export interface Item {
	op: number;
	data: Uint8Array;
}

/**
 * Cells including the header row, or a defined name for them; `sheet` for a name that belongs to a
 * sheet. `workbook` is the path of another workbook that has them.
 */
export type XlsPivotSourceCells = { range: XlsRange; sheet: string; workbook?: string } | { name: string; sheet?: string; workbook?: string };

/**
 * Ranges with labels in the first row and the first column. The table has the fields `Row`,
 * `Column` and `Value`, and `Page1` to `Page4` for the texts in `items`.
 */
export interface XlsConsolidationInput {
	/**
	 * `items` names the range in each page field, `null` for none; every range has the same number
	 * of them. Without any, the ranges are the items `Item1`, `Item2` and so on of one page field.
	 */
	ranges: readonly (XlsPivotSourceCells & { items?: readonly (string | null)[] })[];
}

/** `XLUnicodeStringNoCch`. */
export function characters(r: ByteReader, count: number): string {
	const wide = (r.u8() & 1) !== 0;
	return count * (wide ? 2 : 1) > r.remaining ? '' : r.chars(count, wide);
}

const INTERNAL = '\u0002';

export function readSource(kind: number, item: Item | undefined): XlsPivotSource {
	if (kind !== 1 || !item) return { type: kind === 4 ? 'consolidation' : kind === 2 ? 'query' : 'other' };
	const r = new ByteReader(item.data);
	if (item.op === RANGE) {
		const [firstRow, lastRow, firstCol, lastCol] = [r.u16(), r.u16(), r.u8(), r.u8()];
		const file = characters(r, r.u16());
		const range = { firstRow, lastRow, firstCol, lastCol };
		if (file[0] !== INTERNAL) return { type: 'other', ...withPlace(outsidePlace(file), { range }) };
		return { type: 'range', sheet: file.slice(1), range };
	}
	if (item.op !== NAMED) return { type: 'other' };
	const name = characters(r, r.u16());
	const length = r.u16();
	if (!length) return { type: 'name', name };
	const file = characters(r, length);
	return file[0] === INTERNAL ? { type: 'name', name, sheet: file.slice(1) } : { type: 'other', ...withPlace(outsidePlace(file), { name }) };
}

const withPlace = <T>(place: OutsidePlace | undefined, rest: T): (OutsidePlace & T) | undefined => place && { ...place, ...rest };

export interface Consolidation {
	/** Records that name the ranges. */
	sources: Item[];
	/** Text of each range in each page field. */
	items: (string | null)[][];
	pages: number;
	automatic: boolean;
}

/** Decodes `SXTBL`, starting at its first record. */
export function readConsolidation(items: readonly Item[], at: number): Consolidation {
	const take = (op: number, size: number): ByteReader => {
		const item = items[at++];
		return item?.op === op && item.data.length >= size ? new ByteReader(item.data) : refuse('pivot-source-not-supported');
	};
	const head = take(TABLE, 6);
	const [count, places, flags] = [head.u16(), head.u16(), head.u16()];
	const pages = flags & ~AUTOMATIC;
	if (places !== count || pages > MAX_PAGES) refuse('pivot-source-not-supported');
	const sources: Item[] = [];
	while (sources.length < count) {
		const item = items[at++];
		if (!item || ![RANGE, NAMED, BUILTIN].includes(item.op)) return refuse('pivot-source-not-supported');
		sources.push(item);
	}
	const indexes = sources.map(() => {
		const r = take(PAGE_ITEMS, pages * 2);
		return Array.from({ length: pages }, () => r.u16());
	});
	const lists = Array.from({ length: pages }, () => {
		const size = take(PAGE_LIST, 2).u16();
		if (size > items.length) refuse('pivot-source-not-supported');
		return Array.from({ length: size }, () => {
			const r = take(STRING, 2);
			const length = r.u16();
			return length && length !== 0xffff ? characters(r, length) : '';
		});
	});
	return {
		sources,
		pages,
		automatic: (flags & AUTOMATIC) !== 0,
		items: indexes.map((list) => list.map((index, page) => (index === BLANK ? null : (lists[page]![index] ?? null)))),
	};
}

export function describeConsolidation(items: readonly Item[], at: number): XlsPivotSource {
	try {
		const { sources, items: texts } = readConsolidation(items, at);
		return {
			type: 'consolidation',
			ranges: sources.map((source, i): XlsConsolidatedRange => {
				const { type: _, ...cells } = readSource(1, source);
				return { ...cells, items: texts[i]! };
			}),
		};
	} catch (error) {
		if (error instanceof XlsRefusal) return { type: 'consolidation' };
		throw error;
	}
}

/** Names of the fields of consolidated ranges. */
export const consolidatedFields = (pages: number): string[] => [
	...FIELDS,
	...Array.from({ length: pages }, (_, i) => `Page${i + 1}`),
];

function consolidation(workbook: XlsWorkbook, { ranges }: XlsConsolidationInput): Item[] {
	if (!Array.isArray(ranges) || !ranges.length || ranges.length > 255) return refuse('invalid-pivot-source');
	const list = ranges as XlsConsolidationInput['ranges'];
	const automatic = list.every((range) => range?.items === undefined);
	const texts = list.map((range, i) => (automatic ? [`Item${i + 1}`] : range?.items));
	const pages = texts[0]?.length ?? 0;
	const lists: string[][] = Array.from({ length: Math.min(pages, MAX_PAGES) }, () => []);
	const indexes = texts.map((items) => {
		if (!Array.isArray(items) || items.length !== pages || pages > MAX_PAGES) return refuse('invalid-pivot-source');
		return (items as (string | null)[]).map((text, page) => {
			if (text === null) return BLANK;
			if (typeof text !== 'string' || !text || text.length > 255) return refuse('invalid-pivot-source');
			const at = lists[page]!.findIndex((other) => sameText(other, text));
			return at >= 0 ? at : lists[page]!.push(text) - 1;
		});
	});
	const sources = list.map((range) => {
		if ('range' in range && range.range.lastCol <= range.range.firstCol) refuse('invalid-range');
		return sourceRecord(workbook, range);
	});
	const words = (values: readonly number[]): Uint8Array =>
		values.reduce((out, value) => out.u16(value), new ByteWriter()).done();
	return [
		{ op: TABLE, data: words([list.length, list.length, pages | (automatic ? AUTOMATIC : 0)]) },
		...sources,
		...indexes.map((items) => ({ op: PAGE_ITEMS, data: words(items) })),
		...lists.flatMap((items) => [
			{ op: PAGE_LIST, data: words([items.length]) },
			...items.map((text) => {
				const wide = needsWide(text);
				return { op: STRING, data: new ByteWriter().u16(text.length).u8(wide ? 1 : 0).chars(text, wide).done() };
			}),
		]),
	];
}

/** The records of a source and its `SXVS` type. */
export function sourceRecords(
	workbook: XlsWorkbook,
	source: XlsPivotSourceCells | XlsConsolidationInput | XlsPivotQueryInput | XlsPivotCubeSource,
): { kind: number; records: Item[] } {
	if ('hierarchies' in source || 'cube' in source) return { kind: 2, records: cubeQuery(source as XlsPivotCubeSource) };
	if ('query' in source) return { kind: 2, records: queryRecords(source) };
	if ('ranges' in source) return { kind: CONSOLIDATED, records: consolidation(workbook, source) };
	return { kind: 1, records: [sourceRecord(workbook, source)] };
}

const sameText = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

export function sourceRecord(workbook: XlsWorkbook, source: XlsPivotSourceCells): Item {
	if (source.workbook !== undefined) return outsideRecord(source as XlsPivotSourceCells & { workbook: string });
	if ('name' in source) {
		const { sheet: owner } = source;
		const local = owner === undefined ? undefined : workbook.sheets.findIndex((item) => sameText(item.name, owner));
		if (local === -1) refuse('sheet-not-found');
		const known = workbook.names.find(
			(item) => item.localSheet === local && sameText(item.name, source.name),
		);
		if (!known) refuse('name-not-found');
		const wide = needsWide(known.name);
		const out = new ByteWriter().u16(known.name.length).u8(wide ? 1 : 0).chars(known.name, wide);
		if (local === undefined) return { op: NAMED, data: out.u16(0).done() };
		const place = INTERNAL + workbook.sheets[local]!.name;
		const widePlace = needsWide(place);
		out.u16(place.length).u8(widePlace ? 1 : 0).chars(place, widePlace);
		return { op: NAMED, data: out.done() };
	}
	checkRange(source.range);
	const sheet = workbook.sheets.find((item) => sameText(item.name, source.sheet));
	if (sheet?.kind !== 'worksheet') refuse('sheet-not-found');
	const wide = needsWide(sheet.name);
	const out = place(source.range).u16(sheet.name.length + 1).u8(wide ? 1 : 0).chars(INTERNAL + sheet.name, wide);
	return { op: RANGE, data: out.done() };
}

const place = ({ firstRow, lastRow, firstCol, lastCol }: XlsRange): ByteWriter => new ByteWriter().u16(firstRow).u16(lastRow).u8(firstCol).u8(lastCol);

function checkRange(range: XlsRange): void {
	const { firstRow, lastRow, firstCol, lastCol } = range;
	const whole = [firstRow, lastRow, firstCol, lastCol].every(Number.isInteger);
	if (!whole || firstRow < 0 || firstCol < 0 || lastRow > 65535 || lastCol > 255) refuse('invalid-range');
	// A header row and at least one row of data.
	if (lastRow <= firstRow || lastCol < firstCol) refuse('invalid-range');
}

/** `DConRef` or `DConName` for another workbook. */
function outsideRecord(source: XlsPivotSourceCells & { workbook: string }): Item {
	const ranged = 'range' in source;
	if (ranged) checkRange(source.range);
	else if (typeof source.name !== 'string' || !source.name || source.name.length > 255) refuse('invalid-external-name');
	const file = outsideFile({ workbook: source.workbook, ...(ranged || source.sheet !== undefined ? { sheet: source.sheet! } : {}) });
	const string = (out: ByteWriter, text: string): ByteWriter => {
		const wide = needsWide(text);
		return out.u16(text.length).u8(wide ? 1 : 0).chars(text, wide);
	};
	return ranged
		? { op: RANGE, data: string(place(source.range), file).done() }
		: { op: NAMED, data: string(string(new ByteWriter(), source.name), file).done() };
}

