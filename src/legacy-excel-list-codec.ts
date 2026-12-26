/**
 * Lists taken apart and put together again: `TableFeatureType` and its columns
 * (MS-XLS 2.5.266, 2.5.133), and the `List12` records with their looks.
 *
 * @module legacy-excel-list-codec
 */
import { AUTO_FILTER_12, readExtendedFilter, readFilterBody, type XlsFilter } from './legacy-excel-auto-filter.js';
import { isListRecord, joinList, serverFieldSize, serverTailSize, type XlsList } from './legacy-excel-list-record.js';
import { ByteWriter, needsWide, rec, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

const FEATURE11 = 0x0872;
const FEATURE12 = 0x0878;
export const LIST_STYLE = 0x0877;
export const QUERY_LIST = 3;
export const SHAREPOINT = 1;
const FIXED_SIZE = 64;
const NO_STYLE = 0xffffffff;
const AUTO_FILTER = 0x02;
const PERSISTENT_FILTER = 0x04;
const DELETED_ROWS = 0x20;
const TOTAL_SHOWN = 0x40;
const NEEDS_COMMIT = 0x100;
const COMPRESSED = 0x2000;
const CHANGED_ROWS = 0x8000;
const REFUSED_CELLS = 0x200000;
const SINGLE_CELL = 0x0200;
const PROVIDER = 0x4000;
const ENTRY = 0x100000;

const HAS_BUTTON = 0x01;
const BUTTON_HIDDEN = 0x02;
const HAS_XML = 0x04;
const HAS_FORMULA = 0x08;
const HAS_TOTAL_FORMULA = 0x80;
const HAS_TOTAL_ARRAY = 0x100;
const HAS_STYLE = 0x200;
const HAS_TOTAL_TEXT = 0x400;

const TOTALS = ['none', 'average', 'count', 'countNumbers', 'max', 'min', 'sum', 'stdDev', 'var', 'custom'] as const;
/** What the total row shows below a column; `custom` is a formula of its own. */
export type XlsListTotal = (typeof TOTALS)[number];
/** First argument of `SUBTOTAL` for each of them; hidden rows do not count. */
export const SUBTOTALS: Readonly<Record<string, number>> = {
	average: 101, count: 103, countNumbers: 102, max: 104, min: 105, sum: 109, stdDev: 107, var: 110,
};
export const totalCode = (total: XlsListTotal): number => TOTALS.indexOf(total);

export interface XlsListColumn {
	name: string;
	total: XlsListTotal;
	/** False when the column has no filter button although the list has them. */
	filterButton: boolean;
	filter?: XlsFilter;
}

export interface XlsListStyle {
	/** Such as `TableStyleMedium2`; none for a plain list. */
	name?: string;
	firstColumn: boolean;
	lastColumn: boolean;
	rowStripes: boolean;
	columnStripes: boolean;
}

/** A column with everything its record holds. */
export interface ListField {
	id: number;
	type: number;
	xmlType: number;
	total: number;
	flags: number;
	/** `DXFN12List` and style number of the total and of new rows. */
	totalFormat: Uint8Array;
	totalStyle: number;
	rowFormat: Uint8Array;
	rowStyle: number;
	/** Name in the data source. */
	source: string;
	caption: string;
	/** `AUTOFILTER` body from its column number on. */
	filter: Uint8Array;
	xml: Uint8Array;
	formula?: Uint8Array;
	totalFormula?: Uint8Array;
	totalText?: string;
	/** Settings of the column on a SharePoint server. */
	server?: Uint8Array;
	query?: number;
	headerFormat: Uint8Array;
	headerStyle?: string;
}

export interface ListData {
	range: XlsRange;
	source: number;
	id: number;
	header: boolean;
	total: boolean;
	/** Number of the next new column. */
	nextField: number;
	build: number;
	/** `lPosStmCache` to the hash of a SharePoint list, kept as it is. */
	link: Uint8Array;
	/** Rows and cells of a SharePoint list that were changed, as they are. */
	changes?: Uint8Array;
	flags: number;
	name: string;
	/** Name of the cryptographic provider behind the hash of a SharePoint list. */
	provider?: string;
	entry?: string;
	fields: ListField[];
}

/** Undefined for anything that does not have the documented layout. */
export function readList({ data }: XlsRec): ListData | undefined {
	const view = viewOf(data);
	let at = 0;
	const u16 = (): number => view.getUint16((at += 2) - 2, true);
	const u32 = (): number => view.getUint32((at += 4) - 4, true);
	const take = (length: number): Uint8Array => {
		at += length;
		if (at > data.length) throw new RangeError('list');
		return data.slice(at - length, at);
	};
	const text = (): string => {
		const count = u16();
		const wide = view.getUint8(at++) & 1;
		const raw = viewOf(take(count * (wide ? 2 : 1)));
		return Array.from({ length: count }, (_, i) =>
			String.fromCharCode(wide ? raw.getUint16(i * 2, true) : raw.getUint8(i)),
		).join('');
	};
	try {
		at = 19;
		if (u16() !== 1) return undefined;
		at = 27;
		const range = { firstRow: u16(), lastRow: u16(), firstCol: u16(), lastCol: u16() };
		const base = at;
		const source = u32();
		const id = u32();
		const header = u32() !== 0;
		const total = u32() !== 0;
		const nextField = u32();
		if (u32() !== FIXED_SIZE) return undefined;
		const build = u32();
		const flags = u32();
		const link = take(base + FIXED_SIZE - at);
		const name = text();
		const count = u16();
		if (count !== range.lastCol - range.firstCol + 1 || flags & SINGLE_CELL) return undefined;
		const provider = flags & PROVIDER ? text() : undefined;
		const entry = flags & ENTRY ? text() : undefined;
		const fields: ListField[] = [];
		for (let i = 0; i < count; i++) {
			const head = { id: u32(), type: u32(), xmlType: u32(), total: u32() };
			const totalSize = u32();
			const totalStyle = u32();
			const own = u32();
			const rowSize = u32();
			const rowStyle = u32();
			const names = { source: text(), caption: text() };
			const formats = { totalFormat: take(totalSize), rowFormat: take(rowSize) };
			let filter: Uint8Array = new Uint8Array();
			if (flags & AUTO_FILTER) {
				const size = u32();
				at += 2;
				filter = take(size);
			}
			const xmlAt = at;
			if (own & HAS_XML)
				for (let left = u16(); left > 0; left--) {
					take(8);
					text();
				}
			const xml = data.slice(xmlAt, at);
			const formula = own & HAS_FORMULA ? take(u16()) : undefined;
			const totalFormula = own & HAS_TOTAL_FORMULA ? take(u16()) : undefined;
			if (own & HAS_TOTAL_ARRAY) return undefined;
			const totalText = own & HAS_TOTAL_TEXT ? text() : undefined;
			const server = source === SHAREPOINT ? take(serverFieldSize(data, at, head.type)) : undefined;
			const query = source === QUERY_LIST ? u32() : undefined;
			const headerFormat = header ? new Uint8Array() : take(u32());
			const headerStyle = !header && own & HAS_STYLE ? text() : undefined;
			fields.push({
				...head, flags: own, totalStyle, rowStyle, ...names, ...formats, filter, xml, headerFormat,
				...(formula ? { formula } : {}),
				...(totalFormula ? { totalFormula } : {}),
				...(totalText !== undefined ? { totalText } : {}),
				...(server ? { server } : {}),
				...(query !== undefined ? { query } : {}),
				...(headerStyle !== undefined ? { headerStyle } : {}),
			});
		}
		const changes = source === SHAREPOINT ? take(serverTailSize(data, at, flags)) : undefined;
		if (at !== data.length) return undefined;
		return {
			range, source, id, header, total, nextField, build, link, flags, name, fields,
			...(changes?.length ? { changes } : {}),
			...(provider !== undefined ? { provider } : {}),
			...(entry !== undefined ? { entry } : {}),
		};
	} catch (error) {
		if (error instanceof RangeError) return undefined;
		throw error;
	}
}

const stringOf = (value: string): Uint8Array => {
	const wide = needsWide(value);
	return new ByteWriter().u16(value.length).u8(wide ? 1 : 0).chars(value, wide).done();
};

/** Whether Excel 2003 can read the list; others are in a record it skips. */
const isPlain = ({ header, source, fields }: ListData): boolean =>
	header && source !== QUERY_LIST && !fields.some(({ totalFormula }) => totalFormula);

/** The list as one record, not yet split. */
export function writeList(list: ListData): XlsRec {
	const { range, fields, source } = list;
	const plain = isPlain(list);
	const op = plain ? FEATURE11 : FEATURE12;
	const area = (out: ByteWriter): ByteWriter =>
		out.u16(range.firstRow).u16(range.lastRow).u16(range.firstCol).u16(range.lastCol);
	const out = area(new ByteWriter().u16(op).u16(plain || source !== QUERY_LIST ? 1 : 0));
	out.u16(5).u8(0).u32(0).u16(1).u32(0).u16(0);
	area(out);
	let flags = list.flags & ~(TOTAL_SHOWN | PROVIDER | ENTRY);
	if (list.total) flags |= TOTAL_SHOWN;
	if (list.provider !== undefined) flags |= PROVIDER;
	if (list.entry !== undefined) flags |= ENTRY;
	out.u32(source).u32(list.id).u32(list.header ? 1 : 0).u32(list.total ? 1 : 0).u32(list.nextField);
	out.u32(FIXED_SIZE).u32(list.build).u32(flags).bytes(list.link).bytes(stringOf(list.name)).u16(fields.length);
	if (list.provider !== undefined) out.bytes(stringOf(list.provider));
	if (list.entry !== undefined) out.bytes(stringOf(list.entry));
	for (const field of fields) {
		out.u32(field.id).u32(field.type).u32(field.xmlType).u32(field.total).u32(field.totalFormat.length).u32(field.totalStyle);
		// Excel 2003 takes the label of a total row from its cell.
		const label = plain ? undefined : field.totalText;
		out.u32(label === undefined ? field.flags & ~HAS_TOTAL_TEXT : field.flags | HAS_TOTAL_TEXT);
		out.u32(field.rowFormat.length).u32(field.rowStyle);
		out.bytes(stringOf(field.source)).bytes(stringOf(field.caption)).bytes(field.totalFormat).bytes(field.rowFormat);
		if (flags & AUTO_FILTER) out.u32(field.filter.length).u16(0xffff).bytes(field.filter);
		out.bytes(field.xml);
		if (field.formula) out.u16(field.formula.length).bytes(field.formula);
		if (field.totalFormula) out.u16(field.totalFormula.length).bytes(field.totalFormula);
		if (label !== undefined) out.bytes(stringOf(label));
		if (field.server) out.bytes(field.server);
		if (field.query !== undefined) out.u32(field.query);
		if (!list.header) {
			out.u32(field.headerFormat.length).bytes(field.headerFormat);
			if (field.headerStyle !== undefined) out.bytes(stringOf(field.headerStyle));
		}
	}
	if (list.changes) out.bytes(list.changes);
	return rec(op, out.done());
}

/** A new column, `id` and `query` apart. */
export function newField(id: number, caption: string, filtered: boolean): ListField {
	return {
		id, type: 0, xmlType: 0, total: 0, flags: filtered ? HAS_BUTTON : 0,
		totalFormat: new Uint8Array(), totalStyle: NO_STYLE, rowFormat: new Uint8Array(), rowStyle: NO_STYLE,
		source: String(id), caption, filter: new Uint8Array(), xml: new Uint8Array(), headerFormat: new Uint8Array(),
	};
}

export const newList = (id: number, name: string, range: XlsRange): ListData => ({
	range, source: 0, id, header: true, total: false, nextField: 1, build: 0x77a1, link: new Uint8Array(32),
	flags: 0xdf0800 & ~ENTRY, name, entry: String(id), fields: [],
});

/** Fields of a list that no longer gets its data from a server or an XML map. */
export function unlinkList(list: ListData): void {
	list.source = 0;
	list.link = new Uint8Array(32);
	list.flags &= ~(DELETED_ROWS | NEEDS_COMMIT | COMPRESSED | CHANGED_ROWS | REFUSED_CELLS);
	delete list.changes;
	delete list.provider;
	for (const field of list.fields) {
		field.type = field.xmlType = 0;
		field.flags &= ~(HAS_XML | HAS_FORMULA);
		field.xml = new Uint8Array();
		delete field.formula;
		delete field.server;
	}
}

export const hasFilterButtons = ({ flags }: ListData): boolean => (flags & AUTO_FILTER) !== 0;

export function setFilterButtons(list: ListData, on: boolean): void {
	list.flags = (list.flags & ~(AUTO_FILTER | PERSISTENT_FILTER)) | (on ? AUTO_FILTER | PERSISTENT_FILTER : 0);
	for (const field of list.fields) {
		field.flags = (field.flags & ~(HAS_BUTTON | BUTTON_HIDDEN)) | (on ? HAS_BUTTON : 0);
		if (!on) field.filter = new Uint8Array();
	}
}

/** The button of one column in a list that has them. */
export function setFieldButton(field: ListField, on: boolean): void {
	field.flags = (field.flags & ~BUTTON_HIDDEN) | (on ? 0 : BUTTON_HIDDEN);
}

/** Set the result below a column; `text` is a label, `formula` the tokens of a formula of its own. */
export function setFieldTotal(field: ListField, total: XlsListTotal, rest: { formula?: Uint8Array; text?: string } = {}): void {
	field.total = totalCode(total);
	field.flags &= ~(HAS_TOTAL_FORMULA | HAS_TOTAL_ARRAY | HAS_TOTAL_TEXT);
	delete field.totalFormula;
	delete field.totalText;
	if (rest.formula) {
		field.totalFormula = rest.formula;
		field.flags |= HAS_TOTAL_FORMULA;
	}
	if (rest.text) field.totalText = rest.text;
}

const LOOKS = [0x01, 0x02, 0x04, 0x08] as const;
/** The records with the looks and the shown name of a list. */
export function lookRecords(id: number, name: string, style: XlsListStyle): XlsRec[] {
	const head = (kind: number): ByteWriter => new ByteWriter().u16(LIST_STYLE).bytes(new Uint8Array(10)).u16(kind).u32(id);
	const block = head(0);
	// Formats of the header, the data and the total row that no style gives.
	for (let i = 0; i < 3; i++) block.u32(0).u32(NO_STYLE);
	const set = [style.firstColumn, style.lastColumn, style.rowStripes, style.columnStripes];
	let flags = LOOKS.reduce((sum, bit, i) => sum | (set[i] ? bit : 0), 0);
	if (style.name) flags |= 0x40;
	const styleName = style.name ?? '';
	const wide = needsWide(styleName);
	return [
		rec(LIST_STYLE, block.bytes(new Uint8Array(12)).done()),
		rec(LIST_STYLE, head(1).u16(flags).u16(styleName.length).u8(wide ? 1 : 0).chars(styleName, wide).done()),
		rec(LIST_STYLE, head(2).bytes(stringOf(name)).bytes(stringOf('')).done()),
	];
}

/** Looks of every list, by its number. */
export function readLooks(records: readonly XlsRec[]): Map<number, { style?: XlsListStyle; name?: string }> {
	const out = new Map<number, { style?: XlsListStyle; name?: string }>();
	for (const { op, data } of records) {
		if (op !== LIST_STYLE || data.length < 21) continue;
		const view = viewOf(data);
		const kind = view.getUint16(12, true);
		if (kind !== 1 && kind !== 2) continue;
		const at = kind === 1 ? 20 : 18;
		if (data.length < at + 3) continue;
		const count = view.getUint16(at, true);
		const wide = data[at + 2]! & 1;
		if (at + 3 + count * (wide ? 2 : 1) > data.length) continue;
		const text = Array.from({ length: count }, (_, i) =>
			String.fromCharCode(wide ? view.getUint16(at + 3 + i * 2, true) : data[at + 3 + i]!),
		).join('');
		const id = view.getUint32(14, true);
		const known = out.get(id) ?? {};
		if (kind === 2) known.name = text;
		else {
			const flags = view.getUint16(18, true);
			known.style = {
				...(text ? { name: text } : {}),
				firstColumn: (flags & LOOKS[0]) !== 0,
				lastColumn: (flags & LOOKS[1]) !== 0,
				rowStripes: (flags & LOOKS[2]) !== 0,
				columnStripes: (flags & LOOKS[3]) !== 0,
			};
		}
		out.set(id, known);
	}
	return out;
}

/** Filters kept beside the lists, by list and column. */
export function readListFilters(records: readonly XlsRec[]): Map<string, XlsFilter> {
	const out = new Map<string, XlsFilter>();
	records.forEach(({ op }, index) => {
		if (op !== AUTO_FILTER_12) return;
		const found = readExtendedFilter(records, index);
		if (found?.list !== undefined && found.filter) out.set(`${found.list},${found.column}`, found.filter);
	});
	return out;
}

export function describeFields(list: ListData, filters: ReadonlyMap<string, XlsFilter>): XlsListColumn[] {
	return list.fields.map((field, column) => {
		let filter = filters.get(`${list.id},${column}`);
		try {
			if (!filter && field.filter.length >= 24) filter = readFilterBody(field.filter.subarray(2));
		} catch (error) {
			if (!(error instanceof RangeError)) throw error;
		}
		return {
			name: field.caption,
			total: TOTALS[field.total] ?? 'none',
			filterButton: hasFilterButtons(list) && !(field.flags & BUTTON_HIDDEN),
			...(filter ? { filter } : {}),
		};
	});
}

/** Add looks and column settings to the lists found in the records of a sheet. */
export function detailLists(lists: readonly XlsList[], records: readonly XlsRec[]): void {
	const looks = readLooks(records);
	const filters = readListFilters(records);
	records.forEach(({ op }, index) => {
		if (!isListRecord(op)) return;
		const data = readList(joinList(records, index));
		const list = data && lists.find(({ id }) => id === data.id);
		if (!list) return;
		list.filterButtons = hasFilterButtons(data);
		const style = looks.get(list.id)?.style;
		if (style) list.style = style;
		list.fields = describeFields(data, filters);
	});
}
