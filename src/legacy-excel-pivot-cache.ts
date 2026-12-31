/**
 * The data behind pivot tables: one stream per cache in the `_SX_DB_CUR` storage
 * (MS-XLS 2.1.7.12), with the fields of the source, their distinct items and
 * one record per source row.
 *
 * @module legacy-excel-pivot-cache
 */
import { ByteWriter, needsWide, refuse, viewOf } from './legacy-excel-stream-model.js';
import { readCalculated, writeCalculated, type CalculatedField } from './legacy-excel-pivot-formula-codec.js';
import { RANGE_KINDS, rangeIndex, type FieldGroup, type GroupRange } from './legacy-excel-pivot-groups.js';
import { dateParts, dateSerial, isDate, itemKey, type PivotItem } from './legacy-excel-pivot-items.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const SXDB = 0x00c6;
const SXFDB = 0x00c7;
const SXDBB = 0x00c8;
const SXNUM = 0x00c9;
const SXBOOL = 0x00ca;
const SXERR = 0x00cb;
const SXINT = 0x00cc;
const SXSTRING = 0x00cd;
const SXDTR = 0x00ce;
const SXNIL = 0x00cf;
const SXRNG = 0x00d8;
const SXISXOPER = 0x00d9;
const SXFMLA = 0x00f9;
const SXNAME = 0x00f6;
const SXDBEX = 0x0122;
const SXPAIR = 0x00f8;
const SXRULE = 0x00f0;
const SXFILT = 0x00f2;
const SXITM = 0x00f5;
const SXFORMULA = 0x0103;
const SXFDBTYPE = 0x01bb;
const EOF = 0x000a;
/** `crdbdb` is 32 bits wide, but no sheet has more rows. */
const MAX_RECORDS = 65535;
/** Excel's limit for the items of a field in a version 2000 table. */
export const MAX_ITEMS = 32500;

export interface CacheField {
	name: string;
	/** Distinct values in order of appearance; undefined when records hold the values themselves. */
	items?: PivotItem[];
	/** Groups the table shows instead of the values. */
	group?: FieldGroup;
	/** Field that groups the items of this one, as the file names it. */
	parent?: number;
	calculated?: CalculatedField;
	/** Items that are calculated from others; they follow the items of the source. */
	formulas?: ItemFormula[];
}

export interface ItemFormula {
	item: number;
	/** `fields` are positions among the items. */
	formula: CalculatedField;
	/** Place among the formulas of all fields. Where two meet, the later one gives the result. */
	order: number;
	/** Axis bit of `SXFilt`: 1 for rows, 2 for columns. */
	axis?: number;
}

export interface PivotCacheData {
	/** Flags of `SXDB`. */
	flags: number;
	source: number;
	fields: CacheField[];
	/** Fields of the source; grouped and calculated fields without data of their own follow them. */
	own: number;
	/** Values by record and field: an index into `items`, or the value of a field without them. */
	records: (number | PivotItem)[][];
	/** Results of calculated items in the table, which Excel counts among the used records. */
	extra?: number;
	/** Name of whoever refreshed the cache, kept as it is. */
	who?: string;
	/**
	 * Results of a cube, which nothing can add up. Its records only tell which members meet; -1 stands
	 * for a level that is not open.
	 */
	cube?: {
		result(places: readonly (readonly [number, number])[], value: number): PivotItem;
		/** Whether the cube has a place for these members together, with or without a result. */
		exists(places: readonly (readonly [number, number])[]): boolean;
		/** Whether there are results for any members of these fields together. */
		knows(fields: readonly number[], value: number): boolean;
		/** Position of the first result with these members. */
		order(places: readonly (readonly [number, number])[]): number;
		/** Captions of the page fields and what they show. */
		pages: readonly { name: string; caption: string }[];
		/** Fields whose members stand in the order that the caller gave. */
		ordered: ReadonlySet<number>;
		/** Fields of named sets and of hierarchies without a member for all. */
		alone: ReadonlySet<number>;
	};
}

function readItem(op: number, data: Uint8Array): PivotItem | undefined {
	const r = new ByteReader(data);
	switch (op) {
		case SXNIL:
			return null;
		case SXNUM:
			return data.length >= 8 ? r.f64() : undefined;
		case SXINT:
			return data.length >= 2 ? r.i16() : undefined;
		case SXBOOL:
			return data.length >= 2 ? r.u16() !== 0 : undefined;
		case SXERR:
			return { error: BIFF_ERRORS[r.u16()] ?? '#N/A' };
		case SXSTRING: {
			const length = r.u16();
			if (length === 0xffff || length === 0) return '';
			const wide = (r.u8() & 1) !== 0;
			return length * (wide ? 2 : 1) > r.remaining ? undefined : r.chars(length, wide);
		}
		case SXDTR:
			if (data.length < 8) return undefined;
			return { date: dateSerial([r.u16(), r.u16(), r.u8(), r.u8(), r.u8(), r.u8()]) };
	}
	return undefined;
}

/** Reads the formula of a calculated item, which names the items of one field. */
function readItemFormula(
	records: readonly { op: number; data: Uint8Array }[],
	at: number,
): { field: number; formula: ItemFormula; next: number } {
	const bad = (): never => refuse('pivot-calculation-not-supported');
	const take = (op: number, length: number): DataView => {
		const record = records[at++];
		return record?.op === op && record.data.length >= length ? viewOf(record.data) : bad();
	};
	const { data } = records[at++]!;
	const items: number[] = [];
	const fields = new Set<number>();
	while (records[at]?.op === SXNAME) {
		if (take(SXNAME, 8).getUint16(6, true) !== 1) bad();
		const pair = take(SXPAIR, 8);
		// Positions in the table instead of items.
		if (pair.getUint16(6, true) & 0xfffe) bad();
		fields.add(pair.getUint16(0, true));
		items.push(pair.getUint16(2, true));
	}
	const rule = take(SXRULE, 8);
	if (rule.getUint8(1) !== 0xff || rule.getUint8(2) >>> 4 !== 1 || rule.getUint16(6, true) !== 1) bad();
	const filter = take(SXFILT, 8);
	const field = (filter.getUint32(0, true) >>> 16) & 0x3ff;
	if (filter.getUint16(6, true) !== 1) bad();
	const item = take(SXITM, 2).getUint16(0, true);
	take(SXFORMULA, 4);
	fields.add(field);
	if (fields.size > 1) bad();
	const axis = filter.getUint16(0, true) & 3;
	return { field, formula: { item, formula: readCalculated(data, items), order: 0, ...(axis ? { axis } : {}) }, next: at };
}

/** Decode a cache stream. */
export function readPivotCache(bytes: Uint8Array): PivotCacheData {
	const bad = (): never => refuse('pivot-cache-not-supported');
	const records: { op: number; data: Uint8Array }[] = [];
	const view = viewOf(bytes);
	for (let at = 0; at + 4 <= bytes.length; ) {
		const op = view.getUint16(at, true);
		const size = view.getUint16(at + 2, true);
		if (at + 4 + size > bytes.length) bad();
		records.push({ op, data: bytes.subarray(at + 4, at + 4 + size) });
		at += 4 + size;
		if (op === EOF) break;
	}
	const head = records[0];
	if (head?.op !== SXDB || head.data.length < 20) return bad();
	const r = new ByteReader(head.data, 4);
	r.skip(2);
	const flags = r.u16();
	r.skip(2);
	const [own, total] = [r.u16(), r.u16()];
	const used = r.u16();
	const cache: PivotCacheData = { flags, source: r.u16(), fields: [], own, records: [] };
	const length = r.u16();
	if (length !== 0xffff) {
		const wide = (r.u8() & 1) !== 0;
		cache.who = length * (wide ? 2 : 1) > r.remaining ? '' : r.chars(length, wide);
	}
	if (total < own) bad();
	const extra = used - viewOf(head.data).getUint32(0, true);
	if (extra > 0) cache.extra = extra;
	const formulas = new Map<number, ItemFormula[]>();
	let order = 0;
	let at = 1;
	const next = (): PivotItem => {
		const record = records[at++];
		const item = record && readItem(record.op, record.data);
		return item === undefined ? bad() : item;
	};
	while (at < records.length && cache.fields.length < total) {
		const { op, data } = records[at++]!;
		// Formulas before the first field belong to calculated items.
		if (op === SXFMLA && !cache.fields.length) {
			const { field, formula, next: after } = readItemFormula(records, at - 1);
			formula.order = order++;
			const list = formulas.get(field);
			if (list) list.push(formula);
			else formulas.set(field, [formula]);
			at = after;
			continue;
		}
		if (op !== SXFDB) continue;
		if (data.length < 17) bad();
		const f = new ByteReader(data);
		const bits = f.u16();
		const [parent, base] = [f.u16(), f.u16()];
		f.skip(2);
		const [grouped, mapped, count] = [f.u16(), f.u16(), f.u16()];
		const field: CacheField = { name: f.xlString() };
		const index = cache.fields.length;
		if (records[at]?.op === SXFDBTYPE) at++;
		if (bits & 0x8000) {
			const formula = records[at++];
			if (formula?.op !== SXFMLA) return bad();
			const names: number[] = [];
			while (records[at]?.op === SXNAME) names.push(calculatedName(records[at++]!.data));
			field.calculated = readCalculated(formula.data, names);
			cache.fields.push(field);
			continue;
		}
		if (bits & 0x08) field.parent = parent;
		if (grouped || mapped || bits & 0x10) {
			const own = base === 0xffff ? index : base;
			const items = Array.from({ length: grouped }, next);
			const group: FieldGroup = { base: own, items, map: [] };
			if (bits & 0x10) group.range = readRange(records.slice(at, (at += 4)), bad);
			while (group.map.length < mapped) {
				const record = records[at++];
				if (record?.op !== SXISXOPER || record.data.length < 2) return bad();
				const map = new ByteReader(record.data);
				while (map.remaining >= 2 && group.map.length < mapped) group.map.push(map.u16());
			}
			if (group.map.some((item) => item >= grouped)) bad();
			field.group = group;
		}
		if (bits & 1 && count) field.items = Array.from({ length: count }, next);
		else if (bits & 1 && index < own) field.items = [];
		if (index >= own && !field.group) bad();
		cache.fields.push(field);
	}
	if (cache.fields.length !== total) bad();
	for (const [index, { parent, group }] of cache.fields.entries()) {
		if (parent !== undefined && parent >= total) bad();
		if (!group) continue;
		const { items } = cache.fields[group.base] ?? {};
		if (!items || group.base >= own || (index < own && group.base !== index)) return bad();
		if (group.range) group.map = items.map((item) => rangeIndex(group.range!, group.items.length, item));
		if (group.map.length < items.length || group.map.some((item) => item >= group.items.length)) bad();
	}
	for (const [index, list] of formulas) {
		const field = cache.fields[index];
		if (!field?.items || field.group || index >= own) return bad();
		const count = field.items.length;
		if (list.some(({ item, formula }) => item >= count || formula.fields.some((other) => other >= count))) bad();
		// Items of the source come first, so that records keep their indexes.
		if (list.some(({ item }) => item < count - list.length) || new Set(list.map(({ item }) => item)).size !== list.length)
			refuse('pivot-calculation-not-supported');
		field.formulas = list;
	}
	const source = cache.fields.slice(0, own);
	const indexed = source.flatMap((field, i) => (field.items ? [i] : []));
	const inline = source.flatMap((field, i) => (field.items ? [] : [i]));
	while (own && at < records.length && records[at]!.op !== EOF && cache.records.length < MAX_RECORDS) {
		const line: (number | PivotItem)[] = [];
		if (indexed.length) {
			const record = records[at++]!;
			if (record.op !== SXDBB) bad();
			const b = new ByteReader(record.data);
			for (const field of indexed) {
				const { items } = cache.fields[field]!;
				const wide = items!.length > 255;
				if (b.remaining < (wide ? 2 : 1)) bad();
				const index = wide ? b.u16() : b.u8();
				if (index >= items!.length) bad();
				line[field] = index;
			}
		}
		for (const field of inline) {
			const record = records[at++];
			const item = record && readItem(record.op, record.data);
			if (item === undefined) bad();
			line[field] = item!;
		}
		cache.records.push(line);
	}
	return cache;
}

/** Field of an `SXName`; one with a pair names an item. */
function calculatedName(data: Uint8Array): number {
	if (data.length < 8 || viewOf(data).getUint16(6, true)) refuse('pivot-calculation-not-supported');
	return viewOf(data).getUint16(2, true);
}

/** `SXRng` with its limits and interval. */
function readRange(records: readonly { op: number; data: Uint8Array }[], bad: () => never): GroupRange {
	const [head, ...rest] = records;
	if (head?.op !== SXRNG || head.data.length < 2 || rest.length < 3) return bad();
	const [start, end, step] = rest.map(({ op, data }) => {
		const item = readItem(op, data) ?? bad();
		const value = isDate(item) ? item.date : item;
		return typeof value === 'number' ? value : bad();
	}) as [number, number, number];
	const flags = viewOf(head.data).getUint16(0, true);
	const kind = RANGE_KINDS[(flags >>> 2) & 7]!;
	if (!(step > 0) || !(end >= start)) bad();
	return { kind, start, end, step, autoStart: (flags & 1) !== 0, autoEnd: (flags & 2) !== 0 };
}

/** Items that a field shows on an axis. */
export const axisItems = ({ group, items }: CacheField): PivotItem[] | undefined => group?.items ?? items;

/** Position of a record's item among `axisItems`. */
export function axisIndex(cache: PivotCacheData, record: (number | PivotItem)[], field: number): number {
	const { group } = cache.fields[field]!;
	return group ? group.map[record[group.base] as number]! : (record[field] as number);
}

/** Value of a field in a record. */
export function recordValue(cache: PivotCacheData, record: (number | PivotItem)[], field: number): PivotItem {
	const { items } = cache.fields[field]!;
	return items ? items[record[field] as number]! : (record[field] as PivotItem);
}

/** Header and rows of the source; `placed` fields need items even when they are numbers. */
export function cacheFrom(
	rows: readonly (readonly PivotItem[])[],
	names: readonly string[],
	placed: ReadonlySet<number>,
	base: { flags: number; source: number; who?: string },
): PivotCacheData {
	if (rows.length > MAX_RECORDS) refuse('pivot-source-too-large');
	const cache: PivotCacheData = {
		...base,
		fields: names.map((name) => ({ name })),
		own: names.length,
		records: rows.map(() => []),
	};
	cache.fields.forEach((field, col) => {
		const plain = rows.every((row) => {
			const value = row[col]!;
			return value === null || typeof value === 'number' || isDate(value);
		});
		if (plain && !placed.has(col)) {
			rows.forEach((row, i) => (cache.records[i]![col] = row[col]!));
			return;
		}
		const known = new Map<string, number>();
		const items: PivotItem[] = (field.items = []);
		rows.forEach((row, i) => {
			const value = row[col]!;
			const key = itemKey(value);
			let index = known.get(key);
			if (index === undefined) {
				index = items.push(value) - 1;
				known.set(key, index);
			}
			cache.records[i]![col] = index;
		});
		if (items.length > MAX_ITEMS) refuse('pivot-item-limit');
	});
	return cache;
}

function writeItem(out: ByteWriter, item: PivotItem): void {
	if (item === null) out.u16(SXNIL).u16(0);
	else if (typeof item === 'number') out.u16(SXNUM).u16(8).f64(item);
	else if (typeof item === 'boolean') out.u16(SXBOOL).u16(2).u16(item ? 1 : 0);
	else if (typeof item === 'string') {
		const wide = needsWide(item);
		out.u16(SXSTRING).u16(3 + item.length * (wide ? 2 : 1)).u16(item.length);
		out.u8(wide ? 1 : 0).chars(item, wide);
	} else if (isDate(item)) {
		const [year, month, day, hour, minute, second] = dateParts(item.date);
		out.u16(SXDTR).u16(8).u16(year!).u16(month!).u8(day!).u8(hour!).u8(minute!).u8(second!);
	} else {
		const code = Object.entries(BIFF_ERRORS).find(([, text]) => text === item.error)?.[0] ?? '42';
		out.u16(SXERR).u16(2).u16(Number(code));
	}
}

/** Type bits of `SXFDB`, as Excel writes them for the same values. */
function fieldBits(values: readonly PivotItem[], indexed: boolean, many: boolean): number {
	const some = (test: (item: PivotItem) => boolean): boolean => values.some(test);
	const numbers = values.filter((item) => typeof item === 'number');
	const dates = some(isDate);
	const text = some((item) => item !== null && typeof item !== 'number' && !isDate(item));
	return (
		(indexed ? 0x0001 : 0) |
		(numbers.length && !dates ? 0x0020 : 0) |
		(numbers.length && !dates && numbers.every(Number.isInteger) ? 0x0040 : 0) |
		(text ? 0x0080 : 0) |
		(numbers.length || dates ? 0x0100 : 0) |
		(many ? 0x0200 : 0) |
		(dates ? 0x0800 : 0x0400)
	);
}

function writeRange(out: ByteWriter, range: GroupRange): void {
	const { kind, start, end, step, autoStart, autoEnd } = range;
	out.u16(SXRNG).u16(2);
	out.u16((autoStart ? 1 : 0) | (autoEnd ? 2 : 0) | (RANGE_KINDS.indexOf(kind) << 2));
	if (kind === 'numbers') for (const value of [start, end, step]) writeItem(out, value);
	else {
		writeItem(out, { date: start });
		writeItem(out, { date: end });
		out.u16(SXINT).u16(2).u16(step);
	}
}

/** Encode a cache stream. `now` is the time of the refresh as a serial number. */
export function writePivotCache(cache: PivotCacheData, stream: number, now: number): Uint8Array {
	const out = new ByteWriter();
	const { fields, own, records, who } = cache;
	const wide = who !== undefined && needsWide(who);
	out.u16(SXDB).u16(20 + (who === undefined ? 0 : 1 + who.length * (wide ? 2 : 1)));
	out.u32(records.length).u16(stream).u16(cache.flags).u16(0x07ff);
	out.u16(own).u16(fields.length).u16(Math.min(records.length + (cache.extra ?? 0), 0xffff)).u16(cache.source);
	if (who === undefined) out.u16(0xffff);
	else out.u16(who.length).u8(wide ? 1 : 0).chars(who, wide);
	out.u16(SXDBEX).u16(12).f64(now).u32(fields.reduce((sum, field) => sum + (field.formulas?.length ?? 0), 0));
	const all = fields.flatMap(({ formulas = [] }, field) => {
		const calculated = new Set(formulas.map(({ item }) => item));
		return formulas.map((entry) => ({ ...entry, field, calculated }));
	});
	all.sort((a, b) => a.order - b.order);
	for (const { item, formula, axis = 1, field, calculated } of all) {
		const data = writeCalculated(formula);
		out.u16(SXFMLA).u16(data.length).bytes(data);
		for (const other of formula.fields) {
			out.u16(SXNAME).u16(8).u16(0).u16(0xffff).u16(0xffff).u16(1);
			out.u16(SXPAIR).u16(8).u16(field).u16(other).u16(0).u16(calculated.has(other) ? 1 : 0);
		}
		out.u16(SXRULE).u16(8).u8(0).u8(0xff).u8(0x10).u8(0x42).u16(0).u16(1);
		out.u16(SXFILT).u16(8).u32((0x04000000 | axis | (field << 16)) >>> 0).u16(1).u16(1);
		out.u16(SXITM).u16(2).u16(item);
		out.u16(SXFORMULA).u16(4).u16(0).u16(0xffff);
	}
	fields.forEach(({ name, items, group, parent, calculated, formulas }, col) => {
		const derived = col >= own;
		const values = items ?? (derived ? [] : records.map((record) => record[col] as PivotItem));
		const unique = group?.items.length ?? items?.length ?? new Set(values.map(itemKey)).size;
		const text = needsWide(name);
		let bits = 0x8425;
		if (!calculated) {
			bits = derived ? 0x0001 : fieldBits(formulas ? values.slice(0, -formulas.length) : values, items !== undefined, (items?.length ?? 0) > 255);
			if (parent !== undefined) bits |= 0x08;
			if (group?.range) bits |= 0x10;
		}
		const base = calculated ? col : group && derived ? group.base : 0xffff;
		out.u16(SXFDB).u16(17 + name.length * (text ? 2 : 1));
		out.u16(bits).u16(parent ?? 0xffff).u16(base).u16(calculated ? records.length : unique);
		out.u16(group?.items.length ?? 0).u16(group && !group.range ? group.map.length : 0);
		out.u16(derived ? 0 : (items?.length ?? 0));
		out.u16(name.length).u8(text ? 1 : 0).chars(name, text);
		out.u16(SXFDBTYPE).u16(2).u16(0);
		if (calculated) {
			const formula = writeCalculated(calculated);
			out.u16(SXFMLA).u16(formula.length).bytes(formula);
			for (const field of calculated.fields) out.u16(SXNAME).u16(8).u16(0).u16(field).u16(0xffff).u16(0);
		}
		for (const item of group?.items ?? []) writeItem(out, item);
		if (group?.range) writeRange(out, group.range);
		else if (group) {
			out.u16(SXISXOPER).u16(group.map.length * 2);
			for (const item of group.map) out.u16(item);
		}
		for (const item of items ?? []) writeItem(out, item);
	});
	const source = fields.slice(0, own);
	const indexed = source.flatMap((field, i) => (field.items ? [i] : []));
	const inline = source.flatMap((field, i) => (field.items ? [] : [i]));
	const size = indexed.reduce((sum, i) => sum + (fields[i]!.items!.length > 255 ? 2 : 1), 0);
	for (const record of records) {
		if (indexed.length) {
			out.u16(SXDBB).u16(size);
			for (const i of indexed) {
				if (fields[i]!.items!.length > 255) out.u16(record[i] as number);
				else out.u8(record[i] as number);
			}
		}
		for (const i of inline) writeItem(out, record[i] as PivotItem);
	}
	return out.u16(EOF).u16(0).done();
}
