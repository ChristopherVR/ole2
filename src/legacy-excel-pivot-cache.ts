/**
 * The data behind pivot tables: one stream per cache in the `_SX_DB_CUR` storage
 * (MS-XLS 2.1.7.12), with the fields of the source, their distinct items and
 * one record per source row.
 *
 * @module legacy-excel-pivot-cache
 */
import { ByteWriter, needsWide, refuse, viewOf } from './legacy-excel-stream-model.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsErrorCode } from './legacy-excel-workbook-types.js';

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
const SXDBEX = 0x0122;
const SXFDBTYPE = 0x01bb;
const EOF = 0x000a;
/** `crdbdb` is 32 bits wide, but no sheet has more rows. */
const MAX_RECORDS = 65535;
/** Excel's limit for the items of a field in a version 2000 table. */
export const MAX_ITEMS = 32500;

/** A distinct value of the source. `date` is a serial number of the 1900 system. */
export type PivotItem = null | number | string | boolean | { error: XlsErrorCode } | { date: number };

export interface CacheField {
	name: string;
	/** Distinct values in order of appearance; undefined when records hold the values themselves. */
	items?: PivotItem[];
}

export interface PivotCacheData {
	/** Flags of `SXDB`. */
	flags: number;
	source: number;
	fields: CacheField[];
	/** Values by record and field: an index into `items`, or the value of a field without them. */
	records: (number | PivotItem)[][];
	/** Name of whoever refreshed the cache, kept as it is. */
	who?: string;
}

const isDate = (item: PivotItem): item is { date: number } =>
	typeof item === 'object' && item !== null && 'date' in item;

/** Items are the same value when their keys are; text ignores case. */
export function itemKey(item: PivotItem): string {
	if (item === null) return 'z';
	if (typeof item === 'number') return `n${item}`;
	if (typeof item === 'string') return `s${item.toLowerCase()}`;
	if (typeof item === 'boolean') return `b${item}`;
	return isDate(item) ? `d${item.date}` : `e${item.error}`;
}

/** Days from 1899-12-31, with Excel's 29 February 1900, to a calendar date and back. */
function dateParts(serial: number): number[] {
	const seconds = Math.round((serial - Math.floor(serial)) * 86400);
	const day = Math.floor(serial) + (seconds === 86400 ? 1 : 0);
	const time = seconds % 86400;
	const clock = [Math.floor(time / 3600), Math.floor(time / 60) % 60, time % 60];
	if (day <= 0) return [1900, 1, 0, ...clock];
	if (day === 60) return [1900, 2, 29, ...clock];
	const date = new Date(Date.UTC(1899, 11, day < 60 ? 31 : 30) + day * 86400000);
	return [date.getUTCFullYear(), date.getUTCMonth() + 1, date.getUTCDate(), ...clock];
}

function dateSerial([year, month, day, hour, minute, second]: number[]): number {
	const time = (hour! * 3600 + minute! * 60 + second!) / 86400;
	if (day === 0) return time;
	if (year === 1900 && month === 2 && day === 29) return 60 + time;
	const days = Math.round((Date.UTC(year!, month! - 1, day) - Date.UTC(1899, 11, 30)) / 86400000);
	return (days < 61 ? days - 1 : days) + time;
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

/** Decode a cache stream. Grouped and calculated fields are refused: their items are not values. */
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
	r.skip(2);
	const cache: PivotCacheData = { flags, source: r.u16(), fields: [], records: [] };
	const length = r.u16();
	if (length !== 0xffff) {
		const wide = (r.u8() & 1) !== 0;
		cache.who = length * (wide ? 2 : 1) > r.remaining ? '' : r.chars(length, wide);
	}
	if (own !== total) refuse('pivot-calculation-not-supported');
	let at = 1;
	while (at < records.length && cache.fields.length < own) {
		const { op, data } = records[at++]!;
		if (op !== SXFDB) continue;
		if (data.length < 17) bad();
		const f = new ByteReader(data);
		const bits = f.u16();
		f.skip(6);
		const [grouped, base, count] = [f.u16(), f.u16(), f.u16()];
		if (bits & 0x8018 || grouped || base) refuse('pivot-grouping-not-supported');
		const field: CacheField = { name: f.xlString() };
		if (records[at]?.op === SXFDBTYPE) at++;
		if (bits & 1) {
			field.items = [];
			for (let i = 0; i < count; i++) {
				const record = records[at++];
				const item = record && readItem(record.op, record.data);
				if (item === undefined) bad();
				field.items.push(item!);
			}
		}
		cache.fields.push(field);
	}
	if (cache.fields.length !== own) bad();
	const indexed = cache.fields.flatMap((field, i) => (field.items ? [i] : []));
	const inline = cache.fields.flatMap((field, i) => (field.items ? [] : [i]));
	while (at < records.length && records[at]!.op !== EOF && cache.records.length < MAX_RECORDS) {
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
	const cache: PivotCacheData = { ...base, fields: names.map((name) => ({ name })), records: rows.map(() => []) };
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

/** Encode a cache stream. `now` is the time of the refresh as a serial number. */
export function writePivotCache(cache: PivotCacheData, stream: number, now: number): Uint8Array {
	const out = new ByteWriter();
	const { fields, records, who } = cache;
	const wide = who !== undefined && needsWide(who);
	out.u16(SXDB).u16(20 + (who === undefined ? 0 : 1 + who.length * (wide ? 2 : 1)));
	out.u32(records.length).u16(stream).u16(cache.flags).u16(0x07ff);
	out.u16(fields.length).u16(fields.length).u16(records.length).u16(cache.source);
	if (who === undefined) out.u16(0xffff);
	else out.u16(who.length).u8(wide ? 1 : 0).chars(who, wide);
	out.u16(SXDBEX).u16(12).f64(now).u32(0);
	fields.forEach(({ name, items }, col) => {
		const values = items ?? records.map((record) => record[col] as PivotItem);
		const unique = items?.length ?? new Set(values.map(itemKey)).size;
		const text = needsWide(name);
		out.u16(SXFDB).u16(17 + name.length * (text ? 2 : 1));
		out.u16(fieldBits(values, items !== undefined, (items?.length ?? 0) > 255));
		out.u16(0xffff).u16(0xffff).u16(unique).u16(0).u16(0).u16(items?.length ?? 0);
		out.u16(name.length).u8(text ? 1 : 0).chars(name, text);
		out.u16(SXFDBTYPE).u16(2).u16(0);
		for (const item of items ?? []) writeItem(out, item);
	});
	const indexed = fields.flatMap((field, i) => (field.items ? [i] : []));
	const inline = fields.flatMap((field, i) => (field.items ? [] : [i]));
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
