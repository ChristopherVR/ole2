/**
 * Pivot tables on OLAP cubes. The workbook holds the names of the cube's hierarchies, the captions of
 * the members that the table shows and its cells, but no data to calculate from: whoever refreshes or
 * changes such a table supplies the results, as a query on the cube returns them
 * (MS-XLS 2.1.7.20.5, `PIVOTVIEWEX`, and 2.1.7.20.3, `SXADDLCACHEFIELD`).
 *
 * @module legacy-excel-pivot-cube
 */
import { compareItems } from './legacy-excel-pivot-items.js';
import { ByteWriter, MAX_RECORD_DATA, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { readPivotCache, type CacheField, type PivotCacheData } from './legacy-excel-pivot-cache.js';
import { cubeConnection, HIERARCHY_BITS, readDetails, readDimensions } from './legacy-excel-pivot-cube-source.js';
import { newField, topFilter, type NewerView } from './legacy-excel-pivot-newer.js';
import { isChosen, isForValue, moveRule, placeSorts, sorts } from './legacy-excel-pivot-rules.js';
import { ADDL, ALL_ITEMS, FIELD_BITS, VALUES, type PivotProperty, type PivotView, type ViewField, type ViewItem } from './legacy-excel-pivot-view.js';
import type { XlsCellValue, XlsPivotCubeInfo, XlsPivotHierarchy, XlsPivotLevel, XlsPivotMember, XlsPivotProperty } from './legacy-excel-workbook-types.js';

const [VIEW_EX, HIERARCHY, PAGE_EX, FIELD_EX] = [0x080c, 0x080d, 0x080e, 0x080f];
/** Classes of `SXAddl` in the cache: itself, a field and one of its items. */
const [CACHE, CACHE_FIELD, CACHE_ITEM] = [0x03, 0x04, 0x09];
/** Last record of the settings of the cache. */
const REFRESH_REAL = 0x34;
/** Record of a level that lists the cache fields with its member properties. */
const [PROPERTY_FIELDS, PROPERTY_COUNT] = [0x30, 0x31];
/** Class of `SXAddl` for a hierarchy of the table, and the record in it that lists its chosen members. */
const [TABLE_HIERARCHY, CHOSEN, PROPERTY] = [0x02, 0x3f, 0x05];
/** Class of `SXAddl` for the table, and the record in it with the data of a page. */
const [VIEW, PAGE_DATA, VERSION] = [0x00, 0x36, 0x01];
const END = 0xff;
const [MEASURE, ATTRIBUTE] = [0x01, 0x80];
const [ON_ROWS, ON_COLUMNS, ON_PAGE, ON_DATA] = [1, 2, 4, 8];
/** Bits of `SXVDTEx`: every item is expanded, and stays so in an attribute hierarchy; the field has properties of members. */
const [EXPANDED, BY_DEFAULT, HAS_COLUMN, HAS_TIP] = [0x02, 0x04, 0x08, 0x10];
/** Bits of a member property that has a column of its own in the table, and of one that Excel shows in tips. */
const [IN_REPORT, IN_TIPS] = [0x01, 0x02];
/** Bits of `SXVIFlags`. */
const [OPEN, HAS_CHILDREN, CLOSED, ESTIMATED] = [0x01, 0x04, 0x08, 0x10];
const MAX_MEMBERS = 32500;
const MAX_FIELDS = 4096;
/** `ContinueFrt`. */
const GO_ON = 0x0812;
/** Settings of the table, and the bit of their second byte that leaves calculated members out. */
const [SETTINGS, NO_CALCULATED] = [0x02, 0x10];
/** A field of a level in a new table: outline layout, subtotals above, ten items for a filter. */
const NEW_FIELD: Pick<ViewField, 'flags' | 'tail'> = { flags: 0x0a20141e, tail: Uint8Array.of(0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0) };

/** A member with the values of its properties, by the unique name or caption of the property. */
export interface XlsPivotCubeMember extends XlsPivotMember {
	properties?: Readonly<Record<string, string | number | boolean>>;
}

/** Results of a cube at one place of the table. */
export interface XlsPivotCubeCell {
	/**
	 * The member of each hierarchy, by the unique name of the hierarchy, from the outermost level in:
	 * `{ '[Place].[Geo]': ['North', 'Oslo'] }`. A text is the unique name or the caption of a member that
	 * the table had before; others need both. A hierarchy that is left out, or an empty list, stands for
	 * the total.
	 */
	at?: Readonly<Record<string, string | XlsPivotCubeMember | readonly (string | XlsPivotCubeMember)[]>>;
	/** Results by the unique name or caption of the measure. */
	values: Readonly<Record<string, XlsCellValue>>;
}

/** What a table on a cube is laid out from. */
export interface XlsPivotCube {
	/**
	 * Every place of the table with a result, totals included: the package adds nothing up. Members come
	 * in the order in which they appear here, unless `levels` has them, and one with cells below it is
	 * shown expanded.
	 */
	cells: readonly XlsPivotCubeCell[];
	/**
	 * Levels of a hierarchy that the table did not use before, from the outside in. One level with the
	 * name of the hierarchy, as attribute hierarchies have it, is assumed when this is left out. `members`
	 * gives the order of members; it may leave some out and name others that the table does not show.
	 */
	levels?: Readonly<Record<string, readonly XlsPivotLevel[]>>;
	/** Member that a hierarchy above the table filters by; `null` for all. */
	pages?: Readonly<Record<string, XlsPivotMember | null>>;
	/** Number formats of measures, by unique name; without one the format of the cells so far stays. */
	formats?: Readonly<Record<string, string>>;
	/** Whether Excel asks for the calculated members of hierarchies too; the cells have to agree with it. */
	calculatedMembers?: boolean;
}

interface Hierarchy {
	flags: number;
	axis: number;
	field: number;
	/** The bits after the counts, and the five names as they are stored. */
	middle: Uint8Array;
	name: string;
	caption: string;
	/** Unique name of the member for all, or nothing. */
	all: string;
	/** Unique names of the member that counts at first, and of the dimension. */
	start: string;
	dimension: string;
	levels: number[];
	/** Hidden members. */
	tail: Uint8Array;
}

interface FieldExtra {
	flags: number;
	hierarchy: number;
	level: number;
	items: number[];
}

interface CubeField {
	name: string;
	caption: string;
	items?: XlsPivotMember[];
	/** Describes the members of a level instead of listing them. */
	property: boolean;
	/** Its records but for the items and the end. */
	records: XlsRec[];
}

interface CubeView {
	hierarchies: Hierarchy[];
	pages: { hierarchy: number; name: string; caption: string }[];
	fields: FieldExtra[];
	/** Position of `SXViewEx` in the rest of the view, and of what follows its parts. */
	start: number;
	end: number;
	future: Uint8Array;
}

const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
const bad = (): never => refuse('pivot-table-not-supported');


function text(r: ByteReader): string {
	if (r.remaining < 3) return bad();
	const length = r.u16();
	const wide = (r.u8() & 1) !== 0;
	return r.remaining < length * (wide ? 2 : 1) ? bad() : r.chars(length, wide);
}

function put(out: ByteWriter, value: string): ByteWriter {
	if (value.length > 255) refuse('invalid-pivot-cube');
	const wide = needsWide(value);
	return out.u16(value.length).u8(wide ? 1 : 0).chars(value, wide);
}

/** Reads the records of a table on a cube. */
function readCube(view: PivotView): CubeView {
	const { rest } = view;
	const start = rest.findIndex(({ op }) => op === VIEW_EX);
	const head = rest[start];
	if (!head || head.data.length < 20) return bad();
	const counts = [4, 8, 12].map((at) => viewOf(head.data).getUint32(at, true)) as [number, number, number];
	const [hierarchyCount, pageCount, fieldCount] = counts;
	if (fieldCount !== view.fields.length || pageCount !== view.pages.length || start + hierarchyCount + pageCount + fieldCount >= rest.length) return bad();
	let at = start + 1;
	let whole = head.data;
	const take = (op: number, size: number): ByteReader => {
		const record = rest[at++];
		if (record?.op !== op || record.data.length < size) return bad();
		let { data } = record;
		// A level with thousands of members goes on in other records.
		if (rest[at]?.op === GO_ON) {
			const parts = [data];
			for (; rest[at]?.op === GO_ON; at++) parts.push(rest[at]!.data.subarray(4));
			data = parts.reduce((out, part) => out.bytes(part), new ByteWriter()).done();
		}
		whole = data;
		const r = new ByteReader(data);
		r.skip(4);
		return r;
	};
	const hierarchies = Array.from({ length: hierarchyCount }, (): Hierarchy => {
		const r = take(HIERARCHY, 24);
		const [flags, axis] = [r.u32(), r.u16()];
		r.skip(2);
		const field = r.u32() | 0;
		r.skip(4);
		const from = r.pos;
		r.skip(2);
		const [name, caption, first, all, dimension] = Array.from({ length: 5 }, () => text(r)) as [string, string, string, string, string];
		const data = whole;
		const middle = data.slice(from, r.pos);
		const count = r.remaining < 4 ? bad() : r.u32();
		if (count * 4 > r.remaining) return bad();
		const levels = Array.from({ length: count }, () => r.u32() | 0);
		if (levels.some((level) => level !== -1 && !view.fields[level])) bad();
		return { flags, axis, field, middle, name, caption, all, start: first, dimension, levels, tail: data.slice(r.pos) };
	});
	const pages = Array.from({ length: pageCount }, () => {
		const r = take(PAGE_EX, 8);
		const hierarchy = r.u32();
		if (!hierarchies[hierarchy]) bad();
		return { hierarchy, name: text(r), caption: text(r) };
	});
	const fields = Array.from({ length: fieldCount }, (_, i): FieldExtra => {
		const r = take(FIELD_EX, 16);
		const [flags, hierarchy, level, count] = [r.u16(), r.i16(), r.u32() | 0, r.u32()];
		const { items: own = [], subtotals } = view.fields[i]!;
		if (count !== own.length + (own.length ? totals(subtotals) : 0) || count * 2 > r.remaining || hierarchy >= hierarchies.length) bad();
		return { flags, hierarchy, level, items: Array.from({ length: own.length }, () => r.u16()) };
	});
	return { hierarchies, pages, fields, start, end: at, future: head.data.slice(16) };
}

/** Entries that a field has for its totals, behind those of its items. */
function totals(subtotals: number): number {
	let count = 0;
	for (let bits = subtotals; bits; bits >>>= 1) count += bits & 1;
	return count;
}

/** A record, and others for what does not fit into it. */
function split(op: number, data: Uint8Array): XlsRec[] {
	const out = [rec(op, data.subarray(0, MAX_RECORD_DATA))];
	for (let at = MAX_RECORD_DATA; at < data.length; at += MAX_RECORD_DATA - 4) out.push(rec(GO_ON, new ByteWriter().u16(GO_ON).u16(0).bytes(data.subarray(at, at + MAX_RECORD_DATA - 4)).done()));
	return out;
}

function cubeRecords(view: PivotView, { hierarchies, pages, fields, future }: CubeView): XlsRec[] {
	return [
		rec(VIEW_EX, new ByteWriter().u16(VIEW_EX).u16(0).u32(hierarchies.length).u32(pages.length).u32(fields.length).bytes(future).done()),
		...hierarchies.flatMap(({ flags, axis, field, middle, levels, tail }) => {
			const shown = axis & (ON_PAGE | ON_DATA) ? 1 : levels.filter((level) => level >= 0).length;
			const out = new ByteWriter().u16(HIERARCHY).u16(0).u32(flags).u16(axis).u16(0).u32(field >>> 0).u32(shown).bytes(middle).u32(levels.length);
			for (const level of levels) out.u32(level >>> 0);
			return split(HIERARCHY, out.bytes(tail).done());
		}),
		...pages.map(({ hierarchy, name, caption }) => rec(PAGE_EX, put(put(new ByteWriter().u16(PAGE_EX).u16(0).u32(hierarchy), name), caption).done())),
		...fields.flatMap(({ flags, hierarchy, level, items: own }, i) => {
			const items = [...own, ...(own.length ? new Array<number>(totals(view.fields[i]!.subtotals)).fill(0) : [])];
			const out = new ByteWriter().u16(FIELD_EX).u16(0).u16(flags).u16(hierarchy & 0xffff).u32(level >>> 0).u32(items.length);
			for (const item of items) out.u16(item);
			return split(FIELD_EX, out.done());
		}),
	];
}

const isPart = (record: XlsRec | undefined, part: number, kind?: number): record is XlsRec =>
	record?.op === ADDL && record.data.length >= 12 && record.data[4] === part && (kind === undefined || record.data[5] === kind);

/** The text of an `SXAddl` record with a string that fits into it. */
function named({ data }: XlsRec, whole = true): string {
	const r = new ByteReader(data, 6);
	const total = r.u32();
	r.skip(2);
	const length = r.remaining < 3 ? bad() : r.u16();
	const wide = (r.u8() & 1) !== 0;
	return (whole && length !== total) || r.remaining < length * (wide ? 2 : 1) ? bad() : r.chars(length, wide);
}

function part(kind: number, sub: number, value: number | string = 0): XlsRec {
	const out = new ByteWriter().u16(ADDL).u16(0).u8(kind).u8(sub);
	if (typeof value === 'number') return rec(ADDL, out.u32(value).u16(0).done());
	return rec(ADDL, put(out.u32(value.length).u16(0), value).done());
}

/** Fields of the cache of a cube, whose records stand among the globals from `from` to `to`. */
function readFields(records: readonly XlsRec[], stream: Uint8Array): { before: XlsRec[]; fields: CubeField[]; after: XlsRec[] } {
	// The stream of the cache has the unique names, the records of the workbook the captions.
	const cache = readPivotCache(stream);
	let first = records.findIndex((record) => isPart(record, CACHE_FIELD, 0));
	if (first < 0) {
		// A table without fields: they would stand between the settings of the cache and what follows them.
		if (cache.fields.length || cache.records.length) return bad();
		first = records.findIndex((record) => isPart(record, CACHE, REFRESH_REAL)) + 1;
		return first ? { before: records.slice(0, first), fields: [], after: records.slice(first) } : bad();
	}
	const fields: CubeField[] = [];
	let at = first;
	while (isPart(records[at], CACHE_FIELD, 0)) {
		const field: CubeField = { name: named(records[at]!), caption: '', property: false, records: [records[at]!] };
		for (at++; at < records.length && !isPart(records[at], CACHE_FIELD, END); at++) {
			const record = records[at]!;
			if (record.op !== ADDL) return bad();
			if (isPart(record, CACHE_ITEM)) {
				field.items ??= [];
				if (record.data[5] === 0) {
					const name = cache.fields[fields.length]?.items?.[field.items.length];
					// A member without a value for its property leaves a blank.
					field.items.push(typeof name === 'string' || name === null ? { name: name ?? '', caption: '' } : bad());
				} else if (record.data[5] === 0x2e && field.items.length) field.items.at(-1)!.caption = named(record);
				else if (record.data[5] !== END) return bad();
				continue;
			}
			if (isPart(record, CACHE_FIELD, 0x2f)) field.caption = named(record);
			if (isPart(record, CACHE_FIELD, 0x05)) field.property = true;
			if (!isPart(record, CACHE_FIELD, 0x2d)) field.records.push(record);
		}
		if (at++ >= records.length) return bad();
		field.caption ||= field.name;
		if (!same(cache.fields[fields.length]?.name ?? '', field.name)) return bad();
		fields.push(field);
	}
	if (cache.fields.length !== fields.length || cache.records.length) bad();
	return { before: records.slice(0, first), fields, after: records.slice(at) };
}

function writeFields(fields: readonly CubeField[]): XlsRec[] {
	return fields.flatMap(({ records, items }, i) => [
		...records,
		...(items
			? [
					part(CACHE_FIELD, 0x2d, items.length),
					...items.flatMap(({ caption }, at) => [part(CACHE_ITEM, 0, at), ...(caption ? [part(CACHE_ITEM, 0x2e, caption)] : [])]),
					...(items.length ? [part(CACHE_ITEM, END)] : []),
				]
			: []),
		part(CACHE_FIELD, END, i),
	]);
}

/** The stream of the cache: the names of its fields and members, without any records. */
function cacheStream(old: Uint8Array, fields: readonly CubeField[], serial: number): Uint8Array {
	const bytes = viewOf(old);
	const size = 4 + bytes.getUint16(2, true);
	if (old.length < size + 16 || size < 24 || bytes.getUint16(size, true) !== 0x0122) return bad();
	const head = old.slice(0, size + 16);
	const start = viewOf(head);
	start.setUint16(14, fields.length, true);
	start.setUint16(16, fields.length, true);
	start.setFloat64(size + 4, serial, true);
	const out = new ByteWriter().bytes(head);
	fields.forEach(({ name, items = [] }, i) => {
		const wide = needsWide(name);
		out.u16(0x00c7).u16(17 + name.length * (wide ? 2 : 1));
		out.u16((items.length ? 0x0485 : 0x0405) | (items.length > 255 ? 0x0200 : 0)).u16(0xffff).u16(i).u16(items.length).u32(0).u16(items.length);
		put(out, name).u16(0x01bb).u16(2).u16(0);
		for (const item of items) if (!item.name) out.u16(0x00cf).u16(0); else out.u16(0x00cd).u16(3 + item.name.length * (needsWide(item.name) ? 2 : 1)) && put(out, item.name);
	});
	return out.u16(0x000a).u16(0).done();
}

/** What a caller changes about the axes: unique names or captions of hierarchies and measures. */
export interface CubeAxes {
	rows?: readonly string[];
	columns?: readonly string[];
	pages?: readonly string[];
	values?: readonly { field: string; name?: string }[];
	/** Axis of the list of values, for several of them. */
	valuesAxis?: 'rows' | 'columns';
}

/**
 * Members in the order that the table had them, new ones behind the one before them. A query on the
 * cube returns the members of a sorted field in the order of the sort. Excel goes by their places in
 * the cube when it finds the row or column that sorts another field.
 */
function inOldOrder<T extends { name: string }>(members: readonly T[], old: readonly string[]): T[] {
	const behind = new Map<string | undefined, T[]>();
	let last: string | undefined;
	const places = new Set(old);
	for (const member of members)
		if (places.has(member.name)) last = member.name;
		else {
			const list = behind.get(last);
			if (list) list.push(member);
			else behind.set(last, [member]);
		}
	const byName = new Map(members.map((member) => [member.name, member]));
	return [...(behind.get(undefined) ?? []), ...old.flatMap((name) => (byName.has(name) ? [byName.get(name)!, ...(behind.get(name) ?? [])] : []))];
}

/**
 * Members in one order from the parts of it that the rows and columns of a query show: a row leaves out
 * the members without a result, so that some first appear behind others that they stand before.
 * `steps` are the members one after another; a part ends at `undefined` and where a member comes back.
 */
export function mergedOrder<T extends object>(steps: readonly (T | undefined)[]): T[] {
	// What stands right before each member in any part, in order of appearance.
	const before = new Map<T, T[]>();
	let part = new Set<T>();
	let last: T | undefined;
	for (const member of steps) {
		if (!member || part.has(member)) {
			part = new Set();
			last = undefined;
		}
		if (!member) continue;
		part.add(member);
		const known = before.get(member);
		if (!known) before.set(member, last ? [last] : []);
		else if (last && known.at(-1) !== last) known.push(last);
		last = member;
	}
	const out = new Set<T>();
	const seen = new Set<T>();
	for (const first of before.keys()) {
		const open = seen.has(first) ? [] : [{ member: first, at: 0 }];
		seen.add(first);
		while (open.length) {
			const top = open.at(-1)!;
			const next = before.get(top.member)![top.at++];
			if (!next) out.add(open.pop()!.member);
			// Parts that contradict each other come in order of appearance.
			else if (!seen.has(next)) {
				seen.add(next);
				open.push({ member: next, at: 0 });
			}
		}
	}
	return [...out];
}

/** Members of a hierarchy as a tree. */
interface Member extends XlsPivotCubeMember {
	/** In order of appearance. */
	inner: Map<string, Member>;
	/** Those of `inner` as they come one after another in the cells, and the part that the last is in. */
	steps: (Member | undefined)[];
	part: number;
	at: number;
}

/** A table on a cube between reading and writing. */
export class CubeTable {
	readonly #cube: CubeView;
	readonly #fields: CubeField[];
	readonly #before: XlsRec[];
	readonly #after: XlsRec[];
	readonly #view: PivotView;
	readonly #newer: NewerView;
	/** Values of the properties with a column for each member of their level, by field. */
	readonly #described = new Map<number, readonly string[]>();
	/** Those that the columns had before, by the names of the property and the member. */
	readonly #known = new Map<string, string>();
	/** The members that the fields had before. */
	readonly #members: Map<number, { items?: XlsPivotMember[] }>;
	/** The fields and the measures of the values as they were, for the rules that name them. */
	readonly #old: { fields: ViewField[]; rows: ViewField[]; columns: ViewField[]; values: ViewField[]; listed: boolean; items: ViewItem[][] };

	constructor(view: PivotView, newer: NewerView, records: readonly XlsRec[], private readonly stored: Uint8Array) {
		this.#view = view;
		this.#newer = newer;
		const placed = (axis: readonly number[]): ViewField[] => axis.flatMap((field) => (field === VALUES ? [] : [view.fields[field]!]));
		this.#old = { fields: [...view.fields], rows: placed(view.rows), columns: placed(view.columns), values: view.values.map(({ field }) => view.fields[field]!), listed: this.#listed(), items: view.fields.map(({ items }) => [...(items ?? [])]) };
		this.#cube = readCube(view);
		const { before, fields, after } = readFields(records, stored);
		if (fields.length !== view.fields.length) bad();
		this.#before = before;
		this.#after = after;
		this.#fields = fields;
		this.#members = new Map(fields.map(({ items }, i) => [i, items ? { items } : {}]));
		for (const { field, level, items } of view.properties ?? [])
			items.forEach((item, at) => {
				const nameOf = (own: number, index = -1): string | undefined => fields[own]?.items?.[view.fields[own]?.items?.[index]?.cache ?? -1]?.name;
				const [member, value] = [nameOf(level, at), nameOf(field, item)];
				if (member !== undefined && value !== undefined) this.#known.set(`${fields[field]!.name};${member}`, value);
			});
	}

	/** Unique names of all fields. */
	get names(): string[] {
		return this.#fields.map(({ name }) => name);
	}

	/** Drops the filters for the largest or smallest members of a level. */
	showAll(name: string): void {
		const field = this.#fields.findIndex((item) => same(item.name, name));
		this.#newer.filters = this.#newer.filters.filter((filter) => !filter.best || this.#old.fields[filter.field] !== this.#view.fields[field]);
	}

	/** The records of the cache, to write back. */
	get records(): XlsRec[] {
		return [...this.#before, ...writeFields(this.#fields), ...this.#after];
	}

	/** The stream of the cache, to store. */
	stream(serial: number): Uint8Array {
		return cacheStream(this.stored, this.#fields, serial);
	}

	#hierarchy(name: unknown, measure: boolean): number {
		const { hierarchies } = this.#cube;
		const fits = ({ flags }: Hierarchy): boolean => ((flags & MEASURE) !== 0) === measure;
		if (typeof name !== 'string') return refuse('pivot-field-not-found');
		const found = hierarchies.findIndex((item) => fits(item) && same(item.name, name));
		if (found >= 0) return found;
		// Captions such as `Region` can stand for several hierarchies.
		const named = hierarchies.flatMap((item, i) => (fits(item) && same(item.caption, name) ? [i] : []));
		return named.length === 1 ? named[0]! : refuse('pivot-field-not-found');
	}

	#add(name: string, caption: string, extra: FieldExtra, records: readonly XlsRec[] = []): number {
		const at = this.#fields.length;
		if (typeof name !== 'string' || typeof caption !== 'string' || !name || !caption || name.length > 255 || caption.length > 255) refuse('invalid-pivot-cube');
		if (at >= MAX_FIELDS) refuse('pivot-table-too-large');
		if (this.#fields.some((field) => same(field.name, name))) refuse('invalid-pivot-cube');
		this.#fields.push({ name, caption, property: records.length > 0, records: [part(CACHE_FIELD, 0, name), part(CACHE_FIELD, 0x2f, caption), ...records] });
		this.#cube.fields.push(extra);
		const like = this.#view.fields.find((_, i) => this.#cube.fields[i]!.hierarchy >= 0) ?? this.#view.fields[0] ?? NEW_FIELD;
		this.#view.fields.push({
			subtotals: 0,
			// The form for new fields belongs to the table, and empty lines to a field.
			flags: ((like.flags & ~(FIELD_BITS.autoSort | FIELD_BITS.blankRow | FIELD_BITS.outline)) | FIELD_BITS.ascending | (this.#newer.outline ? FIELD_BITS.outline : 0)) >>> 0,
			sortBy: -1,
			showBy: -1,
			numFmt: 0,
			tail: like.tail.slice(),
		});
		this.#newer.fields.push(newField(this.#newer));
		return at;
	}

	/** Fields of the levels of a hierarchy, from the outside in; those it did not have yet are added. */
	#levels(at: number, levels?: XlsPivotCube['levels']): number[] {
		const hierarchy = this.#cube.hierarchies[at]!;
		const own = this.#fields.flatMap(({ name, property }, i) => {
			const { hierarchy: owner, level } = this.#cube.fields[i]!;
			// A level that is not shown has no hierarchy of its own.
			return !property && (owner === at || (owner < 0 && (same(name, hierarchy.name) || name.toLowerCase().startsWith(`${hierarchy.name.toLowerCase()}.[`)))) ? [{ i, level }] : [];
		});
		if (own.length) return own.sort((a, b) => a.level - b.level).map(({ i }) => i);
		const given = levels && Object.entries(levels).find(([name]) => same(name, hierarchy.name) || same(name, hierarchy.caption))?.[1];
		// A set of the members of one hierarchy has one level with its own name.
		if (!given && hierarchy.flags & HIERARCHY_BITS.set && readDetails(this.#view.rest).get(`;${hierarchy.name}`)?.of)
			return [this.#add(hierarchy.name, hierarchy.caption, { flags: 1, hierarchy: at, level: 0, items: [] })];
		if (!given && !(hierarchy.flags & ATTRIBUTE)) return refuse('pivot-cube-needs-levels');
		const list = given ? Array.from(given) : [{ name: `${hierarchy.name}.[${hierarchy.caption.replaceAll(']', ']]')}]`, caption: hierarchy.caption }];
		if (!list.length) refuse('invalid-pivot-cube');
		const place = (i: number): number => i + (hierarchy.all ? 1 : 0);
		const added = list.map(({ name, caption }, i) => this.#add(name, caption, { flags: 1, hierarchy: at, level: place(i), items: [] }));
		list.forEach(({ properties = [] }: XlsPivotLevel, i) => this.#addProperties(at, place(i), properties));
		return added;
	}

	/** Fields for the properties of the members of a level. Excel shows them in tips. */
	#addProperties(at: number, level: number, properties: readonly XlsPivotMember[]): void {
		const records = Array.from(properties, ({ name, caption }) => {
			this.#add(name, caption, { flags: 1 | HAS_TIP, hierarchy: at, level, items: [] }, [part(CACHE_FIELD, PROPERTY, at), part(CACHE_FIELD, 0x40, caption)]);
			const out = new ByteWriter().u16(ADDL).u16(0).u8(TABLE_HIERARCHY).u8(PROPERTY).u32(IN_TIPS).u16(0);
			return rec(ADDL, put(out, name).u16(1).u16(3).u16(1).u16(level).done());
		});
		const { rest } = this.#view;
		const head = rest.findIndex((record) => isPart(record, TABLE_HIERARCHY, 0) && same(named(record), this.#cube.hierarchies[at]!.name));
		if (head < 0) return;
		let to = head + 1;
		while (to < rest.length && isPart(rest[to], TABLE_HIERARCHY, PROPERTY)) to++;
		rest.splice(to, 0, ...records);
	}

	/** A level that is shown names the fields with the properties of its members, and these list their values. */
	#mapProperties(field: number, shown: boolean, members: readonly XlsPivotCubeMember[]): void {
		const { hierarchy, level } = this.#cube.fields[field]!;
		const own = this.#fields[field]!;
		own.records = own.records.filter((record) => !isPart(record, CACHE_FIELD, PROPERTY_FIELDS) && !isPart(record, CACHE_FIELD, PROPERTY_COUNT));
		const places = shown ? this.#fields.flatMap(({ property }, at) => (property && this.#cube.fields[at]!.hierarchy === hierarchy && this.#cube.fields[at]!.level === level ? [at] : [])) : [];
		if (!places.length) return;
		const out = new ByteWriter().u16(ADDL).u16(0).u8(CACHE_FIELD).u8(PROPERTY_FIELDS).u32(0).u16(0);
		for (const at of places) {
			out.u16(at);
			const { name, caption } = this.#fields[at]!;
			const report = (this.#cube.fields[at]!.flags & HAS_COLUMN) !== 0;
			const values = members.map(({ name: member, properties = {} }) => {
				const value = properties[name] ?? properties[caption] ?? this.#known.get(`${name};${member}`);
				// A column needs to know about every member; an empty text stands for none.
				if (report && value === undefined) refuse('pivot-cube-needs-properties');
				if (value === undefined || value === null || value === '') return '';
				return ['string', 'number', 'boolean'].includes(typeof value) && String(value).length <= 255 ? String(value) : refuse('invalid-pivot-cube');
			});
			if (values.some(Boolean)) this.#fields[at]!.items = [...new Set(values)].map((value) => ({ name: value, caption: '' }));
			if (!report) continue;
			this.#described.set(at, values);
			const list = this.#fields[at]!.items ?? [];
			this.#view.fields[at]!.items = list.map((_, cache) => ({ hidden: false, collapsed: false, cache }));
			this.#cube.fields[at]!.items = list.map(() => (this.#cube.hierarchies[hierarchy]!.flags & ATTRIBUTE ? CLOSED : 0));
		}
		own.records.push(part(CACHE_FIELD, PROPERTY_COUNT, places.length), rec(ADDL, out.done()));
	}

	/** Moves hierarchies and measures between the axes, without their items. */
	place({ rows, columns, pages, values, valuesAxis }: CubeAxes, cube: XlsPivotCube): void {
		const view = this.#view;
		const { hierarchies } = this.#cube;
		const now = (axis: number): number[] => {
			const list = axis === ON_ROWS ? view.rows : axis === ON_COLUMNS ? view.columns : view.pages.map((page) => page.field);
			return [...new Set(list.flatMap((field) => (field === VALUES ? [] : [this.#cube.fields[field]!.hierarchy])))];
		};
		const wanted = [ON_ROWS, ON_COLUMNS, ON_PAGE].map((axis, i) => {
			const names = [rows, columns, pages][i];
			return { axis, list: names ? Array.from(names, (name) => this.#hierarchy(name, false)) : now(axis) };
		});
		const all = wanted.flatMap(({ list }) => list);
		if (new Set(all).size !== all.length) refuse('pivot-field-used-twice');
		hierarchies.forEach((hierarchy, at) => {
			if (hierarchy.flags & MEASURE) return;
			const axis = wanted.find(({ list }) => list.includes(at))?.axis ?? 0;
			if (axis === hierarchy.axis) return;
			// Excel places the measures of a key indicator, and filters by no set.
			if (axis && hierarchy.flags & HIERARCHY_BITS.indicator) refuse('pivot-cube-key-indicator-needs-measures');
			if (axis === ON_PAGE && hierarchy.flags & HIERARCHY_BITS.set) refuse('pivot-cube-cannot-filter-by-set');
			hierarchy.axis = axis;
			hierarchy.levels = [];
			hierarchy.field = -1;
		});
		// In a new table the measures follow the levels, as when a user puts them there last.
		if (!this.#fields.length) for (const at of all) this.#levels(at, cube.levels);
		const old = this.#cube.pages;
		const shownBefore = view.pages.length;
		this.#cube.pages = wanted[2]!.list.map((at) => {
			const hierarchy = hierarchies[at]!;
			const given = Object.entries(cube.pages ?? {}).find(([name]) => same(name, hierarchy.name) || same(name, hierarchy.caption))?.[1];
			if (given && (typeof given.name !== 'string' || typeof given.caption !== 'string')) refuse('invalid-pivot-cube');
			if (given !== undefined && this.#chosen(at) > 1) refuse('pivot-cube-shows-several-pages');
			if (given === undefined) {
				const known = old.find((page) => page.hierarchy === at);
				if (known) return known;
			}
			return given ? { hierarchy: at, name: given.name, caption: given.caption } : { hierarchy: at, name: hierarchy.all, caption: 'All' };
		});
		if (values) {
			if (!values.length) refuse('pivot-needs-value');
			for (const hierarchy of hierarchies) if (hierarchy.flags & MEASURE && hierarchy.axis) [hierarchy.axis, hierarchy.field] = [0, -1];
			const before = view.values.map(({ field }) => this.#fields[field]!.name);
			view.values = Array.from(values, ({ field: name, name: caption }) => {
				const at = this.#hierarchy(name, true);
				const hierarchy = hierarchies[at]!;
				if (hierarchy.axis) refuse('pivot-field-used-twice');
				let field = this.#fields.findIndex((item) => same(item.name, hierarchy.name));
				if (field < 0) {
					field = this.#add(hierarchy.name, hierarchy.caption, { flags: 0, hierarchy: at, level: 0, items: [] });
				}
				this.#cube.fields[field]!.hierarchy = at;
				[hierarchy.axis, hierarchy.field] = [ON_DATA, field];
				const known = view.values.find((value) => value.field === field);
				return { fn: 0, show: 0, baseField: 0, baseItem: 0, numFmt: 0, name: hierarchy.caption, ...known, ...(caption === undefined ? {} : { name: caption }), field };
			});
			// Sorts by a measure follow it to its new position, or go with it.
			const next = before.map((name) => view.values.findIndex(({ field }) => this.#fields[field]!.name === name));
			for (const field of view.fields) {
				if (field.sortBy >= 0) field.sortBy = next[field.sortBy] ?? -1;
				else continue;
				if (field.sortBy < 0) field.flags = (field.flags & ~FIELD_BITS.autoSort) >>> 0;
			}
			if (view.fields.some(({ showBy }) => showBy >= 0)) refuse('pivot-version-not-supported');
		}
		view.pages = wanted[2]!.list.map((at) => {
			const field = this.#levels(at, cube.levels)[0]!;
			hierarchies[at]!.field = field;
			return view.pages.find((page) => page.field === field) ?? { field, item: ALL_ITEMS, object: 0 };
		});
		if (valuesAxis !== undefined && valuesAxis !== 'rows' && valuesAxis !== 'columns') refuse('invalid-pivot-cube');
		const listed = valuesAxis && (valuesAxis === 'rows' ? ON_ROWS : ON_COLUMNS);
		const keep = (list: number[], axis: number, order: number[]): number[] => {
			const next = order.flatMap((at) => (hierarchies[at]!.axis === axis ? this.#levels(at, cube.levels) : []));
			const spot = list.indexOf(VALUES);
			if (view.values.length < 2) return next;
			if (listed === undefined ? spot < 0 && axis === ON_COLUMNS && !view.rows.includes(VALUES) : listed === axis && spot < 0) next.push(VALUES);
			else if (spot >= 0 && (listed ?? axis) === axis) next.splice(spot === list.length - 1 ? next.length : Math.min(spot, next.length), 0, VALUES);
			return next;
		};
		[view.rows, view.columns] = [keep(view.rows, ON_ROWS, wanted[0]!.list), keep(view.columns, ON_COLUMNS, wanted[1]!.list)];
		if (view.values.length > 1) view.valuesAxis = view.rows.includes(VALUES) ? 1 : 2;
		// Excel forgets every sort by results when the list of values comes or goes.
		if (this.#listed() !== this.#old.listed)
			for (const field of view.fields) {
				if (field.sortBy < 0) continue;
				field.sortBy = -1;
				field.flags = (field.flags & ~FIELD_BITS.autoSort) >>> 0;
			}
		this.#showProperties(cube.levels);
		if (shownBefore) this.#pageData(old);
		this.#dropProperties();
		this.#drop();
	}

	/** The record of the table for each property of the members of a hierarchy, by the unique name of the property. */
	#properties(): Map<string, XlsRec> {
		return new Map(this.#view.rest.flatMap((record) => (isPart(record, TABLE_HIERARCHY, PROPERTY) ? [[named(record, false).toLowerCase(), record] as const] : [])));
	}

	/** Gives properties a column of their own, or takes it away, as `levels` says. */
	#showProperties(levels: XlsPivotCube['levels']): void {
		const known = this.#properties();
		for (const level of Object.values(levels ?? {}).flatMap((own) => Array.from(own ?? [])))
			for (const { name, shown } of Array.from(level?.properties ?? [])) {
				if (shown === undefined) continue;
				if (typeof shown !== 'boolean' || typeof name !== 'string') refuse('invalid-pivot-cube');
				const record = known.get(name.toLowerCase());
				if (record) {
					record.data = new Uint8Array(record.data);
					record.data[6] = shown ? record.data[6]! | IN_REPORT : record.data[6]! & ~IN_REPORT;
				} else if (shown && this.#fields.some((field) => same(field.name, level.name))) refuse('pivot-field-not-found');
			}
		this.#fields.forEach(({ name, property }, at) => {
			if (!property) return;
			const extra = this.#cube.fields[at]!;
			extra.flags = (known.get(name.toLowerCase())?.data[6] ?? 0) & IN_REPORT ? extra.flags | HAS_COLUMN : extra.flags & ~HAS_COLUMN;
		});
	}

	/** Columns of the table for properties, once the layout of the levels is known. */
	#placeProperties(): void {
		const view = this.#view;
		const properties: PivotProperty[] = [];
		const deepest = new Map<number, number>();
		for (const { flags, hierarchy, level } of this.#cube.fields) if (flags & HAS_COLUMN) deepest.set(hierarchy, Math.max(level, deepest.get(hierarchy) ?? 0));
		this.#fields.forEach(({ property, items = [] }, field) => {
			const extra = this.#cube.fields[field]!;
			if (!property || !(extra.flags & HAS_COLUMN)) return;
			const own = (other: number): boolean => other >= 0 && !this.#fields[other]!.property && this.#cube.fields[other]!.hierarchy === extra.hierarchy;
			const axis = [view.rows, view.columns].find((list) => list.some(own));
			const levels = axis?.filter(own) ?? [];
			const level = levels.find((other) => this.#cube.fields[other]!.level === extra.level);
			if (level === undefined) return;
			// Without a line of its own a member gives way to those inside it, and to their properties even where none is shown.
			if ((level !== levels.at(-1) || deepest.get(extra.hierarchy)! > extra.level) && !(axis === view.rows && view.fields[level]!.flags & FIELD_BITS.outline)) return;
			const places = new Map(items.map(({ name }, at) => [name, at]));
			const values = this.#described.get(field) ?? [];
			properties.push({ field, level, levels, items: view.fields[level]!.items!.map(({ cache }) => places.get(values[cache] ?? '')) });
		});
		if (properties.length) view.properties = properties;
		else delete view.properties;
	}

	/** Keeps what the file says about the members of pages where they stay as they are. */
	#pageData(old: CubeView['pages']): void {
		const { pages } = this.#cube;
		const first = this.#view.rest.findIndex((record) => isPart(record, VIEW, PAGE_DATA));
		this.#view.rest = this.#view.rest.flatMap((record) => {
			if (!isPart(record, VIEW, PAGE_DATA) || record.data.length < 20) return [record];
			const page = old[viewOf(record.data).getUint32(12, true)];
			const at = pages.findIndex((item) => item.hierarchy === page?.hierarchy && item.name === page.name);
			if (at < 0) return [];
			const data = new Uint8Array(record.data);
			viewOf(data).setUint32(12, at, true);
			return [rec(ADDL, data)];
		});
		// The brackets around the data go with the last of it.
		const { rest } = this.#view;
		if (first > 0 && isPart(rest[first - 1], VIEW, VERSION) && isPart(rest[first], VIEW, VERSION)) rest.splice(first - 1, 2);
		this.#moved();
	}

	/** The properties of members go with their hierarchy. */
	#dropProperties(): void {
		const gone = this.#cube.hierarchies.filter(({ axis, flags }) => !axis && !(flags & MEASURE)).map(({ name }) => name);
		let owner = '';
		this.#view.rest = this.#view.rest.filter((record) => {
			if (isPart(record, TABLE_HIERARCHY, 0)) owner = named(record);
			return !isPart(record, TABLE_HIERARCHY, PROPERTY) || !gone.some((name) => same(name, owner));
		});
		this.#moved();
	}

	/** Finds the parts of the cube again after records before them went. */
	#moved(): void {
		const { rest } = this.#view;
		const start = rest.findIndex(({ op }) => op === VIEW_EX);
		this.#cube.end += start - this.#cube.start;
		this.#cube.start = start;
	}

	/** Removes the fields of hierarchies that the table no longer shows, as Excel does. */
	#drop(): void {
		const [view, cube, newer] = [this.#view, this.#cube, this.#newer];
		const used = new Set([...view.rows, ...view.columns, ...view.pages.map(({ field }) => field), ...view.values.map(({ field }) => field)]);
		for (const { hierarchy } of cube.pages) for (const field of this.#levels(hierarchy)) used.add(field);
		const shown = new Set(cube.hierarchies.flatMap(({ axis, flags }, at) => (axis && !(flags & MEASURE) ? [at] : [])));
		// A setting of one level keeps the hierarchy with all of them.
		const set = new Set(this.#fields.flatMap(({ property }, field) => (!property && !this.#isMeasure(field) && this.#isSet(field) ? [this.#owner(field)] : [])));
		const kept = this.#fields.flatMap(({ property }, field) => {
			if (used.has(field) || (property && shown.has(cube.fields[field]!.hierarchy))) return [field];
			return !this.#isMeasure(field) && set.has(this.#owner(field)) ? [field] : [];
		});
		if (kept.length === this.#fields.length) return;
		const next = new Map(kept.map((field, at) => [field, at]));
		const moved = (field: number): number => (field < 0 ? field : next.get(field)!);
		const members = kept.map((field) => this.#members.get(field) ?? {});
		this.#members.clear();
		members.forEach((entry, at) => this.#members.set(at, entry));
		const only = <T>(list: T[]): void => void list.splice(0, list.length, ...kept.map((field) => list[field]!));
		only(this.#fields);
		// A level names the fields that describe its members.
		for (const field of this.#fields)
			field.records = field.records.flatMap((record) => {
				if (!isPart(record, CACHE_FIELD, PROPERTY_FIELDS)) return [record];
				const data = new Uint8Array(record.data);
				const places = viewOf(data);
				for (let at = 12; at + 2 <= data.length; at += 2) places.setUint16(at, next.get(places.getUint16(at, true)) ?? bad(), true);
				return [rec(ADDL, data)];
			});
		only(view.fields);
		only(cube.fields);
		only(newer.fields);
		view.rows = view.rows.map(moved);
		view.columns = view.columns.map(moved);
		view.pages = view.pages.map((page) => ({ ...page, field: moved(page.field) }));
		view.values = view.values.map((value) => ({ ...value, field: moved(value.field), baseField: next.get(value.baseField) ?? 0 }));
		for (const hierarchy of cube.hierarchies) {
			hierarchy.levels = hierarchy.levels.flatMap((field) => (field < 0 ? [field] : next.has(field) ? [next.get(field)!] : []));
			if (hierarchy.field >= 0) hierarchy.field = next.get(hierarchy.field) ?? -1;
		}
	}

	/** Order of the members of the levels of a hierarchy, where the caller gives it. */
	#ranks(at: number, levels: XlsPivotCube['levels']): Map<number, Map<string, number>> {
		const { name, caption } = this.#cube.hierarchies[at]!;
		const given = levels && Object.entries(levels).find(([key]) => same(key, name) || same(key, caption))?.[1];
		return new Map(
			Array.from(given ?? []).flatMap((level) => {
				const field = this.#fields.findIndex((item) => same(item.name, level.name));
				return field >= 0 && level.members ? [[field, new Map(Array.from(level.members, (member, i) => [member.name, i]))]] : [];
			}),
		);
	}

	/** Members inside others, as the cells have them; those with a place of their own change places among each other. */
	#ordered(outer: readonly Member[], ranks: ReadonlyMap<string, number> | undefined): Member[] {
		return outer.flatMap(({ inner, steps }) => {
			if (!ranks) return mergedOrder(steps);
			const known = [...inner.values()].filter(({ name }) => ranks.has(name)).sort((a, b) => ranks.get(a.name)! - ranks.get(b.name)!);
			let at = 0;
			return known.length === inner.size ? known : mergedOrder(steps).map((member) => (ranks.has(member.name) ? known[at++]! : member));
		});
	}

	/** Takes the members and results that the caller gives, and drops the levels that nothing reaches. */
	fill(cube: XlsPivotCube): PivotCacheData {
		const view = this.#view;
		// Only a filter can leave nothing.
		if (!Array.isArray(cube.cells) || (!cube.cells.length && !this.#newer.filters.length)) refuse('invalid-pivot-cube');
		const placed = [...view.rows, ...view.columns].filter((field) => field !== VALUES);
		const owners = [...new Set(placed.map((field) => this.#cube.fields[field]!.hierarchy < 0 ? this.#owner(field) : this.#cube.fields[field]!.hierarchy))];
		const levels = new Map(owners.map((at) => [at, this.#levels(at, cube.levels)]));
		const root = (name = '', caption = ''): Member => ({ name, caption, inner: new Map(), steps: [], part: 0, at: -1 });
		const trees = new Map(owners.map((at) => [at, root()]));
		const names = new Map<string, number>();
		const owner = (name: string): number => {
			let at = names.get(name);
			if (at === undefined) names.set(name, (at = this.#hierarchy(name, false)));
			return at;
		};
		const cells = cube.cells.map(({ at = {}, values }) => {
			const paths = new Map<number, Member[]>();
			for (const [name, given] of Object.entries(at)) {
				const path = Array.isArray(given) ? Array.from(given as readonly (string | XlsPivotCubeMember)[]) : [given as string | XlsPivotCubeMember];
				const which = owner(name);
				if (!path.length) continue;
				const tree = trees.get(which) ?? refuse('pivot-field-not-on-axis');
				if (path.length > levels.get(which)!.length) refuse('invalid-pivot-cube');
				let member = tree;
				paths.set(
					which,
					path.map((one, depth) => {
						const { name, caption, properties } = this.#member(levels.get(which)![depth]!, one);
						let next = member.inner.get(name);
						if (!next) {
							next = { ...root(name, caption), ...(properties ? { properties } : {}) };
							member.inner.set(name, next);
						}
						member = next;
						return next;
					}),
				);
			}
			if (!values || typeof values !== 'object') refuse('invalid-pivot-cube');
			return { paths, values };
		});
		// The members of the inner axis start again at every place of the outer one, and those of a
		// hierarchy at every member of the one before it.
		const axes = [view.rows, view.columns].map((axis) => owners.filter((at) => axis.some((field) => levels.get(at)!.includes(field))));
		const last = new Map<number, Member | undefined>();
		const changes = axes.map((axis) => {
			last.clear();
			return cells.filter(({ paths }) => axis.filter((at) => last.get(at) !== paths.get(at)?.at(-1) && (last.set(at, paths.get(at)?.at(-1)), true)).length).length;
		});
		if (changes[1]! < changes[0]!) axes.reverse();
		const parts = new Map(owners.map((at) => [at, 0]));
		last.clear();
		for (const { paths } of cells) {
			let moved = false;
			for (const at of axes.flat()) {
				const path = paths.get(at);
				if (moved) parts.set(at, parts.get(at)! + 1);
				let member = trees.get(at)!;
				for (const next of path ?? []) {
					if (member.part !== parts.get(at)) member.steps.push(undefined);
					member.part = parts.get(at)!;
					if (member.steps.at(-1) !== next) member.steps.push(next);
					member = next;
				}
				moved ||= last.get(at) !== path?.at(-1);
				last.set(at, path?.at(-1));
			}
		}
		const shown = new Set<number>();
		const listed = new Map<number, readonly XlsPivotCubeMember[]>();
		const ordered = new Set<number>();
		for (const at of owners) {
			const fields = levels.get(at)!;
			const order = this.#ranks(at, cube.levels);
			for (const field of order.keys()) ordered.add(field);
			let members = this.#ordered([trees.get(at)!], order.get(fields[0]!));
			if (!cells.length) {
				// The members that the table knows stay.
				for (const field of fields) {
					if (!view.fields[field]!.items && field !== fields[0]) continue;
					view.fields[field]!.items ??= [];
					this.#fields[field]!.items ??= [];
					const extra = this.#cube.fields[field]!;
					extra.hierarchy = at;
					if (this.#cube.hierarchies[at]!.flags & ATTRIBUTE) extra.flags = 1 | EXPANDED | BY_DEFAULT;
					shown.add(field);
				}
				continue;
			}
			if (!members.length) refuse('pivot-cube-needs-members');
			const { flags } = this.#cube.hierarchies[at]!;
			// Excel applies a filter by several members on every axis.
			const chosen = this.#chosenNames(at);
			if (chosen.length && flags & ATTRIBUTE && members.some(({ name }) => !chosen.includes(name))) refuse('pivot-cube-filter-excludes-member');
			let whole = true;
			fields.forEach((field, depth) => {
				const extra = this.#cube.fields[field]!;
				const target = view.fields[field]!;
				if (!members.length) {
					delete target.items;
					delete this.#fields[field]!.items;
					Object.assign(extra, { flags: 1, hierarchy: -1, items: [] });
					return;
				}
				if (members.length > MAX_MEMBERS) refuse('pivot-table-too-large');
				shown.add(field);
				listed.set(field, members);
				const old = new Map((target.items ?? []).map((item, i) => [this.#fields[field]!.items?.[item.cache]?.name ?? '', { item, bits: extra.items[i]! }]));
				const all = whole;
				const open = members.every((member) => member.inner.size);
				const last = depth === fields.length - 1;
				if (new Set(members.map(({ name }) => name)).size !== members.length) refuse('invalid-pivot-cube');
				if (this.#isSorted(field)) members = inOldOrder(members, [...old.keys()]);
				members.forEach((member, i) => (member.at = i));
				target.items = members.map((member, cache): ViewItem => {
					const known = old.get(member.name)?.item;
					return { hidden: false, collapsed: false, ...(known?.name === undefined ? {} : { name: known.name }), ...(known?.id === undefined ? {} : { id: known.id }), cache };
				});
				this.#fields[field]!.items = members.map(({ name, caption }) => ({ name, caption }));
				if (flags & ATTRIBUTE) extra.flags = 1 | EXPANDED | BY_DEFAULT;
				else extra.flags = 1 | (whole ? EXPANDED : 0);
				extra.hierarchy = at;
				extra.items = members.map((member) => {
					if (flags & ATTRIBUTE) return 0;
					const known = (old.get(member.name)?.bits ?? (last || flags & HIERARCHY_BITS.set ? 0 : ESTIMATED)) & ~(OPEN | HAS_CHILDREN);
					// Without this Excel closes it again where not all of its level is open.
					return known | (member.inner.size && !(open && all) ? OPEN | HAS_CHILDREN : 0);
				});
				whole &&= open;
				members = this.#ordered(members, order.get(fields[depth + 1]!));
			});
		}
		const hierarchies = this.#cube.hierarchies;
		for (const at of owners) {
			const hierarchy = hierarchies[at]!;
			hierarchy.field = -1;
			hierarchy.levels = [...(hierarchy.all ? [-1] : []), ...levels.get(at)!.filter((field) => shown.has(field))];
			for (const field of levels.get(at)!) this.#mapProperties(field, shown.has(field), listed.get(field) ?? []);
		}
		view.rows = view.rows.filter((field) => field === VALUES || shown.has(field));
		view.columns = view.columns.filter((field) => field === VALUES || shown.has(field));
		const paged = view.pages.map(({ field }) => field);
		view.fields.forEach((field, i) => {
			if (this.#fields[i]!.property) {
				if (this.#described.has(i)) return;
				delete field.items;
				this.#cube.fields[i]!.items = [];
				return;
			}
			if (shown.has(i)) return;
			if (!paged.includes(i) && !this.#isMeasure(i) && this.#isSet(i)) return;
			delete field.items;
			this.#cube.fields[i]!.items = [];
			if (this.#cube.hierarchies[this.#cube.fields[i]!.hierarchy]?.flags! & MEASURE) return;
			const page = paged.includes(i);
			delete this.#fields[i]!.items;
			if (page) {
				const { hierarchy } = this.#cube.pages[paged.indexOf(i)]!;
				Object.assign(this.#cube.fields[i]!, { hierarchy, flags: 1 | (this.#cube.hierarchies[hierarchy]!.flags & ATTRIBUTE ? EXPANDED | BY_DEFAULT : EXPANDED) });
			}
			else {
				// Levels of a hierarchy that left the table are only here for the settings of another one.
				const owner = this.#isMeasure(i) ? -1 : this.#owner(i);
				Object.assign(this.#cube.fields[i]!, this.#cube.hierarchies[owner]?.axis === 0 ? { hierarchy: owner, flags: 1 } : { hierarchy: -1 });
			}
		});
		return this.#cache(cells, levels, ordered);
	}

	/** A member as a caller names it. */
	#member(field: number, given: string | XlsPivotCubeMember): XlsPivotCubeMember {
		const { items = [] } = this.#members.get(field) ?? {};
		if (typeof given === 'string') {
			const found = items.filter((item) => item.name === given);
			if (!found.length) found.push(...items.filter((item) => item.caption === given));
			return found.length === 1 ? found[0]! : refuse('pivot-cube-needs-member-names');
		}
		const { name, caption, properties } = given ?? {};
		for (const text of [name, caption]) if (typeof text !== 'string' || !text || text.length > 255) refuse('invalid-pivot-cube');
		return { name, caption, ...(properties && typeof properties === 'object' ? { properties } : {}) };
	}

	#owner(field: number): number {
		const { name } = this.#fields[field]!;
		const at = this.#cube.hierarchies.findIndex((item) => !(item.flags & MEASURE) && (same(name, item.name) || name.toLowerCase().startsWith(`${item.name.toLowerCase()}.[`)));
		return at < 0 ? bad() : at;
	}

	#cache(
		cells: readonly { paths: ReadonlyMap<number, readonly { at: number }[]>; values: Readonly<Record<string, XlsCellValue>> }[],
		levels: ReadonlyMap<number, readonly number[]>,
		ordered: ReadonlySet<number>,
	): PivotCacheData {
		const view = this.#view;
		const key = (places: readonly (readonly [number, number])[], value: number): string =>
			`${value};${places.map(([field, item]) => `${field},${item}`).sort().join(';')}`;
		const results = new Map<string, XlsCellValue>();
		const shape = (fields: readonly number[], value: number): string => `${value};${[...fields].sort((a, b) => a - b).join()}`;
		const shapes = new Set<string>();
		const listed = cells.map(({ paths, values }) => {
			const places = [...paths].flatMap(([at, path]) => path.map((member, depth) => [levels.get(at)![depth]!, member.at] as const));
			for (const [name, result] of Object.entries(values)) {
				const measure = this.#hierarchy(name, true);
				view.values.forEach(({ field }, i) => {
					if (this.#cube.hierarchies[measure]!.field !== field) return;
					results.set(key(places, i), result);
					shapes.add(shape(places.map(([at]) => at), i));
				});
			}
			return new Map(places);
		});
		// The places that no other one goes further into make up the lines of an axis.
		const leaves = [view.rows, view.columns].map((axis) => {
			const real = axis.filter((field) => field !== VALUES);
			const owners = [...levels.values()].map((own) => own.filter((field) => real.includes(field))).filter((own) => own.length);
			owners.sort((x, y) => real.indexOf(x[0]!) - real.indexOf(y[0]!));
			const paths = listed.map((places) => {
				const missing = owners.findIndex((own) => !places.has(own[0]!));
				const used = missing < 0 ? owners : owners.slice(0, missing);
				// Totals over an outer hierarchy have no line.
				if (missing >= 0 && owners.slice(missing).some((own) => places.has(own[0]!))) return undefined;
				if (owners.length && !used.length) return undefined;
				return used.map((own) => own.flatMap((field) => (places.has(field) ? [places.get(field)!] : [])).join('.'));
			});
			// A member is no leaf where its hierarchy or the next one goes on below it.
			const [open, outer] = [new Set<string>(), new Set<string>()];
			for (const path of paths)
				path?.forEach((step, i) => {
					const before = path.slice(0, i);
					const parts = step.split('.');
					for (let depth = 1; depth < parts.length; depth++) open.add([...before, parts.slice(0, depth).join('.')].join('/'));
					if (i) outer.add(before.join('/'));
				});
			return paths.map((path) => path !== undefined && !outer.has(path.join('/')) && path.every((_, i) => !open.has(path.slice(0, i + 1).join('/'))));
		});
		// Members of two hierarchies of one dimension that never come together have no place in the cube.
		const pairs = new Set<string>();
		const dimensions = this.#dimensions();
		for (const places of listed) for (const [a, x] of places) for (const [b, y] of places) if (a < b && dimensions[a] === dimensions[b]) pairs.add(`${a},${x},${b},${y}`);
		const known = new Set<string>();
		const firsts = new Map<string, Map<string, number>>();
		const records = listed.flatMap((places, i) => {
			if (!leaves.every((axis) => axis[i])) return [];
			const record = Array.from(view.fields, (_, field) => places.get(field) ?? -1);
			return known.has(record.join()) ? [] : (known.add(record.join()), [record]);
		});
		if (!records.length && cells.length) refuse('pivot-cube-needs-members');
		// A member that is closed while the next hierarchy opens others.
		for (const [at, own] of cells.length ? levels : []) {
			if (!(this.#cube.hierarchies[at]!.flags & ATTRIBUTE)) continue;
			const axis = view.rows.includes(own[0]!) ? view.rows : view.columns;
			const next = axis.slice(axis.indexOf(own[0]!) + 1).filter((field) => field !== VALUES);
			const extra = this.#cube.fields[own[0]!]!;
			const open = new Set(records.filter((record) => next.some((field) => record[field]! >= 0)).map((record) => record[own[0]!]!));
			extra.items = extra.items.map((_, item) => (next.length && !open.has(item) ? CLOSED : 0));
			// Excel cannot close a member in front of a hierarchy with several levels, and opens it again.
			if (extra.items.includes(CLOSED) && [...levels.values()].some((other) => other.length > 1 && next.includes(other[0]!))) refuse('pivot-cube-cannot-close-member');
		}
		const fields = this.#fields.map(({ caption, items, property }): CacheField => ({ name: caption, ...(items ? { items: items.map((item) => (property ? item.name : item.caption)) } : {}) }));
		return {
			flags: 0,
			source: 2,
			fields,
			own: fields.length,
			records,
			cube: {
				ordered,
				alone: new Set(this.#cube.fields.flatMap(({ hierarchy }, field) => (hierarchy >= 0 && this.#cube.hierarchies[hierarchy]!.all === '' ? [field] : []))),
				exists: (places) => places.every(([a, x]) => places.every(([b, y]) => a >= b || dimensions[a] !== dimensions[b] || pairs.has(`${a},${x},${b},${y}`))),
				order: (places) => {
					const fields = places.map(([field]) => field);
					const shared = fields.join();
					let known = firsts.get(shared);
					if (!known) {
						firsts.set(shared, (known = new Map()));
						listed.forEach((cell, i) => {
							const items = fields.map((field) => cell.get(field));
							if (!items.includes(undefined) && !known!.has(items.join())) known!.set(items.join(), i);
						});
					}
					return known.get(places.map(([, item]) => item).join()) ?? listed.length;
				},
				knows: (fields, value) => shapes.has(shape(fields, value)),
				result: (places, value) => {
					const result = results.get(key(places, value));
					return result === undefined || typeof result === 'string' ? (result ?? null) : result;
				},
				pages: this.#cube.pages.map(({ hierarchy, caption }) => {
					const { caption: name } = this.#cube.hierarchies[hierarchy]!;
					// Several chosen members leave the member for all in the record of the page.
					return { name, caption: this.#chosen(hierarchy) > 1 ? '(Multiple Items)' : caption };
				}),
			},
		};
	}

	/** Dimension that the members of each field are from: `[Place]` for `[Place].[Geo]`. */
	#dimensions(): string[] {
		const details = readDetails(this.#view.rest);
		return this.#fields.map(({ name }, field) => {
			const set = this.#cube.hierarchies[this.#cube.fields[field]!.hierarchy];
			const own = set && set.flags & HIERARCHY_BITS.set ? (details.get(`;${set.name}`)?.of ?? name.slice(set.name.length + 1)) : name;
			return /^\[(?:[^\]]|\]\])*\]/.exec(own)?.[0].toLowerCase() ?? '';
		});
	}

	/** Whether a field is sorted by results, over all or in one row or column. */
	#isSorted(field: number): boolean {
		const own = this.#view.fields[field]!;
		return ((own.flags & FIELD_BITS.autoSort) !== 0 && own.sortBy >= 0) || this.#newer.sorts.some((sort) => this.#old.fields[sort.field] === own);
	}

	/** Whether a field has settings that outlive its place in the table: a sort, or a filter. */
	#isSet(field: number): boolean {
		const { flags, sortBy } = this.#view.fields[field]!;
		if ((flags & FIELD_BITS.autoSort) !== 0 && sortBy >= 0) return true;
		const own = this.#view.fields[field]!;
		return this.#newer.filters.some((filter) => this.#old.fields[filter.field] === own) || this.#chosen(this.#owner(field)) > 1;
	}

	/** How many members of a hierarchy a filter lists. */
	#chosen(at: number): number {
		return this.#chosenNames(at).length;
	}

	/** Unique names of the members of a hierarchy that a filter lists. */
	#chosenNames(at: number): string[] {
		const { rest } = this.#view;
		const { name } = this.#cube.hierarchies[at]!;
		const start = rest.findIndex((record) => isPart(record, TABLE_HIERARCHY, 0) && same(named(record), name));
		if (start < 0) return [];
		for (let i = start; i < rest.length && !(isPart(rest[i], TABLE_HIERARCHY, END) && viewOf(rest[i]!.data).getUint32(6, true) === 0); i++) {
			const record = rest[i]!;
			if (isPart(record, TABLE_HIERARCHY, CHOSEN) && record.data.length >= 14) {
				const r = new ByteReader(record.data, 12);
				return Array.from({ length: Math.min(r.u16(), r.remaining) }, () => r.xlString());
			}
		}
		return [];
	}

	/** Whether an axis lists the values. */
	#listed(): boolean {
		return this.#view.rows.includes(VALUES) || this.#view.columns.includes(VALUES);
	}

	/** Filters, sorts and conditional formats stay with their fields, as far as the table still has what they name. */
	#rules(): void {
		const [view, newer, old] = [this.#view, this.#newer, this.#old];
		const fieldAt = (at: number): number => view.fields.indexOf(old.fields[at]!);
		const valueAt = (at: number): number => view.values.findIndex(({ field }) => view.fields[field] === old.values[at]);
		newer.filters = newer.filters.flatMap((filter) => {
			const field = fieldAt(filter.field);
			return field < 0 || view.pages.some((page) => page.field === field) ? [] : [{ ...filter, field }];
		});
		const listed = this.#listed();
		// Excel 2007 and later leave the older way to show the largest items out of account for a cube.
		view.fields.forEach((own, field) => {
			if (!(own.flags & FIELD_BITS.autoShow) || own.showBy < 0) return;
			const measure = this.#cube.hierarchies.findIndex(({ name }) => same(name, this.#fields[view.values[own.showBy]!.field]!.name));
			newer.filters = [...newer.filters.filter((filter) => filter.field !== field || !filter.best), topFilter(newer, field, measure, own.flags >>> 24, (own.flags & FIELD_BITS.top) !== 0)];
			own.showBy = -1;
			own.flags = ((own.flags & 0xffffff & ~FIELD_BITS.autoShow) | FIELD_BITS.top | (10 << 24)) >>> 0;
		});
		newer.sorts = newer.sorts.flatMap((sort) => {
			const field = fieldAt(sort.field);
			const rule = field < 0 ? undefined : moveRule(sort.rule, view, fieldAt, valueAt, false, (at, item) => {
				// Once members came or went, Excel goes on to sort by the one at the same place in the list, whichever that is.
				const [before, now] = [old.items[at]!, view.fields[fieldAt(at)]!.items ?? []];
				const same = before.length === now.length && before.every(({ id }) => id !== undefined && now.some((other) => other.id === id));
				return same ? now.findIndex(({ id }) => id === item.id) : before.indexOf(item);
			});
			return rule && listed === old.listed && !view.fields[field]!.sortAt && sorts({ ...sort, field, rule }, view) ? [{ ...sort, field, rule }] : [];
		});
		placeSorts(view, newer);
		const joined = (axis: readonly number[], named: readonly number[]): boolean => {
			const before = axis === view.rows ? old.rows : old.columns;
			// Those that moved together with the named ones are no others.
			const home = [old.rows, old.columns].find((list) => axis.some((field) => named.includes(field) && list.includes(view.fields[field]!))) ?? before;
			return before.length > 0 && axis.some((field) => field !== VALUES && !named.includes(field) && !home.includes(view.fields[field]!));
		};
		newer.conditions = newer.conditions.flatMap((condition) => {
			// Excel forgets the format of chosen cells or of a level once their axis has another hierarchy.
			const lost = condition.rules.some(({ filters }) => {
				const named = filters.flatMap(({ field }) => (field < 0 ? [] : [fieldAt(field)]));
				return [view.rows, view.columns].some((axis) => named.some((field) => axis.includes(field)) && joined(axis, named));
			});
			if (lost && !isForValue(condition)) return [];
			const rules = condition.rules.flatMap((rule) => moveRule(rule, view, fieldAt, valueAt, !isForValue(condition)) ?? []);
			return rules.length === condition.rules.length ? [{ ...condition, rules }] : [];
		});
	}

	/** Writes the parts of the view that only cubes have. */
	finish(calculated?: boolean): void {
		if (calculated !== undefined)
			this.#view.rest = this.#view.rest.map((record) => {
				if (!isPart(record, VIEW, SETTINGS)) return record;
				const data = new Uint8Array(record.data);
				data[7] = calculated ? data[7]! & ~NO_CALCULATED : data[7]! | NO_CALCULATED;
				return rec(ADDL, data);
			});
		this.#rules();
		// Members follow a sort by captions, and what the file says about each follows them.
		this.#view.fields.forEach((field, at) => {
			const { items } = field;
			if (!items) return;
			const caption = ({ cache, name }: ViewItem): string => name ?? this.#fields[at]!.items![cache]!.caption;
			const up = field.flags & FIELD_BITS.ascending ? 1 : -1;
			const ruled = this.#newer.sorts.some((sort) => sort.field === at);
			if (field.flags & FIELD_BITS.autoSort && field.sortBy < 0 && !ruled) items.sort((a, b) => compareItems(caption(a), caption(b)) * up);
			const extra = this.#cube.fields[at]!;
			if (extra.items.length === items.length) extra.items = items.map(({ cache }) => extra.items[cache]!);
		});
		this.#placeProperties();
		const { rest } = this.#view;
		const { start, end } = this.#cube;
		const { rows, columns, pages } = this.#view;
		const placed = new Set([...rows, ...columns, ...pages.map(({ field }) => field)]);
		this.#newer.hierarchies = this.#cube.fields.map((_, field) => (placed.has(field) || this.#fields[field]!.property || this.#isMeasure(field) ? undefined : this.#owner(field)));
		this.#view.rest = [...rest.slice(0, start), ...cubeRecords(this.#view, this.#cube), ...rest.slice(end)];
	}

	#isMeasure(field: number): boolean {
		return this.#cube.hierarchies.some(({ name, flags }) => flags & MEASURE && same(name, this.#fields[field]!.name));
	}
}

/** Describes the cube behind a table, as far as the workbook knows it. */
export function describeCube(view: PivotView, records: readonly XlsRec[], stream: Uint8Array | undefined): XlsPivotCubeInfo {
	const { hierarchies, pages, fields: extras } = readCube(view);
	const { fields } = stream ? readFields(records, stream) : { fields: [] };
	const axes = new Map([[ON_ROWS, 'rows'], [ON_COLUMNS, 'columns'], [ON_PAGE, 'pages'], [ON_DATA, 'values']] as const);
	const details = readDetails(view.rest);
	const connection = cubeConnection(view.rest);
	const describing = new Map<string, XlsPivotProperty[]>();
	const columns = new Set(view.rest.flatMap((record) => (isPart(record, TABLE_HIERARCHY, PROPERTY) && record.data[6]! & IN_REPORT ? [named(record, false).toLowerCase()] : [])));
	fields.forEach(({ property, name, caption }, i) => {
		const extra = extras[i];
		if (!property || !extra) return;
		const key = `${extra.hierarchy},${extra.level}`;
		const list = describing.get(key);
		const own = { name, caption, ...(columns.has(name.toLowerCase()) ? { shown: true } : {}) };
		if (list) list.push(own);
		else describing.set(key, [own]);
	});
	return {
		hierarchies: hierarchies.map(({ name, caption, flags, axis, levels, all, start, dimension }, at): XlsPivotHierarchy => {
			const place = axes.get(axis as 1);
			const shown = levels.flatMap((level) => {
				const field = fields[level];
				if (!field) return [];
				const properties = describing.get(`${at},${extras[level]?.level}`) ?? [];
				return [{ name: field.name, caption: field.caption, members: (field.items ?? []).map((item) => ({ ...item })), ...(properties.length ? { properties } : {}) }];
			});
			const page = pages.find((item) => item.hierarchy === at)?.caption;
			const kind = kindOf(flags);
			return {
				name,
				caption,
				kind,
				...(place ? { axis: place } : {}),
				...(shown.length ? { levels: shown } : {}),
				...(page === undefined ? {} : { page }),
				...(kind === 'hierarchy' || kind === 'attribute' ? { all: all || null, ...(start && start !== all ? { default: start } : {}), ...(dimension ? { dimension } : {}) } : {}),
				...(flags & HIERARCHY_BITS.key ? { key: true } : {}),
				...(flags & HIERARCHY_BITS.time ? { time: true } : {}),
				...details.get(`${kind === 'kpi' ? 'kpi' : ''};${name}`),
			};
		}),
		...(connection === undefined ? {} : { connection }),
		...(view.rest.some((record) => isPart(record, VIEW, SETTINGS) && !(record.data[7]! & NO_CALCULATED)) ? { calculatedMembers: true } : {}),
		...readDimensions(records),
	};
}

const kindOf = (flags: number): XlsPivotHierarchy['kind'] =>
	flags & MEASURE ? 'measure' : flags & HIERARCHY_BITS.indicator ? 'kpi' : flags & HIERARCHY_BITS.set ? 'set' : flags & ATTRIBUTE ? 'attribute' : 'hierarchy';
