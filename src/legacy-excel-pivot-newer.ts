/**
 * What Excel 2007 and later add to a pivot table: the settings in the `SXAddl` records
 * behind it (MS-XLS 2.1.7.20.5, `PIVOTADDL`), read so that the table can be laid out,
 * and brought up to date when its fields move.
 *
 * @module legacy-excel-pivot-newer
 */
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { AUTO_SORT, conditionRecords, CONDITIONS, readConditions, readSort, sortRecords, type PivotCondition, type PivotSort } from './legacy-excel-pivot-rules.js';
import { ADDL, FIELD_BITS, mergesLabels, VALUES, type PivotView } from './legacy-excel-pivot-view.js';

/** Classes of `SXAddl`, its fifth byte. */
const VIEW = 0x00;
/** Settings of the hierarchies of a cube. */
const HIERARCHY_CLASS = 0x02;
const FIELD12 = 0x17;
const FILTERS = 0x1c;
const FILTER = 0x1d;
/** What may stand between the settings of a table without a say in its cells. */
const KNOWN = new Set([VIEW, HIERARCHY_CLASS, FIELD12, FILTERS, FILTER, AUTO_SORT, CONDITIONS]);
/** Kind of the record that names the hierarchy of a level. */
const HIERARCHY = 0x1c;
const END = 0xff;

/** A comparison of an advanced filter. */
export interface FilterTest {
	/** 1 less, 2 equal, 3 at most, 4 greater, 5 unequal, 6 at least. */
	sign: number;
	value: number | string;
	/** The text is meant as it is, without wildcards. */
	plain?: boolean;
}

export interface PivotFilter {
	field: number;
	/** `SxFT`. */
	type: number;
	/** The summary a value filter looks at. */
	value: number;
	/** `CFT`: 3 for the largest or smallest items, 8 to 39 for periods that depend on the day. */
	custom: number;
	best?: { unit: 'items' | 'percent' | 'sum'; top: boolean; count: number };
	tests: FilterTest[];
	/** One test is enough. */
	either: boolean;
	/** The records of the filter, without the pieces above that can change. */
	records: XlsRec[];
}

export interface NewerView {
	/** Version that refreshed the table last: 3 for Excel 2007, 4 for 2010, 5 for 2013, 6 for 2016. */
	version: number;
	/** General captions stand for the fields of an axis. */
	compact: boolean;
	outline: boolean;
	compactData: boolean;
	outlineData: boolean;
	/** The layout of Excel 2003, with a cell for the first summary above the fields of the rows. */
	classicGrid: boolean;
	customLists: boolean;
	headers: boolean;
	/** Labels stand in the middle of merged cells. */
	merged: boolean;
	indent: number;
	rowCaption: string;
	columnCaption: string;
	/** Bits of each field, by position. */
	fields: number[];
	/** Hierarchy of a cube by field, for levels that the table does not show. */
	hierarchies?: (number | undefined)[];
	filters: PivotFilter[];
	/** Fields sorted by the results in one row or column. */
	sorts: PivotSort[];
	/** Conditional formats that belong to the table. */
	conditions: PivotCondition[];
}

/** Bits of `SXAddl_SXCField12_SXDVer12Info`. */
const COMPACT = 0x08;
const INCLUSIVE = 0x20;

/** Tables of Excel 2007 and later keep settings that the older records cannot express. */
export const isNewer = ({ op, data }: XlsRec): boolean =>
	op === ADDL && data.length > 6 && data[4] === VIEW && data[5] === 2 && data[6]! >= 3;

const isPart = ({ op, data }: XlsRec, part: number, kind: number): boolean =>
	op === ADDL && data.length >= 12 && data[4] === part && data[5] === kind;

/** `SXAddl_SXString`; longer texts continue in a record of their own. */
function text({ data }: XlsRec): string {
	const r = new ByteReader(data, 6);
	const total = r.u32();
	r.skip(2);
	const value = r.xlString();
	return value.length === total ? value : refuse('pivot-version-not-supported');
}

function textRecord(part: number, kind: number, value: string): XlsRec {
	const wide = needsWide(value);
	const out = new ByteWriter().u16(ADDL).u16(0).u8(part).u8(kind).u32(value.length).u16(0);
	return rec(ADDL, out.u16(value.length).u8(wide ? 1 : 0).chars(value, wide).done());
}

function readFilter(records: XlsRec[]): PivotFilter {
	const bad = (): never => refuse('pivot-filter-not-supported');
	const find = (kind: number): XlsRec | undefined => records.find((record) => isPart(record, FILTER, kind));
	const [head, rule] = [find(0x38)?.data ?? bad(), find(0x3c)?.data ?? bad()];
	if (head.length < 36 || rule.length < 48) bad();
	const [h, r] = [viewOf(head), viewOf(rule)];
	// Filters on the properties of a member exist only for cubes.
	if (h.getInt32(16, true) !== -1) bad();
	const custom = r.getUint32(12, true);
	const count = r.getUint32(16, true);
	const filter: PivotFilter = {
		field: h.getUint32(12, true),
		type: h.getUint32(20, true),
		value: h.getInt32(28, true),
		custom,
		tests: [],
		either: r.getUint32(40, true) === 2,
		records,
	};
	if (custom === 3) {
		const unit = (['items', 'percent', 'sum'] as const)[r.getUint32(20, true) - 1] ?? bad();
		filter.best = { unit, top: (r.getUint16(24, true) & 1) !== 0, count: r.getFloat64(26, true) };
		return filter;
	}
	for (let i = 0; i < Math.min(count, 2); i++) {
		const at = 20 + i * 10;
		const [kind, sign] = [rule[at], rule[at + 1]!];
		if (sign < 1 || sign > 6) bad();
		if (kind === 4) filter.tests.push({ sign, value: r.getFloat64(at + 2, true) });
		else if (kind === 6) {
			// Without texts of its own a rule has the texts of the filter.
			const own = find(0x3d + i) ?? find(0x3a + i) ?? bad();
			filter.tests.push({ sign, value: text(own), plain: rule[at + 2] !== 0 });
		} else bad();
	}
	return filter;
}

/** The settings of a table that Excel 2007 or later made; undefined for one of version 2000. */
export function readNewer(view: PivotView): NewerView | undefined {
	const version = view.rest.find(isNewer);
	if (!version) return undefined;
	const bad = (): never => refuse('pivot-version-not-supported');
	const out: NewerView = {
		version: version.data[6]!,
		compact: true,
		outline: true,
		compactData: true,
		outlineData: true,
		classicGrid: false,
		customLists: true,
		headers: true,
		merged: mergesLabels(view),
		indent: 1,
		rowCaption: 'Row Labels',
		columnCaption: 'Column Labels',
		fields: [],
		filters: [],
		sorts: [],
		conditions: [],
	};
	view.fields.forEach(({ items }) => items?.forEach((item, at) => (item.id = at)));
	for (let at = 0; at < view.rest.length; at++) {
		const record = view.rest[at]!;
		if (record.op !== ADDL) continue;
		const { data } = record;
		if (data.length < 6 || !KNOWN.has(data[4]!)) bad();
		if (data[4] === AUTO_SORT) {
			const { sort, next } = readSort(view, at, out.fields.length - 1);
			out.sorts.push(sort);
			at = next - 1;
		} else if (data[4] === CONDITIONS) {
			const { conditions, next } = readConditions(view, at);
			out.conditions.push(...conditions);
			at = next - 1;
		} else if (isPart(record, VIEW, 0x19)) {
			const bits = viewOf(data).getUint32(6, true);
			out.compact = (bits & 1) !== 0;
			out.outline = (bits & 2) !== 0;
			out.outlineData = (bits & 4) !== 0;
			out.compactData = (bits & 8) !== 0;
			out.classicGrid = (bits & 0x10) === 0;
			out.customLists = (bits & 0x400) === 0;
			// Stored as the difference to one character.
			out.indent = (((bits >>> 24) & 0x7f) + 1) & 0x7f;
			out.headers = bits >>> 31 === 0;
		} else if (isPart(record, VIEW, 0x21)) out.rowCaption = text(record);
		else if (isPart(record, VIEW, 0x22)) out.columnCaption = text(record);
		else if (isPart(record, FIELD12, 0x19)) out.fields.push(viewOf(data).getUint32(6, true));
		else if (isPart(record, FIELD12, 0) || (data[4] === FIELD12 && [0x01, END].includes(data[5]!))) continue;
		else if (isPart(record, FIELD12, HIERARCHY)) (out.hierarchies ??= [])[out.fields.length - 1] = viewOf(data).getUint32(6, true);
		else if (data[4] === FIELD12) bad();
		else if (isPart(record, FILTER, 0)) {
			const end = view.rest.findIndex((item, i) => i > at && isPart(item, FILTER, END));
			if (end < 0) bad();
			out.filters.push(readFilter(view.rest.slice(at, end + 1)));
			at = end;
		}
	}
	if (out.fields.length !== view.fields.length) bad();
	if (out.filters.some(({ field }) => !view.fields[field])) bad();
	return out;
}

/** Bits of a field that joins the table. */
export const newField = ({ compact }: NewerView): number => INCLUSIVE | (compact ? COMPACT : 0);

/** Whether the next field of the axis continues in the column of this one. */
export function isCompact(view: PivotView, newer: NewerView, field: number): boolean {
	if (field === VALUES) return newer.compactData && newer.outlineData;
	return (newer.fields[field]! & COMPACT) !== 0 && (view.fields[field]!.flags & FIELD_BITS.outline) !== 0;
}

export function setCompact(newer: NewerView, field: number, on: boolean): void {
	newer.fields[field] = on ? newer.fields[field]! | COMPACT : newer.fields[field]! & ~COMPACT;
}

const plain = (part: number, kind: number, value = 0): XlsRec =>
	rec(ADDL, new ByteWriter().u16(ADDL).u16(0).u8(part).u8(kind).u32(value).u16(0).done());

function filterRecords({ records, field, value, tests, custom }: PivotFilter): XlsRec[] {
	return records.map((record) => {
		if (![0x38, 0x3c].includes(record.data[5]!)) return record;
		const data = new Uint8Array(record.data);
		const view = viewOf(data);
		if (data[5] === 0x38) {
			view.setUint32(12, field, true);
			view.setInt32(28, value, true);
		} else if (custom !== 3)
			tests.forEach((test, i) => {
				if (typeof test.value === 'number') view.setFloat64(22 + i * 10, test.value, true);
			});
		return rec(record.op, data);
	});
}

/** A filter for the largest or smallest items of a level of a cube, by the measure of a hierarchy. */
export function topFilter({ filters }: NewerView, field: number, measure: number, count: number, top: boolean): PivotFilter {
	const id = Math.max(0, ...filters.map(({ records }) => viewOf(records[0]!.data).getUint32(6, true))) + 1;
	const start = (kind: number): ByteWriter => new ByteWriter().u16(ADDL).u16(0).u8(FILTER).u8(kind).u32(0).u16(0);
	const records = [
		plain(FILTER, 0, id),
		rec(ADDL, start(0x38).u32(field).u32(0xffffffff).u32(1).u32(0).u32(0xffffffff).u32(measure).done()),
		rec(ADDL, start(0x3c).u32(3).u32(1).u32(1).u16(top ? 1 : 0).f64(count).bytes(new Uint8Array(14)).done()),
		plain(FILTER, END),
	];
	return { field, type: 1, value: -1, custom: 3, best: { unit: 'items', top, count }, tests: [], either: false, records };
}

/** Writes the fields and filters back among the records of the table. */
export function applyNewer(view: PivotView, newer: NewerView, names: readonly string[]): void {
	const { sorts, conditions } = newer;
	const fields = names.flatMap((name, i) => [
		textRecord(FIELD12, 0, name),
		plain(FIELD12, 0x19, newer.fields[i]),
		plain(FIELD12, 0x01, 2),
		...sorts.filter(({ field }) => field === i).flatMap((sort) => sortRecords(view, sort)),
		...(newer.hierarchies?.[i] === undefined ? [] : [plain(FIELD12, HIERARCHY, newer.hierarchies[i])]),
		plain(FIELD12, 0x01, END),
		plain(FIELD12, END),
	]);
	const { filters } = newer;
	const chosen = filters.flatMap(filterRecords);
	const stored = [plain(FILTERS, 0, filters.length), ...chosen, plain(FILTERS, END)];
	const rest: XlsRec[] = [];
	let [placed, filtered, ruled] = [false, false, false];
	let until: number | undefined;
	for (const record of view.rest) {
		const part = record.op === ADDL ? record.data[4] : undefined;
		if (until !== undefined) {
			// The rules of a field come with it, those for formats are written once.
			if (part === until && record.data[5] === END) until = undefined;
			continue;
		}
		if (part === AUTO_SORT || part === CONDITIONS) {
			if (part === CONDITIONS && !ruled) rest.push(...conditionRecords(view, conditions));
			ruled ||= part === CONDITIONS;
			until = part;
		} else if (part === FIELD12) {
			if (!placed) rest.push(...fields);
			placed = true;
		} else if (part === FILTERS || part === FILTER) {
			if (!filtered && filters.length) rest.push(...stored);
			filtered = true;
		} else rest.push(record);
	}
	if (!placed && fields.length) {
		// The first fields of a table on a cube stand behind the hierarchies.
		const at = rest.map((record) => isPart(record, HIERARCHY_CLASS, END)).lastIndexOf(true);
		if (at < 0) refuse('pivot-version-not-supported');
		rest.splice(at + 1, 0, ...fields);
	}
	if (filters.length && !filtered) {
		// They stand behind the conditional formats, or else open the part behind the fields.
		const last = (part: number): number => rest.map((record) => isPart(record, part, END)).lastIndexOf(true);
		const fields = last(FIELD12);
		const at = Math.max(last(CONDITIONS), rest.findIndex((record, i) => i > fields && isPart(record, VIEW, 0x01) && record.data[6] === 2));
		if (at < 0) refuse('pivot-filter-not-supported');
		rest.splice(at + 1, 0, ...stored);
	}
	view.rest = rest;
	const marked = view.rows.some((i) => (i === VALUES ? newer.outlineData : (view.fields[i]!.flags & FIELD_BITS.outline) !== 0));
	view.rest = view.rest.map((record) => {
		if (record.op !== 0x0810 || record.data.length < 10) return record;
		const data = new Uint8Array(record.data);
		data[8] = marked ? data[8]! | 0x04 : data[8]! & ~0x04;
		return rec(record.op, data);
	});
}
