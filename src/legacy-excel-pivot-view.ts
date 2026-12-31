/**
 * The records of one pivot table on its sheet (`PIVOTVIEW`, MS-XLS 2.1.7.20.5) as a
 * model that can be changed and written back.
 *
 * @module legacy-excel-pivot-view
 */
import { ByteWriter, needsWide, rec, refuse, splitRecord, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const VIEW = 0x00b0;
const FIELD = 0x00b1;
const ITEM = 0x00b2;
const AXIS = 0x00b4;
const LINES = 0x00b5;
const PAGES = 0x00b6;
const VALUE = 0x00c5;
const EXTRA = 0x00f1;
const FIELD_EXTRA = 0x0100;
const CONTINUE = 0x003c;
const TAG = 0x0802;
const EXTRA9 = 0x0810;
export const ADDL = 0x0864;
/** Selections and formats, which name parts of the table by item. */
const RULES = [0x00f7, 0x00fb, 0x00f0, 0x00f2, 0x00f4, 0x00f5, 0x00f6, 0x00f8, 0x00f9];

/** Position of the list of values among the fields of an axis. */
export const VALUES = -2;
/** `isxvi` of a page field that shows everything. */
export const ALL_ITEMS = 0x7ffd;
export const PREVIOUS = 0x7ffb;
export const NEXT = 0x7ffc;

/** Subtotal types of lines, by the types of items: both lists hold the same functions in another order. */
const LINE_TYPES = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14];

/** Bits of `SXVDEx`. */
export const FIELD_BITS = {
	showAll: 1,
	autoSort: 0x200,
	ascending: 0x400,
	autoShow: 0x800,
	top: 0x1000,
	calculated: 0x2000,
	outline: 0x200000,
	blankRow: 0x400000,
	/** In outline layout; every new field has it. */
	subtotalsAtTop: 0x800000,
};

export interface ViewItem {
	/** Item of the cache field; its order in the field is the order in the table. */
	cache: number;
	hidden: boolean;
	collapsed: boolean;
	/** The source no longer has the value. */
	missing?: boolean;
	/** Has a formula in the cache. */
	calculated?: boolean;
	/** Caption that replaces the value. */
	name?: string;
	/** Tells the item apart while a table changes; not stored. */
	id?: number;
}

export interface ViewField {
	caption?: string;
	/** Subtotal functions, as bits: automatic, sum, count, average, ... */
	subtotals: number;
	/** Undefined when the field is on no axis. */
	items?: ViewItem[];
	flags: number;
	/** Index of the value that sorts the items, or -1 for the items themselves. */
	sortBy: number;
	/** Index of the value that decides which items are shown, or -1. */
	showBy: number;
	numFmt: number;
	/** Set by a caller: the one row or column to sort by, as fields and their items, or none. Not stored. */
	sortAt?: { field: number; item: ViewItem }[];
	/** The rest of `SXVDEx`: the caption of subtotals. */
	tail: Uint8Array;
}

export interface ViewValue {
	field: number;
	fn: number;
	name: string;
	/** Calculation applied to the result, with the field and item it compares to. */
	show: number;
	baseField: number;
	baseItem: number;
	numFmt: number;
}

/** Empty line between groups. */
export const BLANK_LINE = 14;

export interface PivotLine {
	/** 0 data, 1 automatic subtotal, 2-12 other subtotals, 13 grand total, 14 empty. */
	type: number;
	/** Items shown, from the outside in; the index of the value for the value list. */
	path: number[];
	/** Index of the value of this line, when the axis lists the values. */
	value: number;
	/** Total of an item of the innermost field over all outer items, whose places in the path are -1. */
	block?: boolean;
	/** Of a member of a cube that is not open. */
	closed?: boolean;
	/** Shown inside a collapsed item, without results. */
	empty?: boolean;
	/** Listed although no record is left. */
	bare?: boolean;
	/** Function of a further line of a collapsed item, as a subtotal type. */
	own?: number;
	/** Path of an empty line as the file has it, with places for properties. */
	stored?: number[];
}

/** A property of the members of a level that a table on a cube shows in a column or row of its own. */
export interface PivotProperty {
	field: number;
	/** Field of the level whose members it describes. */
	level: number;
	/** Fields of the hierarchy on the axis, from the outside in. The property stands behind the last one. */
	levels: number[];
	/** Item of the property for each item of the level; undefined where that is not known. */
	items: (number | undefined)[];
}

export interface PivotView {
	name: string;
	cache: number;
	/** Top left cell of the body. */
	row: number;
	col: number;
	lastRow: number;
	lastCol: number;
	firstHead: number;
	firstData: number;
	firstDataCol: number;
	/** Axis (1 rows, 2 columns) and position where the list of values goes by default. */
	valuesAxis: number;
	valuesPosition: number;
	flags: number;
	autoFormat: number;
	/** Caption of the list of values. */
	valuesCaption: string;
	fields: ViewField[];
	/** Fields of each axis from the outside in, without `properties`. */
	rows: number[];
	columns: number[];
	properties?: PivotProperty[];
	pages: { field: number; item: number; object: number }[];
	values: ViewValue[];
	rowLines: PivotLine[];
	columnLines: PivotLine[];
	/** `SXEx`. */
	extra: Uint8Array;
	/** Records after `SXEx`: selections, formats and what later versions add. */
	rest: XlsRec[];
}

/** What stands on an axis of the file: a level by its place in `axis`, or a property behind its hierarchy. */
export const axisPlaces = ({ properties = [] }: Pick<PivotView, 'properties'>, axis: readonly number[]): (number | PivotProperty)[] =>
	properties.length ? axis.flatMap((field, level) => [level, ...properties.filter(({ levels }) => levels.at(-1) === field)]) : axis.map((_, level) => level);

/** Fields of an axis as the file lists them, properties among them. */
export const axisFields = (view: Pick<PivotView, 'properties'>, axis: readonly number[]): number[] =>
	axisPlaces(view, axis).map((place) => (typeof place === 'number' ? axis[place]! : place.field));

/** Item of a property on a line: only the innermost member of a hierarchy shows its properties. */
export function propertyItem(axis: readonly number[], { level, levels, items }: PivotProperty, { type, path }: PivotLine): number {
	// A total has the place of its own member only, and those of the members outside of it.
	if (type && path.length - 1 <= axis.indexOf(levels.at(-1)!)) return -1;
	let last = -1;
	for (const field of levels) {
		const at = axis.indexOf(field);
		if (at >= 0 && (path[at] ?? -1) >= 0) last = at;
	}
	return last >= 0 && axis[last] === level ? (items[path[last]!] ?? -1) : -1;
}

/** Lines of an axis with the items of its properties. */
function withProperties(view: PivotView, axis: readonly number[], lines: readonly PivotLine[]): readonly PivotLine[] {
	const places = axisPlaces(view, axis);
	if (places.length === axis.length) return lines;
	const deepest = places.indexOf(axis.length - 1);
	let before: number[] = [];
	// The innermost member that the lines since the last empty one show first.
	let first = -1;
	return lines.map((line) => {
		if (line.stored) return { ...line, path: line.stored };
		if (line.type === BLANK_LINE) {
			const start = first < 0 ? undefined : view.fields[axis.at(-1)!]?.items?.[first]?.cache;
			first = -1;
			return { ...line, path: blankPath(view, axis, places, before, line.path.length - 1, start === 0) };
		}
		const path = places.map((place) => (typeof place === 'number' ? (line.path[place] ?? -1) : propertyItem(axis, place, line)));
		const length = places.reduce<number>((end, place, at) => ((typeof place === 'number' ? place < line.path.length : path[at]! >= 0) ? at + 1 : end), 0);
		before = path.slice(0, length);
		if (first < 0) first = before[deepest] ?? -1;
		return { ...line, path: before };
	});
}

/**
 * What an empty line says after the line before it: the places up to the next field that this one shows,
 * less one when it shows properties, unless the list of values is next. For an outer level with a property
 * of its own those of inner levels do not count. Where only levels of the same hierarchy follow, they
 * count for a closed member and where the first member of the cube starts the group, but nowhere else.
 */
function blankPath(view: PivotView, axis: readonly number[], places: readonly (number | PivotProperty)[], before: readonly number[], level: number, first: boolean): number[] {
	const own = places.indexOf(level);
	const next = places.findIndex((place, at) => at > own && typeof place === 'number' && (before[at] ?? -1) >= 0);
	let shown = places.some((place, at) => typeof place !== 'number' && (before[at] ?? -1) >= 0) ? 1 : 0;
	const field = axis[level]!;
	const inner = view.properties!.filter((item) => item.levels.includes(field) && item.levels.indexOf(item.level) > item.levels.indexOf(field));
	if (next < 0 && places.some((place, at) => at > own && typeof place !== 'number')) shown = 1;
	const within = next >= 0 && inner[0]?.levels.includes(axis[places[next] as number]!);
	if (next >= 0 && axis[places[next] as number] === VALUES) shown = 0;
	else if (within && view.properties!.some((item) => item.level === field)) shown = 0;
	else if (next >= 0 && inner.length && inner[0]!.levels.at(-1) === axis.at(-1) && !first) shown = 0;
	return before.slice(0, Math.max(0, (next < 0 ? own + 1 : next) - shown)).map((item, at) => (at > own ? 0 : Math.max(0, item)));
}

/** The table as it is drawn and stored: with the properties of members among the fields of the axes. */
export const drawnView = (view: PivotView): PivotView =>
	view.properties
		? {
				...view,
				rows: axisFields(view, view.rows),
				columns: axisFields(view, view.columns),
				rowLines: [...withProperties(view, view.rows, view.rowLines)],
				columnLines: [...withProperties(view, view.columns, view.columnLines)],
			}
		: view;

const [CUBE_FIELD, IN_REPORT, IS_PROPERTY] = [0x080f, 0x08, 0x38];

/** Takes the properties of members out of the axes: only what is drawn and stored knows of them. */
function takeProperties(view: PivotView): void {
	const extras = view.rest.flatMap(({ op, data }) => {
		if (op !== CUBE_FIELD || data.length < 12) return [];
		const r = viewOf(data);
		return [{ flags: r.getUint16(4, true), hierarchy: r.getInt16(6, true), level: r.getInt32(8, true) }];
	});
	if (extras.length !== view.fields.length) return;
	const properties: PivotProperty[] = [];
	for (const [axis, lines] of [[view.rows, view.rowLines], [view.columns, view.columnLines]] as const) {
		const places = axis.map((field) => {
			const extra = extras[field];
			if (!extra || !(extra.flags & IN_REPORT)) return undefined;
			const levels = axis.filter((other) => extras[other]?.hierarchy === extra.hierarchy && !(extras[other]!.flags & IS_PROPERTY));
			const level = levels.find((other) => extras[other]!.level === extra.level);
			return level === undefined ? undefined : { field, level, levels, items: Array.from(view.fields[level]!.items ?? [], (): number | undefined => undefined) };
		});
		const own = places.filter((place) => place !== undefined);
		if (!own.length) continue;
		const levels = own.map(({ level }) => axis.indexOf(level));
		const at = own.map(({ field }) => axis.indexOf(field));
		for (const line of lines) {
			const { path, type } = line;
			own.forEach(({ items }, i) => {
				const [item, member] = [path[at[i]!] ?? -1, path[levels[i]!] ?? -1];
				if (!type && item >= 0 && member >= 0 && member < items.length) items[member] = item;
			});
			if (type === BLANK_LINE) line.stored = path;
			const cut = places[path.length - 1] !== undefined;
			line.path = path.filter((_, i) => !places[i]);
			while (cut && line.path.at(-1) === -1) line.path.pop();
		}
		axis.splice(0, axis.length, ...axis.filter((_, i) => !places[i]));
		properties.push(...own);
	}
	if (properties.length) view.properties = properties;
}

/** Whether a line of row labels has no results: an empty one, or an outline item with its total below. */
export function isBare(view: PivotView, axis: readonly number[], { type, path, closed }: PivotLine): boolean {
	if (type === BLANK_LINE) return true;
	if (type || path.length >= axis.length || axis !== view.rows) return false;
	if (closed) return axis.indexOf(VALUES) >= path.length;
	const index = axis[path.length - 1]!;
	if (index === VALUES) return true;
	const field = view.fields[index];
	if (!field || !(field.flags & FIELD_BITS.outline)) return false;
	// The values of a collapsed item stand below it when the list of values lies further in.
	if (field.items?.[path.at(-1)!]?.collapsed) return axis.indexOf(VALUES) >= path.length;
	return !totalsAtTop(view, path.length - 1);
}

/** Whether an outline field at a level of the rows shows its total beside the item. */
export function totalsAtTop({ rows, fields }: PivotView, level: number): boolean {
	const { flags, subtotals } = fields[rows[level]!]!;
	const list = rows.indexOf(VALUES);
	// Several totals need lines of their own.
	return (flags & FIELD_BITS.subtotalsAtTop) !== 0 && subtotals !== 0 && !(subtotals & (subtotals - 1)) && list <= level;
}

/** Whether a line stands for a collapsed item with fields inside it. */
export function isClosed({ fields }: PivotView, axis: readonly number[], { type, path }: PivotLine): boolean {
	const field = axis[path.length - 1];
	if (type || field === undefined || field === VALUES || !axis.slice(path.length).some((inner) => inner !== VALUES)) return false;
	return fields[field]!.items?.[path.at(-1)!]?.collapsed === true;
}

/** Whether labels are centered in merged cells (`SXEx.fMergeLabels`). */
export const mergesLabels = ({ extra }: PivotView): boolean => (viewOf(extra).getUint16(16, true) & 0x10) !== 0;

/** Caption of the grand totals: of its own (`SXViewEx9.chGrand`), or the usual one. */
export function grandCaption({ rest }: PivotView): string {
	const data = rest.find(({ op }) => op === EXTRA9)?.data;
	return (data && data.length > 17 && new ByteReader(data, 14).xlString()) || 'Grand Total';
}

/**
 * What stands for empty results: nothing, or a zero where the table has a text of its own for them.
 * A table that shows them as they are has errors for averages of nothing. The text for errors can be empty.
 */
export function emptyResults({ extra }: PivotView): { zero: boolean; errors: boolean; text?: string } {
	const view = viewOf(extra);
	const bits = extra.length >= 18 ? view.getUint16(16, true) : 0x40;
	const own = extra.length >= 6 ? view.getUint16(4, true) : 0xffff;
	const length = extra.length >= 24 ? view.getUint16(2, true) : 0xffff;
	const string = new ByteReader(extra, 24);
	const text = length && length !== 0xffff ? string.chars(length, (string.u8() & 1) !== 0) : '';
	const hidden = (bits & 0x40) !== 0;
	return { zero: !hidden || (own !== 0xffff && own > 0), errors: !hidden, ...(bits & 0x20 ? { text } : {}) };
}

/** Rows and columns of the page fields above the table, and the place of each one. */
export function pageLayout({ extra, pages }: PivotView): { high: number; wide: number; places: [number, number][] } {
	const bits = extra.length >= 16 ? viewOf(extra).getUint16(14, true) : 0;
	const across = (bits & 1) !== 0;
	const wrap = (bits >>> 1) & 0xff || pages.length;
	const places = pages.map((_, i): [number, number] => {
		const [far, near] = [Math.floor(i / wrap), i % wrap];
		return across ? [far, near] : [near, far];
	});
	const most = (at: 0 | 1): number => places.reduce((max, place) => Math.max(max, place[at] + 1), 0);
	return { high: most(0), wide: most(1), places };
}

const text = (r: ByteReader, length: number): string => {
	const wide = (r.u8() & 1) !== 0;
	return length * (wide ? 2 : 1) > r.remaining ? refuse('pivot-table-not-supported') : r.chars(length, wide);
};
const optional = (r: ByteReader): string | undefined => {
	const length = r.u16();
	return length === 0xffff ? undefined : length ? text(r, length) : '';
};

/** Records of a table; `SXViewEx` and what follows it belong to tables on external cubes. */
/** `DBQUERYEXT`: more about the connection of an external query. */
export const CONNECTION: readonly number[] = [0x0803, 0x0804, 0x0805, 0x080a];

export const PIVOT_OPS: ReadonlySet<number> = new Set([
	...[VIEW, FIELD, ITEM, AXIS, LINES, PAGES, VALUE, EXTRA, FIELD_EXTRA, CONTINUE, TAG, EXTRA9, ADDL, ...RULES],
	...CONNECTION,
	...[0x080c, 0x080d, 0x080e, 0x080f, 0x0812, 0x0858],
]);

/** Start and end of every pivot table among the records of a sheet. */
export function viewRanges(records: readonly XlsRec[]): { start: number; end: number }[] {
	const out: { start: number; end: number }[] = [];
	for (let at = 0; at < records.length; at++) {
		if (records[at]!.op !== VIEW) continue;
		let end = at + 1;
		while (end < records.length && PIVOT_OPS.has(records[end]!.op) && records[end]!.op !== VIEW) end++;
		out.push({ start: at, end });
		at = end - 1;
	}
	return out;
}

function readLines(data: Uint8Array, count: number, width: number): PivotLine[] {
	const r = new ByteReader(data);
	const out: PivotLine[] = [];
	const items: number[] = [];
	for (let i = 0; i < count && r.remaining >= 8 + width * 2; i++) {
		r.skip(2);
		const type = LINE_TYPES.indexOf(r.u16() & 0x7fff);
		const shown = r.u16();
		const flags = r.u16();
		for (let k = 0; k < width; k++) items[k] = r.u16();
		const path = items.slice(0, type === 13 ? 0 : Math.min(shown, width)).map((item) => (item === 0x7fff ? -1 : item));
		out.push({ type, path, value: (flags >>> 1) & 0xff, ...(flags & 0x400 ? { block: true } : {}) });
	}
	return out;
}

/** Decode one table; `records` are those of `viewRanges`. */
export function readPivotView(records: readonly XlsRec[]): PivotView {
	const bad = (): never => refuse('pivot-table-not-supported');
	const joined: XlsRec[] = [];
	for (const record of records) {
		const last = joined.at(-1);
		if (record.op === CONTINUE && last && [AXIS, LINES, PAGES].includes(last.op))
			last.data = new ByteWriter().bytes(last.data).bytes(record.data).done();
		else joined.push({ op: record.op, data: record.data });
	}
	const head = joined[0]!.data;
	if (head.length < 44) bad();
	const r = new ByteReader(head);
	const [row, lastRow, col, lastCol] = [r.u16(), r.u16(), r.u16(), r.u16()];
	const [firstHead, firstData, firstDataCol, cache] = [r.u16(), r.u16(), r.u16(), r.u16()];
	r.skip(2);
	const [valuesAxis, valuesPosition] = [r.u16(), r.i16()];
	const [count, rowCount, columnCount, pageCount, valueCount] = [r.u16(), r.u16(), r.u16(), r.u16(), r.u16()];
	const [rowLines, columnLines] = [r.u16(), r.u16()];
	const [flags, autoFormat, nameLength, captionLength] = [r.u16(), r.u16(), r.u16(), r.u16()];
	const view: PivotView = {
		name: text(r, nameLength),
		cache,
		row,
		col,
		lastRow,
		lastCol,
		firstHead,
		firstData,
		firstDataCol,
		valuesAxis,
		valuesPosition,
		flags,
		autoFormat,
		valuesCaption: text(r, captionLength),
		fields: [],
		rows: [],
		columns: [],
		pages: [],
		values: [],
		rowLines: [],
		columnLines: [],
		extra: new Uint8Array(),
		rest: [],
	};
	let at = 1;
	const take = (op: number): ByteReader => {
		const record = joined[at++];
		return record?.op === op ? new ByteReader(record.data) : bad();
	};
	for (let i = 0; i < count; i++) {
		const f = take(FIELD);
		f.skip(4);
		const subtotals = f.u16();
		const items = f.u16();
		const caption = optional(f);
		const field: ViewField = {
			...(caption === undefined ? {} : { caption }),
			subtotals,
			flags: 0,
			sortBy: -1,
			showBy: -1,
			numFmt: 0,
			tail: new Uint8Array(),
		};
		if (items) field.items = [];
		for (let k = 0; k < items; k++) {
			const item = take(ITEM);
			const [type, bits, index] = [item.u16(), item.u16(), item.i16()];
			const name = optional(item);
			if (type) continue;
			if (index < 0) bad();
			field.items!.push({
				cache: index,
				hidden: (bits & 1) !== 0,
				collapsed: (bits & 2) !== 0,
				...(bits & 0x08 ? { calculated: true } : {}),
				...(bits & 0x10 ? { missing: true } : {}),
				...(name === undefined ? {} : { name }),
			});
		}
		const { data } = joined[at] ?? bad();
		const x = take(FIELD_EXTRA);
		field.flags = x.u32();
		field.sortBy = x.i16();
		field.showBy = x.i16();
		field.numFmt = x.u16();
		field.tail = data.slice(10);
		view.fields.push(field);
	}
	const axis = (size: number): number[] => {
		if (!size) return [];
		const list = take(AXIS);
		return Array.from({ length: size }, () => list.i16());
	};
	view.rows = axis(rowCount);
	view.columns = axis(columnCount);
	const placed = [...view.rows, ...view.columns];
	if (pageCount) {
		const list = take(PAGES);
		for (let i = 0; i < pageCount; i++) view.pages.push({ field: list.u16(), item: list.u16(), object: list.u16() });
	}
	for (let i = 0; i < valueCount; i++) {
		const v = take(VALUE);
		const [field, fn, show, baseField, baseItem, numFmt] = [v.u16(), v.u16(), v.u16(), v.u16(), v.u16(), v.u16()];
		view.values.push({ field, fn, show, baseField, baseItem, numFmt, name: optional(v) ?? '' });
	}
	const missing = (index: number): boolean => index !== VALUES && !view.fields[index];
	if (placed.some(missing) || view.pages.some((page) => missing(page.field)) || view.values.some((v) => missing(v.field)))
		bad();
	const lines = (total: number, width: number): PivotLine[] => {
		// An axis that a filter leaves empty has no record.
		if (!total) return [];
		const record = joined[at++];
		return record?.op === LINES ? readLines(record.data, total, width) : bad();
	};
	view.rowLines = lines(rowLines, rowCount);
	view.columnLines = lines(columnLines, columnCount);
	if (joined[at]?.op === LINES && !joined[at]!.data.length) at++;
	const extra = joined[at++];
	if (extra?.op !== EXTRA || extra.data.length < 24) return bad();
	view.extra = extra.data;
	view.rest = joined.slice(at);
	takeProperties(view);
	return view;
}

function string(out: ByteWriter, value: string | undefined): ByteWriter {
	if (value === undefined) return out.u16(0xffff);
	const wide = needsWide(value);
	return out.u16(value.length).u8(wide ? 1 : 0).chars(value, wide);
}

/** Whether a table shows a cube of an OLAP database (`SXViewEx`). */
export const isCube = ({ rest }: Pick<PivotView, 'rest'>): boolean => rest.some(({ op }) => op === 0x080c);

/**
 * How many places of a line are the same as in the line before it. That one leaves the places behind its
 * own open, but not those of further properties behind one that it shows.
 */
export function keptPlaces(last: readonly number[], path: readonly number[], isLevel: (at: number) => boolean): number {
	const open = isLevel(last.length - 1);
	let same = 0;
	while (same < path.length - 1 && (last[same] ?? (open || isLevel(same) ? -1 : undefined)) === path[same]) same++;
	return same;
}

function lineRecord(lines: readonly PivotLine[], axis: readonly number[], values: number, cube: boolean, levels: readonly number[] = axis): XlsRec[] {
	if (!lines.length) return [];
	const out = new ByteWriter();
	const position = values > 1 ? axis.indexOf(VALUES) : -1;
	let last: number[] = [];
	for (const { type, path, value, block, bare } of lines) {
		if (type === BLANK_LINE) {
			const gap = levels.length < axis.length ? path.findIndex((item, i) => item !== last[i]) : path.indexOf(-1);
			out.u16(gap < 0 ? Math.max(0, path.length - 1) : gap).u16(LINE_TYPES[type]!).u16(path.length).u16(0x2000);
			for (let i = 0; i < axis.length; i++) out.u16(path[i] === -1 ? 0x7fff : (path[i] ?? (levels.length < axis.length ? 0x7fff : 0)));
			last = path;
			continue;
		}
		const grand = type === 13;
		const shown = grand ? 1 : path.length;
		let same = 0;
		if (!grand) same = keptPlaces(last, path, (i) => levels.includes(axis[i]!));
		const named = grand || block ? position >= 0 : type > 0 && position >= 0 && path.length <= position;
		const flags =
			(named ? 1 : 0) | (value << 1) | (block ? 0x400 : type ? 0x200 : 0) | (grand ? 0x800 : 0) | (position >= 0 && !bare ? 0x1000 : 0);
		out.u16(same).u16(LINE_TYPES[type]!).u16(shown).u16(flags);
		// Totals over a cube name the value and leave the other levels open.
		const rest = (i: number): number => (cube && type && i === position && levels.length === axis.length ? value : grand && !(cube && i) ? 0 : 0x7fff);
		for (let i = 0; i < axis.length; i++) out.u16(path[i] === -1 ? 0x7fff : (path[i] ?? rest(i)));
		last = grand ? [] : path;
	}
	return splitRecord(LINES, out.done());
}

/** Encode a table. */
export function writePivotView(view: PivotView): XlsRec[] {
	const { fields, pages, values } = view;
	const { rows, columns, rowLines, columnLines } = drawnView(view);
	const head = new ByteWriter().u16(view.row).u16(view.lastRow).u16(view.col).u16(view.lastCol);
	head.u16(view.firstHead).u16(view.firstData).u16(view.firstDataCol).u16(view.cache).u16(0);
	head.u16(view.valuesAxis).u16(view.valuesPosition & 0xffff);
	head.u16(fields.length).u16(rows.length).u16(columns.length).u16(pages.length).u16(values.length);
	head.u16(view.rowLines.length).u16(view.columnLines.length).u16(view.flags).u16(view.autoFormat);
	head.u16(view.name.length).u16(view.valuesCaption.length);
	for (const value of [view.name, view.valuesCaption]) {
		const wide = needsWide(value);
		head.u8(wide ? 1 : 0).chars(value, wide);
	}
	const out = [rec(VIEW, head.done())];
	const paged = pages.map((page) => page.field);
	const summed = new Set(values.map((value) => value.field));
	fields.forEach((field, index) => {
		const place = rows.includes(index) ? 1 : columns.includes(index) ? 2 : paged.includes(index) ? 4 : 0;
		// Fields beside the table can keep their items.
		const subtotals = place || field.items
			? Array.from({ length: 12 }, (_, bit) => bit).filter((bit) => field.subtotals & (1 << bit))
			: [];
		const items = field.items ?? [];
		let used = 0;
		for (let bits = field.subtotals; bits; bits >>>= 1) used += bits & 1;
		const data = new ByteWriter().u16(place | (summed.has(index) ? 8 : 0)).u16(used).u16(field.subtotals);
		out.push(rec(FIELD, string(data.u16(items.length + subtotals.length), field.caption).done()));
		for (const item of items) {
			const bits = (item.hidden ? 1 : 0) | (item.collapsed ? 2 : 0) | (item.calculated ? 0x08 : 0) | (item.missing ? 0x10 : 0);
			out.push(rec(ITEM, string(new ByteWriter().u16(0).u16(bits).u16(item.cache), item.name).done()));
		}
		for (const bit of subtotals)
			out.push(rec(ITEM, new ByteWriter().u16(bit + 1).u16(0).u16(0xffff).u16(0xffff).done()));
		const extra = new ByteWriter().u32(field.flags).u16(field.sortBy & 0xffff).u16(field.showBy & 0xffff);
		out.push(rec(FIELD_EXTRA, extra.u16(field.numFmt).bytes(field.tail).done()));
	});
	for (const axis of [rows, columns]) {
		if (!axis.length) continue;
		const data = new ByteWriter();
		for (const index of axis) data.u16(index & 0xffff);
		out.push(...splitRecord(AXIS, data.done()));
	}
	if (pages.length) {
		const data = new ByteWriter();
		for (const { field, item, object } of pages) data.u16(field).u16(item).u16(object);
		out.push(...splitRecord(PAGES, data.done()));
	}
	for (const { field, fn, name, show, baseField, baseItem, numFmt } of values) {
		const data = new ByteWriter().u16(field).u16(fn).u16(show).u16(baseField).u16(baseItem).u16(numFmt);
		out.push(rec(VALUE, string(data, name).done()));
	}
	if (view.rowLines.length || view.columnLines.length) {
		out.push(...lineRecord(rowLines, rows, values.length, isCube(view), view.properties ? view.rows : rows));
		out.push(...lineRecord(columnLines, columns, values.length, isCube(view), view.properties ? view.columns : columns));
	}
	out.push(rec(EXTRA, view.extra), ...view.rest);
	return out;
}

/** Drop selections and formats, which point at items that may have moved. */
export function dropRules(view: PivotView): void {
	view.rest = view.rest.filter((record) => !RULES.includes(record.op));
	view.extra = new Uint8Array(view.extra);
	const bytes = viewOf(view.extra);
	bytes.setUint16(0, 0, true);
	bytes.setUint16(8, 0, true);
}
