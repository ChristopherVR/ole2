/**
 * Filters of one column, in lists and in the `AutoFilter` of a sheet: `AUTOFILTER`
 * (MS-XLS 2.4.6) for two conditions or a top ten, and `AutoFilter12` (2.4.7) with its
 * `AF12Criteria` for what Excel 2007 added. The rows a filter hides are worked out here,
 * because the file stores only that they are hidden.
 *
 * @module legacy-excel-auto-filter
 */
import { Pattern } from './legacy-excel-calc-criteria.js';
import { dateToSerial, serialToDate } from './legacy-excel-calc-dates.js';
import type { ShownIcon } from './legacy-excel-condition-icons.js';
import { XLS_ICON_SETS } from './legacy-excel-condition-visuals.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsIconSet, XlsRange } from './legacy-excel-workbook-types.js';
import { compareText } from './legacy-excel-text-order.js';

export const AUTO_FILTER_12 = 0x087e;
export const AUTO_FILTER_CRITERIA = 0x087f;

export type XlsFilterOperator = '=' | '<>' | '<' | '<=' | '>' | '>=';

export interface XlsFilterCriterion {
	operator: XlsFilterOperator;
	/** Text can hold the wildcards `*` and `?`. Empty text stands for blank cells. */
	value: string | number;
}

const DYNAMIC = [
	'aboveAverage', 'belowAverage', undefined, undefined, undefined, undefined, undefined,
	'tomorrow', 'today', 'yesterday', 'nextWeek', 'thisWeek', 'lastWeek', 'nextMonth', 'thisMonth', 'lastMonth',
	'nextQuarter', 'thisQuarter', 'lastQuarter', 'nextYear', 'thisYear', 'lastYear', 'yearToDate',
	'quarter1', 'quarter2', 'quarter3', 'quarter4',
	'january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december',
] as const;
/** Conditions that depend on the other values or on the date. */
export type XlsDynamicFilter = NonNullable<(typeof DYNAMIC)[number]>;

/** A year, or a month, day, hour, minute or second in it. Only cells with a date format count. */
export interface XlsFilterDate {
	year: number;
	month?: number;
	day?: number;
	hour?: number;
	minute?: number;
	second?: number;
}

/** What a column shows. */
export type XlsFilter =
	/** Cells that show one of these texts, or hold a date in one of `dates`. */
	| { type: 'values'; values: string[]; blanks?: boolean; dates?: XlsFilterDate[] }
	/** One or two conditions; `join` is `and` unless given. */
	| { type: 'custom'; criteria: XlsFilterCriterion[]; join?: 'and' | 'or' }
	| { type: 'top'; count: number; percent?: boolean; bottom?: boolean }
	| { type: 'dynamic'; condition: XlsDynamicFilter }
	/** Without `rgb`, cells without a fill or with the automatic text colour. */
	| { type: 'color'; of: 'fill' | 'font'; rgb?: string }
	/** Cells with this icon of a conditional format, counted from 0; without `icons`, those that show none. */
	| { type: 'icon'; icons?: XlsIconSet; icon?: number };

/** A cell of the filtered column. */
export interface FilterCell {
	value: string | number | boolean | null | { error: string };
	/** As the cell shows it. */
	text: string;
	/** `RRGGBB` of the fill and of the text, when they have one. */
	fill?: string;
	font?: string;
	/** Year to second, for a number with a date format. */
	date?: readonly number[];
	icon?: ShownIcon;
}

const NUMBER = 4;
const TEXT = 6;
const BLANKS = 0x0c;
const NON_BLANKS = 0x0e;
const OPERATORS: readonly (XlsFilterOperator | undefined)[] = [undefined, '<', '=', '<=', '>', '<>', '>='];
const OR = 1;
const SIMPLE = 0x04;
const TOP = 0x10;
const FROM_TOP = 0x20;
const PERCENT = 0x40;
const SHEET_FILTER = 0x08;
const NO_LIST = 0xffffffff;
const HEAD = 60;
const MAX_VALUES = 10_000;

const isWild = (text: string): boolean => /[*?]/.test(text);
const isPlain = ({ operator, value }: XlsFilterCriterion): boolean =>
	operator === '=' && (typeof value === 'number' || !isWild(value));

/** `AFDOper` with the text that follows the conditions, or `AF12Criteria`. */
function condition(input: XlsFilterCriterion | undefined): { oper: Uint8Array; text?: string } {
	const out = new ByteWriter();
	if (!input) return { oper: out.u16(0x0200).f64(0).done() };
	const { operator, value } = input;
	const sign = OPERATORS.indexOf(operator);
	if (sign < 1) refuse('invalid-filter');
	if (typeof value === 'number') {
		if (!Number.isFinite(value)) refuse('invalid-filter');
		return { oper: out.u8(NUMBER).u8(sign).f64(value).done() };
	}
	if (typeof value !== 'string' || value.length > 255) refuse('invalid-filter');
	if (!value) {
		if (operator !== '=' && operator !== '<>') refuse('invalid-filter');
		return { oper: out.u8(operator === '=' ? BLANKS : NON_BLANKS).u8(sign).f64(0).done() };
	}
	const compare = operator === '=' && !isWild(value) ? 1 : 0;
	return { oper: out.u8(TEXT).u8(sign).u32(0).u8(value.length).u8(compare).u16(0).done(), text: value };
}

function criterionBytes(input: XlsFilterCriterion): Uint8Array {
	const { oper, text } = condition(input);
	if (text === undefined) return oper;
	const wide = needsWide(text);
	// Here the length and the comparison of a text come first; `AUTOFILTER` has unused bytes before them.
	const ordered = new ByteWriter().bytes(oper.subarray(0, 2)).bytes(oper.subarray(6, 8)).bytes(new Uint8Array(6));
	return ordered.u8(wide ? 1 : 0).chars(text, wide).done();
}

/** The two conditions a filter can be stored with, or undefined when it needs `AutoFilter12`. */
function asConditions(filter: XlsFilter): { criteria: XlsFilterCriterion[]; or: boolean } | undefined {
	if (filter.type === 'custom') {
		const { criteria, join } = filter;
		if (!Array.isArray(criteria) || criteria.length < 1 || criteria.length > 2) refuse('invalid-filter');
		if (join !== undefined && join !== 'and' && join !== 'or') refuse('invalid-filter');
		return { criteria, or: join === 'or' };
	}
	if (filter.type !== 'values') return undefined;
	const { values, blanks, dates } = filter;
	if (!Array.isArray(values) || values.length > MAX_VALUES || values.some((value) => typeof value !== 'string'))
		refuse('invalid-filter');
	const all: XlsFilterCriterion[] = [...values.filter(Boolean), ...(blanks || values.includes('') ? [''] : [])].map(
		(value) => ({ operator: '=', value }),
	);
	if (dates?.length) {
		if (!Array.isArray(dates) || dates.length > MAX_VALUES) refuse('invalid-filter');
		dates.forEach(dateLevel);
		return undefined;
	}
	if (!all.length) refuse('invalid-filter');
	// A condition would take the wildcards of a text as such.
	return all.length > 2 || all.some(({ value }) => isWild(value as string)) ? undefined : { criteria: all, or: all.length > 1 };
}

/** What the filter writes: the body of `AUTOFILTER` after the column, and `AutoFilter12` with its criteria. */
export interface EncodedFilter {
	body: Uint8Array;
	extended?: { group: number; dynamic: number; criteria: XlsFilterCriterion[]; dates?: readonly XlsFilterDate[]; format?: Uint8Array };
}

/** Encode a filter for a column with the given cells. `now` decides what `today` means. */
export function encodeFilter(
	filter: XlsFilter,
	cells: readonly FilterCell[],
	context: FilterContext,
): EncodedFilter {
	const two = asConditions(filter);
	const pair = (flags: number, first?: XlsFilterCriterion, second?: XlsFilterCriterion): Uint8Array => {
		const parts = [condition(first), condition(second)];
		const out = new ByteWriter().u16(flags).bytes(parts[0]!.oper).bytes(second ? parts[1]!.oper : new Uint8Array(10));
		for (const { text } of parts) {
			if (text === undefined) continue;
			const wide = needsWide(text);
			out.u8(wide ? 1 : 0).chars(text, wide);
		}
		return out.done();
	};
	if (two) {
		const [first, second] = two.criteria;
		let flags = two.or ? OR : 0;
		two.criteria.forEach((item, i) => {
			const blank = item.value === '' && (item.operator === '=' || item.operator === '<>');
			if (blank || isPlain(item)) flags |= SIMPLE << i;
		});
		return { body: pair(flags, first, second) };
	}
	switch (filter.type) {
		case 'top': {
			const { count, percent = false, bottom = false } = filter;
			if (!Number.isInteger(count) || count < 1 || count > (percent ? 100 : 500)) refuse('invalid-filter');
			const limit = topLimit(filter, cells);
			const flags = TOP | (bottom ? 0 : FROM_TOP) | (percent ? PERCENT : 0) | (count << 7);
			return { body: pair(flags, limit === undefined ? undefined : { operator: bottom ? '<=' : '>=', value: limit }) };
		}
		case 'values':
			return {
				body: pair(0),
				extended: {
					group: 0,
					dynamic: 0,
					criteria: [
						...new Set([...filter.values.filter(Boolean), ...(filter.blanks || filter.values.includes('') ? [''] : [])]),
					].map((value) => {
						if (value.length > 255) refuse('invalid-filter');
						return { operator: '=', value };
					}),
					...(filter.dates ? { dates: filter.dates } : {}),
				},
			};
		case 'dynamic': {
			const at = DYNAMIC.indexOf(filter.condition);
			if (at < 0) refuse('invalid-filter');
			return { body: pair(0), extended: { group: 0, dynamic: at + 1, criteria: dynamicCriteria(filter.condition, cells, context) ?? [] } };
		}
		case 'color': {
			const { of, rgb } = filter;
			if ((of !== 'fill' && of !== 'font') || (rgb !== undefined && !/^#?[0-9a-f]{6}$/i.test(rgb))) refuse('invalid-filter');
			return { body: pair(0), extended: { group: of === 'fill' ? 1 : 2, dynamic: 0, criteria: [], format: colorFormat(rgb, context) } };
		}
		case 'icon': {
			const { icons, icon } = filter;
			const set = icons === undefined ? -1 : XLS_ICON_SETS.indexOf(icons);
			if (icons === undefined ? icon !== undefined : set < 0 || !Number.isInteger(icon) || icon! < 0 || icon! >= Number(icons[0])) refuse('invalid-filter');
			return { body: pair(0), extended: { group: 3, dynamic: 0, criteria: [], format: new ByteWriter().u32(set >>> 0).u32((icon ?? -1) >>> 0).done() } };
		}
		default:
			return refuse('invalid-filter');
	}
}

const DATE_PARTS = ['year', 'month', 'day', 'hour', 'minute', 'second'] as const;
const DATE_LIMITS = [[1900, 9999], [1, 12], [1, 31], [0, 23], [0, 59], [0, 59]] as const;

/** How exact a date is: 0 for a year, up to 5 for a second. */
function dateLevel(date: XlsFilterDate): number {
	const parts = DATE_PARTS.map((name) => date?.[name]);
	const level = parts.map((part) => part !== undefined).lastIndexOf(true);
	const valid = level >= 0 && DATE_LIMITS.every(([low, high], i) => i > level || (Number.isInteger(parts[i]) && parts[i]! >= low && parts[i]! <= high));
	return valid ? level : refuse('invalid-filter');
}

/** `AF12DateInfo` (MS-XLS 2.5.5). A year or month has the first day of it. */
const dateBytes = (date: XlsFilterDate): Uint8Array =>
	new ByteWriter().u16(date.year).u16(date.month ?? 1).u32(date.day ?? 1).u16(date.hour ?? 0).u16(date.minute ?? 0).u16(date.second ?? 0)
		.u16(0).u32(0).u32(dateLevel(date)).done();

function readDate(data: Uint8Array): XlsFilterDate | undefined {
	if (data.length < 36) return undefined;
	const view = viewOf(data);
	const level = view.getUint32(32, true);
	if (level > 5) return undefined;
	const parts = [view.getUint16(12, true), view.getUint16(14, true), view.getUint32(16, true), ...[20, 22, 24].map((at) => view.getUint16(at, true))];
	return Object.fromEntries(DATE_PARTS.slice(0, level + 1).map((name, i) => [name, parts[i]])) as unknown as XlsFilterDate;
}

export interface FilterContext {
	now: Date;
	date1904: boolean;
	/** Nearest entry of the palette for a colour. */
	paletteIndex(rgb: string): number;
}

/** `DXFN12`: the fill that Excel writes for both kinds of colour. */
function colorFormat(rgb: string | undefined, context: FilterContext): Uint8Array {
	const out = new ByteWriter().u32(0xa038ffff).u16(0x8006);
	if (rgb === undefined) return out.u16(0).u16(0x20c0).done();
	const [r, g, b] = [0, 2, 4].map((at) => parseInt(rgb.replace('#', '').slice(at, at + 2), 16));
	out.u16(0x0400).u16(context.paletteIndex(rgb.replace('#', '').toUpperCase()) | (9 << 7));
	out.u16(0).u16(0xffff).u16(0).u16(2);
	out.u16(4).u16(20).u16(2).u16(0).u8(r!).u8(g!).u8(b!).u8(0xff).u32(0).u32(0);
	return out.u16(5).u16(20).u16(2).u16(0).u32(0xffffffff).u32(0).u32(0).done();
}

/** `AutoFilter12` and its criteria. `range` is the whole filtered range, and `list` the number of a list. */
export function extendedRecords(
	{ group, dynamic, criteria, dates = [], format }: NonNullable<EncodedFilter['extended']>,
	column: number,
	range: XlsRange,
	list: number | undefined,
	hideArrow: boolean,
): XlsRec[] {
	const head = (op: number): ByteWriter =>
		new ByteWriter().u16(op).u16(1).u16(range.firstRow).u16(range.lastRow).u16(range.firstCol).u16(range.lastCol);
	const main = head(AUTO_FILTER_12)
		.u16(column)
		.u32(hideArrow ? 1 : 0)
		.u32(group)
		.u32(dynamic)
		.u32(criteria.length)
		.u32(dates.length)
		.u16(list === undefined ? SHEET_FILTER : 0)
		.u32(0)
		.u32(list ?? NO_LIST)
		.bytes(new Uint8Array(16));
	if (format) main.bytes(format);
	return [
		rec(AUTO_FILTER_12, main.done()),
		...criteria.map((item) => rec(AUTO_FILTER_CRITERIA, head(AUTO_FILTER_CRITERIA).bytes(criterionBytes(item)).done())),
		...dates.map((date) => rec(AUTO_FILTER_CRITERIA, head(AUTO_FILTER_CRITERIA).bytes(dateBytes(date)).done())),
	];
}

/** The numbers among cells, which is what top ten and average look at. */
const numbersOf = (cells: readonly FilterCell[]): number[] =>
	cells.flatMap(({ value }) => (typeof value === 'number' ? [value] : []));

function topLimit({ count, percent, bottom }: XlsFilter & { type: 'top' }, cells: readonly FilterCell[]): number | undefined {
	const numbers = numbersOf(cells).sort((a, b) => (bottom ? a - b : b - a));
	const take = percent ? Math.max(1, Math.floor((numbers.length * count) / 100)) : count;
	return numbers[Math.min(take, numbers.length) - 1];
}

/** Conditions Excel stores with a dynamic filter. Quarters and months of any year have none. */
function dynamicCriteria(name: XlsDynamicFilter, cells: readonly FilterCell[], { now, date1904 }: FilterContext): XlsFilterCriterion[] | undefined {
	if (name === 'aboveAverage' || name === 'belowAverage') {
		const numbers = numbersOf(cells);
		if (!numbers.length) return [];
		const average = numbers.reduce((sum, value) => sum + value, 0) / numbers.length;
		return [{ operator: name === 'aboveAverage' ? '>' : '<', value: average }];
	}
	const year = now.getFullYear();
	const month = now.getMonth() + 1;
	const day = now.getDate();
	const serial = (y: number, m: number, d: number): number => dateToSerial(y, m, d, date1904) ?? refuse('invalid-filter');
	const between = (from: number, to: number): XlsFilterCriterion[] => [
		{ operator: '>=', value: from },
		{ operator: '<', value: to },
	];
	const days = (from: number, count: number) => between(serial(year, month, day + from), serial(year, month, day + from + count));
	const months = (from: number, count: number) => between(serial(year, from, 1), serial(year, from + count, 1));
	const [, which, unit] = /^(next|this|last)(Week|Month|Quarter|Year)$/.exec(name) ?? [];
	const step = which === 'next' ? 1 : which === 'last' ? -1 : 0;
	if (unit === 'Week') return days(step * 7 - now.getDay(), 7);
	if (unit === 'Month') return months(month + step, 1);
	if (unit === 'Quarter') return months(Math.floor((month - 1) / 3) * 3 + 1 + step * 3, 3);
	if (unit === 'Year') return months(1 + step * 12, 12);
	if (name === 'today') return days(0, 1);
	if (name === 'tomorrow') return days(1, 1);
	if (name === 'yesterday') return days(-1, 1);
	if (name === 'yearToDate') return between(serial(year, 1, 1), serial(year, month, day + 1));
	return undefined;
}

function matches({ operator, value }: XlsFilterCriterion, cell: FilterCell): boolean {
	if (value === '') return (cell.text === '') === (operator === '=');
	if (typeof value === 'number') {
		if (typeof cell.value !== 'number') return operator === '<>';
		const other = cell.value;
		return operator === '=' ? other === value
			: operator === '<>' ? other !== value
			: operator === '<' ? other < value
			: operator === '<=' ? other <= value
			: operator === '>' ? other > value
			: other >= value;
	}
	if (operator === '=' || operator === '<>') return new Pattern(value).matches(cell.text) === (operator === '=');
	if (typeof cell.value !== 'string' || !cell.value) return false;
	const order = compareText(cell.text, value);
	return operator === '<' ? order < 0 : operator === '<=' ? order <= 0 : operator === '>' ? order > 0 : order >= 0;
}

/** Which cells a filter keeps visible. */
export function filterTest(filter: XlsFilter, cells: readonly FilterCell[], context: FilterContext): (cell: FilterCell) => boolean {
	const every = (criteria: readonly XlsFilterCriterion[]) => (cell: FilterCell) => criteria.every((item) => matches(item, cell));
	switch (filter.type) {
		case 'values': {
			const wanted = new Set(filter.values.map((value) => value.toLowerCase()));
			if (filter.blanks) wanted.add('');
			const dates = (filter.dates ?? []).map((date) => DATE_PARTS.slice(0, dateLevel(date) + 1).map((name) => date[name]!));
			return ({ text, date }) =>
				wanted.has(text.toLowerCase()) || (date !== undefined && dates.some((parts) => parts.every((part, i) => part === date[i])));
		}
		case 'custom':
			return filter.join === 'or'
				? (cell) => filter.criteria.some((item) => matches(item, cell))
				: every(filter.criteria);
		case 'top': {
			const limit = topLimit(filter, cells);
			if (limit === undefined) return () => false;
			return ({ value }) => typeof value === 'number' && (filter.bottom ? value <= limit : value >= limit);
		}
		case 'dynamic': {
			const criteria = dynamicCriteria(filter.condition, cells, context);
			if (criteria) return criteria.length ? every(criteria) : () => false;
			const at = DYNAMIC.indexOf(filter.condition);
			const quarter = at - DYNAMIC.indexOf('quarter1');
			return ({ value }) => {
				const date = typeof value === 'number' ? serialToDate(value, context.date1904) : undefined;
				if (!date) return false;
				return quarter < 4
					? Math.floor((date.month - 1) / 3) === quarter
					: date.month - 1 === at - DYNAMIC.indexOf('january');
			};
		}
		case 'color': {
			const wanted = filter.rgb?.replace('#', '').toUpperCase();
			return (cell) => (filter.of === 'fill' ? cell.fill : cell.font) === wanted;
		}
		case 'icon':
			return ({ icon }) => icon?.icons === filter.icons && icon?.icon === filter.icon;
		default:
			return refuse('invalid-filter');
	}
}

/** One `AFDOper`; `text` reads the characters that follow the conditions. */
function readCondition(data: Uint8Array, at: number, text: (length: number) => string, lengthAt = 6): XlsFilterCriterion | undefined {
	const view = viewOf(data);
	const type = view.getUint8(at);
	const operator = OPERATORS[view.getUint8(at + 1)] ?? '=';
	if (type === NUMBER) return { operator, value: view.getFloat64(at + 2, true) };
	if (type === 2) {
		const raw = view.getInt32(at + 2, true);
		const whole = raw & 2 ? raw >> 2 : new DataView(Uint32Array.of(0, raw & ~3).buffer).getFloat64(0, true);
		return { operator, value: raw & 1 ? whole / 100 : whole };
	}
	if (type === TEXT) return { operator, value: text(view.getUint8(at + lengthAt)) };
	if (type === 8) return { operator, value: view.getUint8(at + 3) ? 'error' : view.getUint8(at + 2) ? 'TRUE' : 'FALSE' };
	if (type === BLANKS) return { operator: '=', value: '' };
	if (type === NON_BLANKS) return { operator: '<>', value: '' };
	return undefined;
}

function textReader(data: Uint8Array, start: number): (length: number) => string {
	let at = start;
	return (length) => {
		const view = viewOf(data);
		const wide = view.getUint8(at++) & 1;
		let out = '';
		for (let i = 0; i < length; i++, at += wide ? 2 : 1)
			out += String.fromCharCode(wide ? view.getUint16(at, true) : view.getUint8(at));
		return out;
	};
}

/** Read the body of `AUTOFILTER` from its flags on. Undefined when it sets no condition. */
export function readFilterBody(body: Uint8Array): XlsFilter | undefined {
	const flags = viewOf(body).getUint16(0, true);
	if (flags & TOP)
		return {
			type: 'top',
			count: flags >>> 7,
			...(flags & PERCENT ? { percent: true } : {}),
			...(flags & FROM_TOP ? {} : { bottom: true }),
		};
	const text = textReader(body, 22);
	const criteria = [2, 12].flatMap((at) => readCondition(body, at, text) ?? []);
	if (!criteria.length) return undefined;
	const or = criteria.length > 1 && (flags & 3) === OR;
	if (criteria.every((item) => isPlain(item) && typeof item.value === 'string') && (or || criteria.length === 1))
		return valuesFilter(criteria);
	return { type: 'custom', criteria, ...(criteria.length > 1 ? { join: or ? 'or' : 'and' } : {}) };
}

function valuesFilter(criteria: readonly XlsFilterCriterion[]): XlsFilter & { type: 'values' } {
	const values = criteria.flatMap(({ value }) => (value === '' ? [] : [String(value)]));
	return { type: 'values', values, ...(values.length < criteria.length ? { blanks: true } : {}) };
}

/** `AutoFilter12` at `index`: the list and column it filters, and the filter unless that is in `AUTOFILTER`. */
export function readExtendedFilter(
	records: readonly XlsRec[],
	index: number,
): { list: number | undefined; column: number; span: number; filter?: XlsFilter; hidden: boolean } | undefined {
	const { data } = records[index]!;
	if (data.length < HEAD) return undefined;
	const view = viewOf(data);
	const group = view.getUint32(18, true);
	// Excel leaves any number here with a colour or icon, which have no criteria.
	const count = group ? 0 : view.getUint32(26, true);
	const dates = group ? 0 : view.getUint32(30, true);
	const own = view.getUint32(40, true);
	const span = 1 + count + dates;
	const list = own === NO_LIST ? undefined : own;
	const base = { list, column: view.getUint16(12, true), span, hidden: view.getUint32(14, true) !== 0 };
	const parts = records.slice(index + 1, index + span);
	if (count > MAX_VALUES * 2 || dates > MAX_VALUES * 2 || parts.length !== count + dates) return undefined;
	if (parts.some(({ op, data: part }) => op !== AUTO_FILTER_CRITERIA || part.length < 22)) return undefined;
	const dynamic = DYNAMIC[view.getUint32(22, true) - 1];
	if (dynamic) return { ...base, filter: { type: 'dynamic', condition: dynamic } };
	if (group === 3) {
		const icons = data.length >= HEAD + 8 ? XLS_ICON_SETS[view.getUint32(HEAD, true)] : undefined;
		return { ...base, filter: { type: 'icon', ...(icons ? { icons, icon: view.getUint32(HEAD + 4, true) } : {}) } };
	}
	if (group === 1 || group === 2) {
		const rgb = data.length >= HEAD + 30 && view.getUint16(HEAD + 22, true) === 2
			? [26, 27, 28].map((at) => data[HEAD + at]!.toString(16).padStart(2, '0')).join('').toUpperCase()
			: undefined;
		return { ...base, filter: { type: 'color', of: group === 1 ? 'fill' : 'font', ...(rgb ? { rgb } : {}) } };
	}
	const criteria = parts.slice(0, count).flatMap(({ data: part }) => readCondition(part, 12, textReader(part, 22), 2) ?? []);
	const chosen = parts.slice(count).flatMap(({ data: part }) => readDate(part) ?? []);
	if (!criteria.length && !chosen.length) return base;
	return { ...base, filter: { ...valuesFilter(criteria), ...(chosen.length ? { dates: chosen } : {}) } };
}
