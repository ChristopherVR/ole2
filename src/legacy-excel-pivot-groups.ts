/**
 * Groups of pivot table items: dates by month, numbers by interval and items put
 * together by hand (MS-XLS 2.2.5.3.7). A grouped field takes its items from the
 * values of a base field.
 *
 * @module legacy-excel-pivot-groups
 */
import { generalText } from './legacy-excel-calc-values.js';
import { dateParts, itemKey, type PivotItem } from './legacy-excel-pivot-items.js';
import { refuse } from './legacy-excel-stream-model.js';

/** Kinds of `SXRng.iByType`. */
export const RANGE_KINDS = ['numbers', 'seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years'] as const;
export type RangeKind = (typeof RANGE_KINDS)[number];

export interface GroupRange {
	kind: RangeKind;
	/** Limits, taken from the data at every refresh when automatic. Dates are serial numbers. */
	start: number;
	end: number;
	step: number;
	autoStart: boolean;
	autoEnd: boolean;
}

export interface FieldGroup {
	/** Field whose values are grouped; a field of numbers groups its own. */
	base: number;
	/** Captions, or single values that are in no group. */
	items: PivotItem[];
	range?: GroupRange;
	/** Group of every item of the base field. */
	map: number[];
}

const MAX_GROUPS = 32000;
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
/** Days before each month in a leap year, whose days all years share. */
const LEAP = [0, 31, 60, 91, 121, 152, 182, 213, 244, 274, 305, 335];
const DAY_NAMES = Array.from({ length: 366 }, (_, day) => {
	const month = LEAP.filter((start) => start <= day).length - 1;
	return `${day - LEAP[month]! + 1}-${MONTHS[month]!}`;
});
const two = (value: number): string => String(value).padStart(2, '0');

const dateText = (serial: number): string => {
	const [year, month, day] = dateParts(serial);
	return `${month}/${day}/${year}`;
};

/** Captions between the ones for values below and above the limits. */
function innerItems({ kind, start, end, step }: GroupRange, whole: boolean): string[] {
	switch (kind) {
		case 'seconds':
		case 'minutes':
			return Array.from({ length: 60 }, (_, i) => `:${two(i)}`);
		case 'hours':
			return Array.from({ length: 24 }, (_, i) => `${i % 12 || 12} ${i < 12 ? 'AM' : 'PM'}`);
		case 'days':
			if (step === 1) return DAY_NAMES;
			break;
		case 'months':
			return MONTHS;
		case 'quarters':
			return [1, 2, 3, 4].map((i) => `Qtr${i}`);
		case 'years': {
			const first = dateParts(start)[0]!;
			// The limit is the day after the last value.
			const last = dateParts(Math.max(start, end - 1))[0]!;
			return Array.from({ length: last - first + 1 }, (_, i) => String(first + i));
		}
	}
	const count = groupCount(start, end, step);
	return Array.from({ length: count }, (_, i) => {
		const from = start + i * step;
		const next = from + step;
		if (kind === 'days') return `${dateText(from)} - ${dateText(Math.min(next, end) - 1)}`;
		const to = i === count - 1 && next >= end ? (next === end || !whole ? next : next - 1) : whole ? next - 1 : next;
		return `${generalText(from)}-${generalText(to)}`;
	});
}

function groupCount(start: number, end: number, step: number): number {
	const count = Math.max(1, Math.ceil((end - start) / step - 1e-9));
	return count <= MAX_GROUPS ? count : refuse('pivot-item-limit');
}

/** Items of a grouped field: one below the limits, the groups, one above. */
export function rangeItems(range: GroupRange, values: readonly PivotItem[]): string[] {
	const text = range.kind === 'numbers' ? generalText : dateText;
	const whole =
		[range.start, range.end, range.step].every(Number.isInteger) &&
		values.every((value) => typeof value !== 'number' || Number.isInteger(value));
	const inner = innerItems(range, whole);
	// The last interval has its full length, and the item above starts behind it.
	const end = range.kind === 'numbers' ? range.start + inner.length * range.step : range.end;
	return [`<${text(range.start)}`, ...inner, `>${text(end)}`];
}

const isDate = (item: PivotItem): item is { date: number } =>
	typeof item === 'object' && item !== null && 'date' in item;

/** Position of a value among the items of its field. */
export function rangeIndex(range: GroupRange, count: number, item: PivotItem): number {
	const { kind, start, end, step } = range;
	const value = isDate(item) ? item.date : item;
	if (typeof value !== 'number') return refuse('pivot-group-needs-values');
	if (value < start) return 0;
	if (value > end || (kind !== 'numbers' && value >= end)) return count - 1;
	const [year, month, day, hour, minute, second] = dateParts(value);
	switch (kind) {
		case 'seconds':
			return second! + 1;
		case 'minutes':
			return minute! + 1;
		case 'hours':
			return hour! + 1;
		case 'months':
			return month!;
		case 'quarters':
			return Math.ceil(month! / 3);
		case 'years':
			return year! - dateParts(start)[0]! + 1;
		case 'days':
			if (step === 1) return LEAP[month! - 1]! + day!;
	}
	// A value at the upper limit belongs to the last group.
	return Math.min(Math.floor((value - start) / step + 1e-9), groupCount(start, end, step) - 1) + 1;
}

/** Limits that follow the data. */
export function fitRange(range: GroupRange, values: readonly PivotItem[]): GroupRange {
	const numbers = values.map((item) => {
		const value = isDate(item) ? item.date : item;
		if (range.kind !== 'numbers' && !isDate(item)) return refuse('pivot-group-needs-dates');
		return typeof value === 'number' ? value : refuse('pivot-group-needs-values');
	});
	const dates = range.kind !== 'numbers';
	const [low, high] = numbers.reduce(([a, b], value) => [Math.min(a, value), Math.max(b, value)], [Infinity, -Infinity]);
	const start = range.autoStart ? (dates ? Math.floor(low!) : low!) : range.start;
	const end = range.autoEnd ? (dates ? Math.floor(high!) + 1 : high!) : range.end;
	if (!(Number.isFinite(start) && Number.isFinite(end) && end >= start)) refuse('invalid-pivot-group');
	return { ...range, start, end };
}

/** Rebuild a group for new items of its base field. */
export function refreshGroup(group: FieldGroup, before: readonly PivotItem[], items: readonly PivotItem[]): FieldGroup {
	if (group.range) {
		const range = fitRange(group.range, items);
		const captions = rangeItems(range, items);
		return { base: group.base, range, items: captions, map: items.map((item) => rangeIndex(range, captions.length, item)) };
	}
	const known = new Map(before.map((item, i) => [itemKey(item), group.items[group.map[i]!]!]));
	return gather(group.base, items, (item) => known.get(itemKey(item)) ?? item);
}

/** Group items by the value that `of` gives them. */
export function gather(base: number, items: readonly PivotItem[], of: (item: PivotItem) => PivotItem): FieldGroup {
	const out: PivotItem[] = [];
	const at = new Map<string, number>();
	const map = items.map((item) => {
		const value = of(item);
		const key = itemKey(value);
		let index = at.get(key);
		if (index === undefined) at.set(key, (index = out.push(value) - 1));
		return index;
	});
	return { base, items: out, map };
}
