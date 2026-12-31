/**
 * The label, date and value filters of pivot tables of Excel 2007 and later: which items
 * of a field they leave.
 *
 * @module legacy-excel-pivot-filters
 */
import { compareText } from './legacy-excel-calc-values.js';
import { dateParts } from './legacy-excel-pivot-items.js';
import type { FilterTest, PivotFilter } from './legacy-excel-pivot-newer.js';

const DAY = 86400000;
const EPOCH = Date.UTC(1899, 11, 30);
/** The code of `#DIV/0!`, which an average of nothing gives. */
const DIVISION = 7;
/** First and last value of `CFT` for periods that depend on the day, then for quarters and months of any year. */
const [TOMORROW, YEAR_TO_DATE, QUARTER, MONTH, LAST_MONTH] = [0x08, 0x17, 0x18, 0x1c, 0x27];
/** `SxFT` of filters by date. */
const FIRST_DATE = 0x1a;

export interface FilterItem {
	value: unknown;
	text: string;
	date?: boolean;
}

/** Whether a filter looks at the values of an item, not at its label. */
export const byValue = ({ type }: PivotFilter): boolean => type < 4 || (type >= 0x12 && type < FIRST_DATE);

/** Days of a period that depends on the current day: the first one and the one after it. */
export function periodDays(custom: number, now: Date): [number, number] | undefined {
	if (custom < TOMORROW || custom > YEAR_TO_DATE) return undefined;
	const [year, month] = [now.getFullYear(), now.getMonth()];
	const day = (y: number, m: number, d: number): number => (Date.UTC(y, m, d) - EPOCH) / DAY;
	const today = day(year, month, now.getDate());
	// Tomorrow, today and yesterday, then the next, this and the last week, month, quarter and year.
	const step = 1 - ((custom - TOMORROW) % 3);
	switch (Math.floor((custom - TOMORROW) / 3)) {
		case 0:
			return [today + step, today + step + 1];
		case 1: {
			const start = today - now.getDay() + step * 7;
			return [start, start + 7];
		}
		case 2:
			return [day(year, month + step, 1), day(year, month + step + 1, 1)];
		case 3: {
			const start = month - (month % 3) + step * 3;
			return [day(year, start, 1), day(year, start + 3, 1)];
		}
		case 4:
			return [day(year + step, 0, 1), day(year + step + 1, 0, 1)];
		default:
			return [day(year, 0, 1), today + 1];
	}
}

function pattern(text: string): RegExp {
	let source = '';
	for (let i = 0; i < text.length; i++) {
		const char = text[i]!;
		if (char === '~' && '*?~'.includes(text[i + 1] ?? ' ')) source += `\\${text[++i]!}`;
		else source += char === '*' ? '[^]*' : char === '?' ? '[^]' : char.replace(/[\\^$.*+?()[\]{}|/-]/u, '\\$&');
	}
	return new RegExp(`^${source}$`, 'iu');
}

/** Whether a comparison holds, given how the item stands to its value. */
function holds(sign: number, order: number): boolean {
	return (order < 0 ? sign & 1 : order > 0 ? sign & 4 : sign & 2) !== 0;
}

function test({ sign, value, plain }: FilterTest, item: FilterItem): boolean {
	if (typeof value === 'number') return typeof item.value === 'number' ? holds(sign, item.value - value) : sign === 5;
	if (!plain) {
		// With wildcards a text either matches or counts as greater.
		return holds(sign, pattern(value).test(item.text) ? 0 : 1);
	}
	// Numbers are compared as text too: 12 comes before 5.
	return holds(sign, compareText(item.text, value));
}

/** Whether the label of an item passes a filter by label or by date. */
export function labelPasses(filter: PivotFilter, item: FilterItem, now: Date): boolean {
	const { custom, tests, either, type } = filter;
	if (type >= FIRST_DATE && typeof item.value !== 'number') return false;
	const day = item.value as number;
	const period = periodDays(custom, now);
	if (period) return day >= period[0] && day < period[1];
	if (custom >= QUARTER && custom <= LAST_MONTH) {
		const month = dateParts(day)[1];
		return custom >= MONTH ? month === custom - MONTH + 1 : Math.ceil(month / 3) === custom - QUARTER + 1;
	}
	if (!tests.length) return true;
	return either ? tests.some((entry) => test(entry, item)) : tests.every((entry) => test(entry, item));
}

/** What a number becomes when Excel writes the code of an error over its first bytes. */
function overwritten(number: number, code: number): number {
	// What would be too small for a number of full precision counts as nothing.
	if (!number) return 0;
	const view = new DataView(new ArrayBuffer(8));
	view.setFloat64(0, number, true);
	view.setUint32(0, code, true);
	return view.getFloat64(0, true);
}

/**
 * Items that pass a filter by value, out of the results of all items of a group.
 *
 * Excel keeps the results in one list for all groups of a filter. An item with an error has no number of
 * its own there, so that it counts with the one that the group before left in its place. `slots` is that
 * list, and `codes` has the errors of the items. In Excel the list starts with whatever was in memory.
 */
export function valuePasses({ best, tests, either }: PivotFilter, totals: ReadonlyMap<number, number>, slots: number[] = [], codes?: ReadonlyMap<number, number>): Set<number> {
	if (!best) {
		const passes = (total: number): boolean => {
			// An error only differs from a number.
			if (!Number.isFinite(total)) return tests.length === 1 && tests[0]!.sign === 5;
			const check = ({ sign, value }: FilterTest): boolean => typeof value === 'number' && holds(sign, total - value);
			return either ? tests.some(check) : tests.every(check);
		};
		return new Set([...totals].filter(([, total]) => passes(total)).map(([at]) => at));
	}
	// Items with an error come last among the largest and the smallest items alike. Of two errors the one with
	// the lower code is the larger.
	const sorted = [...totals.keys()].sort((x, y) => x - y);
	const results = new Map<number, number>();
	sorted.forEach((at, place) => {
		const total = totals.get(at)!;
		results.set(at, Number.isFinite(total) ? total : overwritten(slots[place] ?? 0, codes?.get(at) ?? DIVISION));
	});
	const code = (at: number): number => codes?.get(at) ?? DIVISION;
	const steps = new Map([...new Set([...totals.values()].filter(Number.isFinite))].sort((x, y) => x - y).map((total, step) => [total, step]));
	const rank = (at: number): number => steps.get(totals.get(at)!) ?? (best.top ? 0 : steps.size + 256) - 1 - code(at);
	quickSort(sorted, rank, !best.top);
	// Sorting moves the numbers in the list too.
	sorted.forEach((at, place) => (slots[place] = results.get(at)!));
	const sum = sorted.reduce((all, at) => all + results.get(at)!, 0);
	const chosen = new Set<number>();
	let [reached, previous] = [0, undefined as number | undefined];
	/** Whether the items so far are enough. A percentage of nothing is never reached. */
	const enough = (): boolean => best.count <= 0 || (best.unit === 'percent' ? sum !== 0 && (reached / sum) * 100 >= best.count : reached >= best.count);
	for (const at of sorted) {
		const total = results.get(at)!;
		// The first item always stays. Items that tie with the last one stay as well when items are counted.
		if (chosen.size && enough() && !(best.unit === 'items' && rank(at) === previous)) break;
		chosen.add(at);
		previous = rank(at);
		reached += best.unit === 'items' ? 1 : total;
	}
	return chosen;
}

/** Excel's way to sort: a quicksort around the middle item, which gives equal items an order of its own. */
export function quickSort(list: number[], value: (item: number) => number, up: boolean, low = 0, high = list.length - 1): void {
	while (low < high) {
		const swap = (a: number, b: number): void => {
			[list[a], list[b]] = [list[b]!, list[a]!];
		};
		swap(low, (low + high) >> 1);
		const pivot = value(list[low]!);
		let last = low;
		for (let i = low + 1; i <= high; i++) if (up ? value(list[i]!) < pivot : value(list[i]!) >= pivot) swap(++last, i);
		swap(low, last);
		// The shorter part first, so that equal items do not nest calls.
		if (last - low < high - last) {
			quickSort(list, value, up, low, last - 1);
			low = last + 1;
		} else {
			quickSort(list, value, up, last + 1, high);
			high = last - 1;
		}
	}
}
