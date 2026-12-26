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
		// With wildcards a text either matches, at its start for an order, or counts as greater.
		if (sign === 2 || sign === 5) return pattern(value).test(item.text) === (sign === 2);
		return holds(sign, pattern(`${value}*`).test(item.text) ? 0 : 1);
	}
	// Numbers and dates come before texts.
	const before = typeof item.value === 'number' && compareText(item.text, value) !== 0;
	return holds(sign, before ? -1 : compareText(item.text, value));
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

/** Items that pass a filter by value, out of the results of all items of a group. */
export function valuePasses({ best, tests, either }: PivotFilter, totals: ReadonlyMap<number, number>): Set<number> {
	if (!best) {
		const passes = (total: number): boolean => {
			const check = ({ sign, value }: FilterTest): boolean => typeof value === 'number' && holds(sign, total - value);
			return either ? tests.some(check) : tests.every(check);
		};
		return new Set([...totals].filter(([, total]) => passes(total)).map(([at]) => at));
	}
	// Among the largest and smallest items those without a result count as zero.
	const known = [...totals].map(([at, total]) => [at, Number.isFinite(total) ? total : 0] as const);
	const up = best.top ? 1 : -1;
	const sorted = [...known].sort((a, b) => (b[1] - a[1]) * up);
	const sum = known.reduce((all, [, total]) => all + total, 0);
	const goal = best.unit === 'percent' ? (sum * best.count) / 100 : best.count;
	let [left, last] = [goal, undefined as number | undefined];
	const chosen = new Set<number>();
	for (const [at, total] of sorted) {
		// Items that tie with the last one stay as well when items are counted.
		if (left <= 0 && !(best.unit === 'items' && total === last)) break;
		chosen.add(at);
		last = total;
		left -= best.unit === 'items' ? 1 : total;
	}
	return chosen;
}
