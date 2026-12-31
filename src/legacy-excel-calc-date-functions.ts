/**
 * Date and time functions of the formula calculator, and the day counts that
 * the financial functions share.
 *
 * @module legacy-excel-calc-date-functions
 */
import {
	daysInMonth,
	dateToSerial,
	isLeap,
	lastSerial,
	serialToDate,
	serialToTime,
	type DateParts,
} from './legacy-excel-calc-dates.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import {
	E,
	isError,
	Matrix,
	Reference,
	XlsUncalculated,
	type Operand,
} from './legacy-excel-calc-values.js';

export const DATES: FunctionTable = new Map();
const def = definer(DATES);

/** Calendar date of a serial, or `#NUM!`. */
export function dateOf(c: CalcContext, serial: number): DateParts {
	const date = serialToDate(serial, c.rules.date1904);
	if (!date) throw E.NUM;
	return date;
}
export function serialOf(c: CalcContext, year: number, month: number, day: number): number {
	const serial = dateToSerial(year, month, day, c.rules.date1904);
	if (serial === undefined) throw E.NUM;
	return serial;
}
/**
 * In a workbook with 1904 dates some functions take a serial for the date 1462 days later,
 * which moves the ends of months and years. This makes a 1900 serial of it.
 */
export const LATER = 2 * 1462;
/** The same settings with 1900 dates, for functions that only look at dates. */
export const plain = (c: CalcContext): CalcContext => Object.create(c, { rules: { value: { ...c.rules, date1904: false } } }) as CalcContext;
/** Excel counts below zero with 1904 dates. */
const early = (c: CalcContext, year: number): void => {
	if (c.rules.date1904 && year < 1904) throw new XlsUncalculated('date-before-1904');
};
/** The same day some months later, or the last one of a shorter month. */
export function addMonths(c: CalcContext, serial: number, months: number): number {
	const { year, month, day } = dateOf(c, serial);
	const at = year * 12 + month - 1 + months;
	const [y, m] = [Math.floor(at / 12), (at % 12) + 1];
	early(c, y);
	return serialOf(c, y, m, Math.min(day, daysInMonth(y, m)));
}
/** Weekday from 0, Sunday. */
export const weekday = (c: CalcContext, serial: number): number =>
	(((Math.floor(serial) + (c.rules.date1904 ? 5 : 6)) % 7) + 7) % 7;

def('NOW', '', (c) => c.calculator.workbook.now());
def('TODAY', '', (c) => Math.floor(c.calculator.workbook.now()));
def('DATE', 'nnn', (c, y, m, d) => {
	let year = Math.trunc(y);
	if (year < 0 || year > 9999) throw E.NUM;
	if (year < 1900) year += 1900;
	// Both are 16-bit numbers, and a day outside them counts as the largest.
	const month = Math.floor(m);
	if (Math.abs(month) > 32767) throw E.NUM;
	const day = Math.abs(d) > 32767 ? 32767 : Math.floor(d);
	return serialOf(c, year, month, day);
});
/** Whole day of a serial whose time is rounded to seconds. */
const nearDay = (serial: number): number => Math.floor(Math.floor(serial * 86400 + 0.5) / 86400);
def('YEAR', 'n', (c, serial) => dateOf(c, nearDay(serial)).year);
def('MONTH', 'n', (c, serial) => dateOf(c, nearDay(serial)).month);
def('DAY', 'n', (c, serial) => dateOf(c, nearDay(serial)).day);
const time = (c: CalcContext, serial: number) => {
	if (serial < 0 || serial >= lastSerial(c.rules.date1904) + 1) throw E.NUM;
	return serialToTime(serial);
};
def('HOUR', 'n', (c, serial) => time(c, serial).hours);
def('MINUTE', 'n', (c, serial) => time(c, serial).minutes);
def('SECOND', 'n', (c, serial) => time(c, serial).seconds);
def('TIME', 'nnn', (_, h, m, s) => {
	const [hours, minutes, seconds] = [Math.trunc(h), Math.trunc(m), Math.trunc(s)];
	if ([hours, minutes, seconds].some((part) => Math.abs(part) > 32767)) throw E.NUM;
	const total = hours * 3600 + minutes * 60 + seconds;
	if (total < 0) throw E.NUM;
	return (total % 86400) / 86400;
});
def('WEEKDAY', 'nn?', (c, serial, kind = 1) => {
	dateOf(c, serial);
	const at = weekday(c, nearDay(serial));
	const type = Math.trunc(kind);
	if (type === 1) return at + 1;
	if (type === 2) return ((at + 6) % 7) + 1;
	if (type === 3) return (at + 6) % 7;
	if (type >= 11 && type <= 17) return ((at + 7 - ((type - 10) % 7)) % 7) + 1;
	throw E.NUM;
});
def('DAYS', 'xx', (c, end, start) => {
	const [a, b] = [Math.floor(c.number(end)), Math.floor(c.number(start))];
	dateOf(c, a);
	dateOf(c, b);
	return a - b;
});
def('EDATE', 'aa', (c, start, months) => addMonths(c, start, Math.trunc(months)));
def('EOMONTH', 'aa', (c, start, months) => {
	const { year, month } = dateOf(c, start);
	const at = year * 12 + month - 1 + Math.trunc(months);
	const [y, m] = [Math.floor(at / 12), (at % 12) + 1];
	early(c, y);
	if (y < 1900) throw E.NUM;
	return serialOf(c, y, m, daysInMonth(y, m));
});
const isoWeek = (c: CalcContext, serial: number): number => {
	const day = Math.floor(serial);
	// The Thursday of the week decides the year.
	const thursday = day - ((weekday(c, day) + 6) % 7) + 3;
	if (thursday < 1) return c.rules.date1904 ? 53 : 52;
	const { year } = dateOf(c, Math.max(thursday, 0));
	return Math.floor((thursday - serialOf(c, year, 1, 1)) / 7) + 1;
};
def('ISOWEEKNUM', 'n', (c, serial) => {
	dateOf(c, serial);
	return isoWeek(c, serial);
});
def('WEEKNUM', 'aa?', (c, serial, kind = 1) => {
	const { year } = dateOf(c, serial);
	const type = Math.trunc(kind);
	if (type === 21) return isoWeek(c, serial);
	const start = type === 1 || type === 17 ? 0 : type === 2 ? 1 : type >= 11 && type <= 16 ? type - 10 : -1;
	if (start < 0) throw E.NUM;
	const first = serialOf(c, year, 1, 1);
	return Math.floor((Math.floor(serial) - first + ((weekday(c, first) - start + 7) % 7)) / 7) + 1;
});

const lastOfFebruary = ({ year, month, day }: DateParts, bond: boolean): boolean =>
	month === 2 && day >= (isLeap(year) || (year === 1900 && !bond) ? 29 : 28);
/** Days between dates in months of 30: the NASD method, or the European one. */
export function days360(from: DateParts, to: DateParts, european: boolean, bond = false): number {
	let [d1, d2] = [from.day, to.day];
	if (european) [d1, d2] = [Math.min(d1, 30), Math.min(d2, 30)];
	else {
		if (bond && lastOfFebruary(from, bond) && lastOfFebruary(to, bond)) d2 = 30;
		if (lastOfFebruary(from, bond)) d1 = 30;
		if (d2 === 31 && (bond ? from.day : d1) >= 30) d2 = 30;
		if (d1 === 31) d1 = 30;
	}
	return (to.year - from.year) * 360 + (to.month - from.month) * 30 + d2 - d1;
}
def('DAYS360', 'nnb?', (c, a, b, european = false) => {
	const [from, to] = [dateOf(c, a), dateOf(c, b)];
	return days360(from, to, european);
});
/** Fraction of a year between two dates by day count basis. */
export function yearFraction(c: CalcContext, a: number, b: number, basisArg: number): number {
	const basis = Math.trunc(basisArg);
	if (basis < 0 || basis > 4) throw E.NUM;
	const [low, high] = a <= b ? [Math.floor(a), Math.floor(b)] : [Math.floor(b), Math.floor(a)];
	// With 1904 dates Excel counts months of 30 days from the day after.
	const late = c.rules.date1904 && (basis === 0 || basis === 4) ? 1 : 0;
	dateOf(c, low);
	const [from, to] = [dateOf(c, low + late), dateOf(c, high + late)];
	if (low === high) return 0;
	if (basis === 0) return days360(from, to, false, true) / 360;
	if (basis === 4) return days360(from, to, true) / 360;
	const days = high - low;
	if (basis === 2) return days / 360;
	if (basis === 3) return days / 365;
	return days / yearLength(c, low, high);
}
/** Days in the year of the actual/actual count: this year's, or an average over the years touched. */
export function yearLength(c: CalcContext, low: number, high: number): number {
	if (c.rules.date1904) return yearLength(plain(c), low + LATER, high + LATER);
	const [from, to] = [dateOf(c, low), dateOf(c, high)];
	const within =
		to.year === from.year ||
		(to.year === from.year + 1 && (to.month < from.month || (to.month === from.month && to.day <= from.day)));
	if (within) {
		const leap =
			(from.year === to.year && isLeap(from.year)) ||
			(from.year !== to.year &&
				((isLeap(from.year) && low <= serialOf(c, from.year, 2, 29)) ||
					(isLeap(to.year) && high >= serialOf(c, to.year, 2, 29))));
		return leap ? 366 : 365;
	}
	const years = to.year - from.year + 1;
	return (serialOf(c, to.year + 1, 1, 1) - serialOf(c, from.year, 1, 1)) / years;
}
def('YEARFRAC', 'aaa?', (c, a, b, basis = 0) => yearFraction(c, a, b, basis));
def('DATEDIF', 'nnt', (c, a, b, unit: string) => {
	const [low, high] = [Math.floor(a), Math.floor(b)];
	if (low > high) throw E.NUM;
	const [from, to] = [dateOf(c, low), dateOf(c, high)];
	const months = (to.year - from.year) * 12 + to.month - from.month - (to.day < from.day ? 1 : 0);
	switch (unit.toLowerCase()) {
		case 'd':
			return high - low;
		case 'm':
			return months;
		case 'y':
			return Math.floor(months / 12);
		case 'ym':
			return months % 12;
		case 'yd': {
			// Counted from the year of the first date, but days borrowed from February are those of the last one.
			const next = to.month < from.month || (to.month === from.month && to.day < from.day);
			if (to.month === 3 && to.day < from.day) return high - serialOf(c, to.year - (next ? 1 : 0), from.month, from.day);
			return serialOf(c, from.year + (next ? 1 : 0), to.month, to.day) - low;
		}
		case 'md': {
			if (to.day >= from.day) return to.day - from.day;
			return high - serialOf(c, to.year, to.month - 1, from.day);
		}
		default:
			throw E.NUM;
	}
});

/** Whole serials of a list of holidays. */
function holidays(c: CalcContext, operand: Operand | undefined): Set<number> {
	const out = new Set<number>();
	if (operand === undefined || operand === null) return out;
	const add = (value: unknown): void => {
		if (value === null) return;
		if (isError(value)) throw value;
		if (typeof value === 'boolean') throw E.VALUE;
		const day = Math.floor(c.number(value as number));
		dateOf(c, day);
		out.add(day);
	};
	if (operand instanceof Matrix || operand instanceof Reference) c.each(operand, add);
	else add(operand);
	return out;
}
/** Days off, from Sunday. */
function weekend(c: CalcContext, operand: Operand | undefined): boolean[] {
	const value = operand === undefined || operand === null ? 1 : c.scalar(operand);
	if (isError(value)) throw value;
	if (typeof value === 'string') {
		if (!/^[01]{7}$/.test(value)) throw E.VALUE;
		return [6, 0, 1, 2, 3, 4, 5].map((at) => value[at] === '1');
	}
	const kind = Math.trunc(c.number(value));
	const off = new Array<boolean>(7).fill(false);
	if (kind >= 1 && kind <= 7) {
		off[(kind + 5) % 7] = true;
		off[(kind + 6) % 7] = true;
	} else if (kind >= 11 && kind <= 17) off[kind - 11] = true;
	else throw E.NUM;
	return off;
}
function networkDays(c: CalcContext, a: number, b: number, off: readonly boolean[], free: ReadonlySet<number>): number {
	const [low, high] = [Math.floor(Math.min(a, b)), Math.floor(Math.max(a, b))];
	dateOf(c, low);
	dateOf(c, high);
	const working = off.filter((day) => !day).length;
	const total = high - low + 1;
	let count = Math.floor(total / 7) * working;
	for (let i = 0; i < total % 7; i++) if (!off[weekday(c, low + i)]) count++;
	for (const day of free) if (day >= low && day <= high && !off[weekday(c, day)]) count--;
	return a > b ? -count : count;
}
function workDay(c: CalcContext, start: number, daysArg: number, off: readonly boolean[], free: ReadonlySet<number>): number {
	let day = Math.floor(start);
	dateOf(c, day);
	let left = Math.floor(daysArg);
	const step = Math.sign(left);
	const working = off.filter((item) => !item).length;
	if (!working) throw E.VALUE;
	if (Math.abs(left) > lastSerial(false)) throw E.NUM;
	left = Math.abs(left);
	while (left > 0) {
		day += step;
		if (day < 0 || day > lastSerial(c.rules.date1904)) throw E.NUM;
		if (!off[weekday(c, day)] && !free.has(day)) left--;
	}
	return day;
}
const WEEKEND = [true, false, false, false, false, false, true];
def('NETWORKDAYS', 'aar?', (c, a, b, free?: Operand) => networkDays(c, a, b, WEEKEND, holidays(c, free)));
def('NETWORKDAYS.INTL', 'aar?r?', (c, a, b, off?: Operand, free?: Operand) =>
	networkDays(c, a, b, weekend(c, off), holidays(c, free)),
);
def('WORKDAY', 'aar?', (c, a, days, free?: Operand) => workDay(c, a, days, WEEKEND, holidays(c, free)));
def('WORKDAY.INTL', 'aar?r?', (c, a, days, off?: Operand, free?: Operand) =>
	Math.floor(days) === 0 ? workDay(c, a, 0, WEEKEND, new Set()) : workDay(c, a, days, weekend(c, off), holidays(c, free)),
);
