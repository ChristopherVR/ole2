/**
 * Excel serial dates in the 1900 and 1904 systems, and dates written as text.
 * The 1900 system keeps the day 1900-02-29 that never existed.
 *
 * @module legacy-excel-calc-dates
 */
import { ENGLISH } from './legacy-excel-locale.js';
import type { TextRules } from './legacy-excel-calc-values.js';
import { XlsUncalculated } from './legacy-excel-calc-values.js';

const DAY = 86400000;
/** 1899-12-30, day zero for dates after February 1900. */
const EPOCH = Date.UTC(1899, 11, 30) / DAY;
const EPOCH_1904 = Date.UTC(1904, 0, 1) / DAY;
/** 9999-12-31 in each system. */
const LAST = 2958465;
const LAST_1904 = 2957003;

export interface DateParts {
	year: number;
	/** One-based. */
	month: number;
	day: number;
}

export function lastSerial(date1904: boolean): number {
	return date1904 ? LAST_1904 : LAST;
}

/** Calendar date of a whole serial, or undefined outside the date range. */
export function serialToDate(serial: number, date1904: boolean): DateParts | undefined {
	const day = Math.floor(serial);
	if (day < 0 || day > lastSerial(date1904)) return undefined;
	if (!date1904) {
		if (day === 0) return { year: 1900, month: 1, day: 0 };
		if (day === 60) return { year: 1900, month: 2, day: 29 };
	}
	const days = date1904 ? day + EPOCH_1904 : day + EPOCH + (day < 60 ? 1 : 0);
	const date = new Date(days * DAY);
	return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate() };
}

/** Serial of a calendar date; months and days outside their range carry over. */
export function dateToSerial(
	year: number,
	month: number,
	day: number,
	date1904: boolean,
): number | undefined {
	const at = new Date(0);
	at.setUTCFullYear(year, month - 1, 1);
	const first = at.getTime() / DAY;
	if (!Number.isFinite(first)) return undefined;
	let serial: number;
	if (date1904) serial = first - EPOCH_1904 + day - 1;
	else {
		const start = first - EPOCH;
		// Days count on through the false leap day.
		serial = (start < 61 ? start - 1 : start) + day - 1;
	}
	return serial < 0 || serial > lastSerial(date1904) ? undefined : serial;
}

export function daysInMonth(year: number, month: number): number {
	return new Date(Date.UTC(2000 + (year % 400), month, 0)).getUTCDate();
}
export const isLeap = (year: number): boolean =>
	(year % 4 === 0 && year % 100 !== 0) || year % 400 === 0;

export interface TimeParts {
	hours: number;
	minutes: number;
	seconds: number;
}
/** Time of day of a serial, rounded to whole seconds. */
export function serialToTime(serial: number): TimeParts {
	const total = Math.floor((serial - Math.floor(serial)) * 86400 + 0.5) % 86400;
	return {
		hours: Math.floor(total / 3600),
		minutes: Math.floor(total / 60) % 60,
		seconds: total % 60,
	};
}

const region = (): never => {
	throw new XlsUncalculated('date-text-depends-on-region');
};
const nameKey = (text: string): string => text.toLowerCase().replace(/\.$/, '');
function monthNamed(text: string, { locale, regional }: TextRules): number | undefined {
	const name = nameKey(text);
	const find = (names: readonly string[]): number => names.findIndex((month) => nameKey(month) === name);
	const at = Math.max(find(locale.months), find(locale.shortMonths));
	if (at >= 0) return at + 1;
	// Whether Excel also knows the English names there was not found out.
	if (regional && (find(ENGLISH.months) >= 0 || find(ENGLISH.shortMonths) >= 0)) return region();
	return undefined;
}
const fullYear = (text: string): number => {
	const year = Number(text);
	return text.length > 2 ? year : year < 30 ? 2000 + year : 1900 + year;
};

function parseTime(text: string): number | undefined {
	// With parts of a second, two numbers are minutes and seconds.
	const short = /^(\d{1,4}):(\d{1,4}\.\d*)$/.exec(text);
	if (short) return parseTime(`0:${short[1]}:${short[2]}`);
	const match = /^(\d{1,4})(?::(\d{1,4})(?::(\d{1,4}(?:\.\d*)?))?)?(?: ?([ap])m?)?$/i.exec(text);
	if (!match || (match[2] === undefined && !match[4])) return undefined;
	let hours = Number(match[1]);
	const minutes = Number(match[2] ?? 0);
	const seconds = Number(match[3] ?? 0);
	if (match[4]) {
		if (hours > 12) return undefined;
		hours = (hours % 12) + (match[4].toLowerCase() === 'p' ? 12 : 0);
	}
	const over = [hours > 23, minutes > 59, seconds >= 60].filter(Boolean).length;
	if (over > 1 || hours > 9999) return undefined;
	return (hours * 3600 + minutes * 60 + seconds) / 86400;
}

/** Writes the separators and the words for morning and afternoon of the regional settings as in English. */
function plainDate(source: string, { locale, regional }: TextRules): string {
	if (!regional) return source;
	let text = source;
	const { am, pm, decimalSeparator: point } = locale;
	const [date, time] = [locale.dateSeparator.trim(), locale.timeSeparator];
	for (const [word, plain] of [[am, 'AM'], [pm, 'PM']] as const)
		if (word && word !== plain && text.toLowerCase().endsWith(word.toLowerCase())) text = `${text.slice(0, -word.length).trim()} ${plain}`;
	if (text === source && am !== 'AM' && /\d ?[ap]m?$/i.test(text)) return region();
	// A number with this separator could be a date or a time.
	if (time !== ':' && /^\d{1,2}\.\d{1,2}(\.\d{1,2})?$/.test(text)) return region();
	if (date === '.') {
		const pair = date === point ? /^(\d{1,4}) ?\. ?(\d{1,2}) ?\. ?(\d{1,4})\.?(?= |$)/ : /^(\d{1,4}) ?\. ?(\d{1,2})(?: ?\. ?(\d{1,4}))?\.?(?= |$)/;
		text = text.replace(pair, (_, a: string, b: string, c?: string) => (c === undefined ? `${a}/${b}` : `${a}/${b}/${c}`));
		// "5. Januar 2020"
		text = text.replace(/^(\d{1,2})\. ?(?=\p{L})/u, '$1 ');
	}
	// Parts of a second.
	if (point === '.') return text;
	return /:\d{1,4}\.\d/.test(text) ? '' : text.replace(/(:\d{1,4})([^\d:\s])(\d+)/, (all, before: string, sign: string, after: string) => (sign === point ? `${before}.${after}` : all));
}

/** Date or time written as text. Undefined when the text is neither. */
export function parseDateText(source: string, rules: TextRules): number | undefined {
	const text = plainDate(source.trim().replace(/ +/g, ' '), rules);
	const alone = parseTime(text);
	if (alone !== undefined) return alone;
	const timed = /^(.*?)[ T](\d{1,2}(?::\d{1,2}(?::\d{1,2}(?:\.\d*)?)?)?(?: ?[ap]m?)?)$/i.exec(text);
	const time = timed ? parseTime(timed[2]!) : undefined;
	const date = parseDay(time === undefined ? text : timed![1]!.trim(), rules);
	return date === undefined ? undefined : date + (time ?? 0);
}

function parseDay(text: string, rules: TextRules): number | undefined {
	const make = (year: number, month: number, day: number): number | undefined => {
		if (month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month)) {
			if (!(year === 1900 && month === 2 && day === 29 && !rules.date1904)) return undefined;
		}
		return dateToSerial(year, month, day, rules.date1904);
	};
	const iso = /^(\d{4})([-/]) ?(\d{1,2})(?:[-/](\d{1,2}))?$/.exec(text);
	if (iso) return make(Number(iso[1]), Number(iso[3]), Number(iso[4] ?? 1));
	// "5 Jan 2020", "5-Jan-20", "5 January"
	const dayFirst = (rules.regional ? /^(\d{1,2})[ -/]?((?!\d)[\p{L}\p{M}]+\.?)(?:[ -/,]+(\d{1,2}|\d{4}))?$/iu : /^(\d{1,2})[ -/]?([a-z]{3,9})(?:[ -/,]+(\d{1,2}|\d{4}))?$/i).exec(text);
	if (dayFirst) {
		const month = monthNamed(dayFirst[2]!, rules);
		if (!month) return undefined;
		// Measured with the year first only.
		if (dayFirst[3]?.length === 1 && rules.dateOrder !== 'ymd') return region();
		return make(dayFirst[3] ? fullYear(dayFirst[3]) : rules.year(), month, Number(dayFirst[1]));
	}
	// "Jan 5, 2020", "Jan 2020", "January 5"
	const monthFirst = (rules.regional ? /^((?!\d)[\p{L}\p{M}]+\.?)[ -/]?(\d{1,2}|\d{4})(?:(?:, ?| )(\d{2}|\d{4}))?$/iu : /^([a-z]{3,9})[ -/]?(\d{1,2}|\d{4})(?:(?:, ?| )(\d{2}|\d{4}))?$/i).exec(text);
	if (monthFirst) {
		const month = monthNamed(monthFirst[1]!, rules);
		if (!month) return undefined;
		const [, , second = '', year] = monthFirst;
		// Without a comma, the order of the regional settings has to be this one.
		if (year && !text.includes(',') && rules.dateOrder === 'ymd') return undefined;
		if (year && !text.includes(',') && rules.dateOrder === 'dmy') return region();
		if (year) return second.length > 2 ? undefined : make(fullYear(year), month, Number(second));
		if (second.length === 4) return make(Number(second), month, 1);
		const day = Number(second);
		return make(rules.year(), month, day) ?? make(fullYear(second), month, 1);
	}
	const digits = /^(\d{1,4})([-/])(\d{1,2})(?:\2(\d{1,2}|\d{4}))?$/.exec(text);
	if (!digits) return undefined;
	// Only the system's regional settings say which number is the month.
	if (!rules.dateOrder) return region();
	const parts = [digits[1]!, digits[3]!, digits[4]];
	const [a, b, c] = parts as [string, string, string | undefined];
	if (rules.dateOrder === 'ymd')
		return c === undefined ? (make(rules.year(), Number(a), Number(b)) ?? make(rules.year(), Number(b), Number(a)) ?? make(fullYear(a), Number(b), 1)) : make(fullYear(a), Number(b), Number(c));
	const [month, day] = rules.dateOrder === 'mdy' ? [a, b] : [b, a];
	// A day and a month that cannot be meant in this order change places.
	if (c === undefined) return make(rules.year(), Number(month), Number(day)) ?? make(rules.year(), Number(day), Number(month));
	return make(fullYear(c), Number(month), Number(day));
}
