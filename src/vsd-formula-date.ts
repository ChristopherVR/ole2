/** Dates of ShapeSheet formulas: days since 30 December 1899, with the time as a fraction. */
import type { VsdFormulaLocale } from './vsd-formula-settings.js';

const DAY = 86_400_000;
const EPOCH = Date.UTC(1899, 11, 30);
const MONTHS = [
	'January',
	'February',
	'March',
	'April',
	'May',
	'June',
	'July',
	'August',
	'September',
	'October',
	'November',
	'December',
] as const;
const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'] as const;

export interface VsdDateParts {
	readonly year: number;
	readonly month: number;
	readonly day: number;
	readonly hour: number;
	readonly minute: number;
	readonly second: number;
	/** 1 is Monday. */
	readonly weekday: number;
	readonly dayOfYear: number;
}

/** Day number of a date; months and days outside their range carry over. */
export function dayNumber(year: number, month: number, day: number): number {
	const date = new Date(0);
	date.setUTCFullYear(year, month - 1, day);
	return Math.round((date.getTime() - EPOCH) / DAY);
}

export function datePartsOf(value: number): VsdDateParts {
	const seconds = Math.round(value * 86_400);
	const date = new Date(EPOCH + seconds * 1000);
	const year = date.getUTCFullYear();
	const month = date.getUTCMonth() + 1;
	const day = date.getUTCDate();
	return {
		year,
		month,
		day,
		hour: date.getUTCHours(),
		minute: date.getUTCMinutes(),
		second: date.getUTCSeconds(),
		weekday: date.getUTCDay() || 7,
		dayOfYear: dayNumber(year, month, day) - dayNumber(year, 1, 1) + 1,
	};
}

/** Two-digit years up to 29 belong to this century. */
export const fullYear = (year: number): number =>
	year < 0 || year > 99 ? year : year + (year < 30 ? 2000 : 1900);

function time(text: string): number | undefined {
	const match = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*(am|pm)?$/i.exec(text);
	if (!match) return undefined;
	const half = match[4]?.toLowerCase();
	let hour = Number(match[1]);
	const minute = Number(match[2]);
	const second = Number(match[3] ?? 0);
	if (half) {
		if (hour < 1 || hour > 12) return undefined;
		hour = (hour % 12) + (half === 'pm' ? 12 : 0);
	}
	if (hour > 23 || minute > 59 || second > 59) return undefined;
	return (hour * 3600 + minute * 60 + second) / 86_400;
}

/** A date or time in the forms of US English; undefined when it is neither, and `'unsupported'`
 * for a form that depends on today's date or on how the computer is set up. */
export function parseDateText(text: string): number | 'unsupported' | undefined {
	const clean = text.trim();
	const only = time(clean);
	if (only !== undefined) return only;
	const named = (name: string): number =>
		name.length < 3 ? 0 : MONTHS.findIndex((month) => month.toLowerCase().startsWith(name.toLowerCase())) + 1;
	let rest = '';
	let year = 0;
	let month = 0;
	let day = 1;
	let match = /^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ]+(.*))?$/.exec(clean);
	if (match) {
		[year, month, day] = [Number(match[1]), Number(match[2]), Number(match[3])];
		rest = match[4] ?? '';
	} else if ((match = /^(\d{1,2})[/.](\d{1,2})[/.](\d{2}|\d{4})(?:\s+(.*))?$/.exec(clean))) {
		[month, day, year] = [Number(match[1]), Number(match[2]), fullYear(Number(match[3]))];
		// A first number that is no month is the day.
		if (month > 12) [month, day] = [day, month];
		rest = match[4] ?? '';
	} else if ((match = /^(\d{1,2})\s+([a-z]+)\.?,?\s+(\d{4})(?:\s+(.*))?$/i.exec(clean))) {
		[day, month, year] = [Number(match[1]), named(match[2]!), Number(match[3])];
		rest = match[4] ?? '';
	} else if ((match = /^([a-z]+)\.?\s+(\d{1,2}),?\s+(\d{4})(?:\s+(.*))?$/i.exec(clean))) {
		[month, day, year] = [named(match[1]!), Number(match[2]), Number(match[3])];
		rest = match[4] ?? '';
	} else if ((match = /^([a-z]+)\s+(\d{4})$/i.exec(clean))) {
		[month, year] = [named(match[1]!), Number(match[2])];
	} else return /\d/.test(clean) && /[/:.-]|\s/.test(clean) ? 'unsupported' : undefined;
	const hours = rest ? time(rest) : 0;
	if (hours === undefined || month < 1 || month > 12 || day < 1) return undefined;
	if (dayNumber(year, month, day) !== dayNumber(year, month + 1, 0) && day > 28) {
		if (day > new Date(Date.UTC(year, month, 0)).getUTCDate()) return undefined;
	}
	return dayNumber(year, month, day) + hours;
}

const pad = (value: number, length = 2): string => `${value}`.padStart(length, '0');

/** The formats of the system name their own separators. */
const literal = (picture: string): string => (picture.includes('/') ? `{{${picture}}}` : picture);

/** A date as the system writes it. A whole number is a date only, and a fraction a time only. */
export function systemDate(value: number, locale: VsdFormulaLocale, long = false): string | undefined {
	const [day, time] = [Math.floor(value), value - Math.floor(value)];
	// Times that round up to midnight come out wrong in Visio.
	if (Math.round(time * 86_400) === 86_400) return undefined;
	const date = day || !time ? formatDate(value, literal(long ? locale.longDate : locale.shortDate), locale) : '';
	const clock = time || !day ? formatDate(value, literal(locale.time), locale) : '';
	if (date === undefined || clock === undefined) return undefined;
	return date && clock ? `${date} ${clock}` : date || clock;
}

/** Write a date with a picture such as `dddd, MMMM d, yyyy`; undefined for an unknown picture. */
export function formatDate(value: number, picture: string, locale?: VsdFormulaLocale): string | undefined {
	const parts = datePartsOf(value);
	const inner = /^\{\{(.*)\}\}$/.exec(picture)?.[1] ?? picture;
	const hour = parts.hour % 12 || 12;
	let output = '';
	let rest = inner;
	const known: Readonly<Record<string, () => string | undefined>> = {
		yyyy: () => pad(parts.year, 4),
		yy: () => pad(parts.year % 100),
		y: () => (parts.year % 100 < 10 ? undefined : `${parts.year % 100}`),
		MMMM: () => MONTHS[parts.month - 1]!,
		MMM: () => MONTHS[parts.month - 1]!.slice(0, 3),
		MM: () => pad(parts.month),
		M: () => `${parts.month}`,
		dddd: () => WEEKDAYS[parts.weekday % 7]!,
		ddd: () => WEEKDAYS[parts.weekday % 7]!.slice(0, 3),
		dd: () => pad(parts.day),
		d: () => `${parts.day}`,
		HH: () => pad(parts.hour),
		H: () => `${parts.hour}`,
		hh: () => pad(hour),
		h: () => `${hour}`,
		mm: () => pad(parts.minute),
		m: () => `${parts.minute}`,
		ss: () => pad(parts.second),
		s: () => `${parts.second}`,
		tt: () => (parts.hour < 12 ? 'AM' : 'PM'),
		t: () => (parts.hour < 12 ? 'A' : 'P'),
	};
	/** Pictures that stand for a format of the system. */
	const system: Readonly<Record<string, () => string | undefined>> = locale && inner === picture ? {
		ddddd: () => formatDate(value, literal(locale.shortDate), locale),
		dddddd: () => formatDate(value, literal(locale.longDate), locale),
		T: () => formatDate(value, literal(locale.time), locale),
		c: () => systemDate(value, locale),
		C: () => systemDate(value, locale, true),
	} : {};
	while (rest) {
		const quoted = /^"([^"]*)"|^'([^']*)'/.exec(rest);
		const field = /^([A-Za-z])\1*/.exec(rest)?.[0];
		if (quoted) output += quoted[1] ?? quoted[2];
		else if (field) {
			const write = Object.hasOwn(known, field) ? known[field] : Object.hasOwn(system, field) ? system[field] : undefined;
			const text = write?.();
			if (text === undefined) return undefined;
			output += text;
		} else if (rest[0] === '/' && inner === picture) {
			// Outside of double braces this is the separator of the system.
			if (!locale) return undefined;
			output += locale.dateSeparator ?? '/';
		} else if (/^[/:,.\- ]/.test(rest)) output += rest[0];
		else return undefined;
		rest = rest.slice((quoted?.[0] ?? field ?? rest[0]!).length);
	}
	return output;
}

/** Write a length of time with a picture such as `[h]:mm`. */
export function formatDuration(value: number, picture: string): string | undefined {
	const match = /^\[([hms])\](?::(mm|ss)(?::(ss))?)?$/.exec(picture);
	if (!match || value < 0) return undefined;
	const seconds = Math.round(value * 86_400);
	const order = ['h', 'm', 's'];
	const first = order.indexOf(match[1]!);
	const size = [3600, 60, 1][first]!;
	const fields = [match[2], match[3]].filter((item) => item !== undefined);
	if (fields.some((item, i) => item[0] !== order[first + 1 + i])) return undefined;
	const rest = fields.map((_, i) => {
		const unit = [3600, 60, 1][first + 1 + i]!;
		return pad(Math.floor(seconds / unit) % 60);
	});
	return [`${Math.floor(seconds / size)}`, ...rest].join(':');
}
