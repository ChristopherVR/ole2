/** Dates of ShapeSheet formulas: days since 30 December 1899, with the time as a fraction. */
import { asianDateField } from './vsd-formula-calendar.js';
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

/** Seconds since midnight of a date. */
const secondsOf = (value: number): number => Math.round((value - Math.floor(value)) * 86_400);

/** A time that rounds up to midnight is hour 24 of the same day, as in Visio. */
export function datePartsOf(value: number): VsdDateParts {
	const date = new Date(EPOCH + Math.floor(value) * DAY);
	const seconds = secondsOf(value);
	const year = date.getUTCFullYear();
	const month = date.getUTCMonth() + 1;
	const day = date.getUTCDate();
	return {
		year,
		month,
		day,
		hour: Math.floor(seconds / 3600),
		minute: Math.floor(seconds / 60) % 60,
		second: seconds % 60,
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
	const day = Math.floor(value);
	// Visio takes less than a second after midnight for no time at all.
	const exact = (value - day) * 86_400 < 1;
	const date = day || exact ? formatDate(value, literal(long ? locale.longDate : locale.shortDate), locale) : '';
	const clock = !exact || !day ? formatDate(value, literal(locale.time), locale) : '';
	if (date === undefined || clock === undefined) return undefined;
	return date && clock ? `${date} ${clock}` : date || clock;
}

/** Formats of the system in double braces know the fields of Windows only. */
const PLAIN_FIELDS = new Set(['yyyy', 'yy', 'y', 'MMMM', 'MMM', 'MM', 'M', 'dddd', 'ddd', 'dd', 'd', 'HH', 'H', 'hh', 'h', 'mm', 'm', 'ss', 's', 'tt', 't']);
/** How many of a letter make its longest field. A longer row of them is several fields. */
const LONGEST: Readonly<Record<string, number>> = {
	...{ t: 2, T: 1, h: 2, H: 2, m: 2, s: 2, M: 4, d: 6, D: 1, w: 2, c: 1, C: 1 },
	...{ y: 4, Y: 4, g: 3, e: 2, E: 2, n: 2, N: 2, S: 1 },
};

/** How many of the units of `[w]`, `[d]`, `[h]`, `[m]` and `[s]` make a week, from the largest on. */
const ELAPSED = { w: 1, d: 7, h: 168, m: 10_080, s: 604_800 } as const;
type VsdElapsedUnit = keyof typeof ELAPSED;
const ELAPSED_FIELD = /^\[(hh?|HH?|mm?|ss?|dd?|DD?|ww?|WW?)\]/;
const MOST_ELAPSED = 0x7fff_ffff;
/** Part of a day that still counts as a whole unit. */
const NEARLY = 1e-11;

/** `[h]` or `[hh]`: all hours, or where the picture has a larger unit such as `[d]` too, those beyond it. */
function elapsed(value: number, field: string, units: readonly VsdElapsedUnit[]): string {
	const unit = field[0]!.toLowerCase() as VsdElapsedUnit;
	const larger = units.filter((item) => ELAPSED[item] < ELAPSED[unit]).sort((a, b) => ELAPSED[b] - ELAPSED[a])[0];
	const count = Math.floor(((value + NEARLY) * ELAPSED[unit]) / 7);
	if (larger) return pad(count % (ELAPSED[unit] / ELAPSED[larger]), field.length);
	// Visio counts in 32 bits.
	return count > MOST_ELAPSED ? `${-MOST_ELAPSED - 1}` : pad(count, field.length);
}

/** Units of a picture that count a length of time. */
const elapsedUnits = (picture: string): VsdElapsedUnit[] =>
	[...picture.replace(/"[^"]*"|'[^']*'|\\./g, '').matchAll(new RegExp(ELAPSED_FIELD.source.slice(1), 'g'))].map(
		([, field]) => field![0]!.toLowerCase() as VsdElapsedUnit,
	);

/** Write a date or a length of time with a picture such as `dddd, MMMM d, yyyy` or `[h]:mm`; undefined for an
 * unknown picture. */
export function formatDate(value: number, picture: string, locale?: VsdFormulaLocale): string | undefined {
	const parts = datePartsOf(value);
	const braces = /^\{\{(.*)\}\}$/.exec(picture)?.[1];
	const hour = parts.hour % 12 || 12;
	const year = (): string => pad(parts.year, 4);
	const short = (): string => pad(parts.year % 100);
	const weekday = WEEKDAYS[parts.weekday % 7]!;
	const system = (write: (settings: VsdFormulaLocale) => string | undefined) => (): string | undefined => locale && write(locale);
	const known: Readonly<Record<string, () => string | undefined>> = {
		...{ yyyy: year, yyy: year, yy: short },
		// Double braces leave the zero out of a short year, which Visio does not do.
		y: () => (braces === undefined ? short() : parts.year % 100 < 10 ? undefined : `${parts.year % 100}`),
		// Eras of Asian calendars show the plain year in other languages.
		...{ g: year, gg: year, ggg: year, e: year, ee: year, n: year, nn: year },
		MMMM: () => MONTHS[parts.month - 1]!,
		MMM: () => MONTHS[parts.month - 1]!.slice(0, 3),
		MM: () => pad(parts.month),
		M: () => `${parts.month}`,
		dddd: () => weekday,
		ddd: () => weekday.slice(0, 3),
		dd: () => pad(parts.day),
		d: () => `${parts.day}`,
		ww: () => weekday,
		w: () => weekday.slice(0, 3),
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
		D: () => '',
		// No fields, but they count as such.
		S: () => 'S',
		// Formats of the system.
		ddddd: system((settings) => formatDate(value, literal(settings.shortDate), settings)),
		dddddd: system((settings) => formatDate(value, literal(settings.longDate), settings)),
		T: system((settings) => formatDate(value, literal(settings.time), settings)),
		c: system((settings) => systemDate(value, settings)),
		C: system((settings) => systemDate(value, settings, true)),
	};
	let output = '';
	// What stays of a picture without a field.
	let kept = '';
	let fields = 0;
	let rest = braces ?? picture;
	const units = elapsedUnits(picture);
	// Outside of double braces a semicolon ends the picture; pictures of numbers and texts are others.
	if (braces === undefined && /[@#0]/.test(rest.replace(/"[^"]*"|'[^']*'|\\./g, ''))) return undefined;
	while (rest) {
		const quoted = /^"([^"]*)"|^'([^']*)'/.exec(rest);
		const whole = braces === undefined ? ELAPSED_FIELD.exec(rest) : undefined;
		const row = /^([A-Za-z])\1*/.exec(rest)?.[0] ?? '';
		let length = quoted?.[0].length ?? 1;
		if (quoted) {
			output += quoted[1] ?? quoted[2];
			kept += quoted[1] ?? quoted[2];
		} else if (whole) {
			output += elapsed(value, whole[1]!, units);
			({ length } = whole[0]);
			fields++;
		} else if (braces !== undefined && row) {
			const text = PLAIN_FIELDS.has(row) ? known[row]!() : undefined;
			if (text === undefined) return undefined;
			output += text;
			({ length } = row);
			fields++;
		} else if (row && Object.hasOwn(LONGEST, row[0]!)) {
			length = Math.min(row.length, LONGEST[row[0]!]!);
			const field = row.slice(0, length);
			const calendar = asianDateField(field, rest.slice(length), parts, () => known[field]?.());
			if (calendar) {
				output += calendar.text;
				fields++;
				rest = rest.slice(length + 2);
				continue;
			}
			const text = known[field] ? known[field]() : known[field.toLowerCase()]?.();
			if (text === undefined) return undefined;
			output += text;
			fields++;
		} else if (braces !== undefined) {
			if (!/^[/:,.\- ]/.test(rest)) return undefined;
			output += rest[0];
		} else if (rest[0] === ';') break;
		else if (rest[0] === '\\') {
			output += rest[1] ?? '';
			kept += rest[1] ?? '';
			length = 2;
		} else if (rest[0] === '/') {
			// This is the separator of the system.
			if (!locale) return undefined;
			output += locale.dateSeparator ?? '/';
		} else if (/^["'{}]{2}/.test(rest)) return undefined;
		else {
			output += rest[0];
			if (rest[0] === ' ') kept += ' ';
		}
		rest = rest.slice(length);
	}
	if (!fields && /[^\x20-\x7e]/.test(picture)) return undefined;
	return fields || braces !== undefined ? output : kept;
}
