/**
 * Regional settings that calculation and pivot tables depend on. Excel takes them from Windows
 * and a workbook does not say which ones its author had, so the caller names them.
 *
 * @module legacy-excel-locale
 */
import { LANGUAGES, REGIONS } from './legacy-excel-locale-data.js';
import { refuse } from './legacy-excel-stream-model.js';

/** Letters of date formats in the texts that `TEXT` reads, such as `TT.MM.JJJJ` in German. */
export interface XlsFormatLetters {
	year: string;
	month: string;
	day: string;
	hour: string;
	minute: string;
	second: string;
	/** Word for the format `General`. */
	general?: string;
}

/** Regional settings. {@link xlsLocale} gives those of a region. */
export interface XlsLocale {
	/** For example `de-DE`. */
	name: string;
	decimalSeparator: string;
	thousandsSeparator: string;
	/** Sizes of the digit groups from the right, the last one repeated. */
	digitGroups: readonly number[];
	/** Separator of a list and of columns in the text that `ARRAYTOTEXT` writes. */
	listSeparator: string;
	dateOrder: 'mdy' | 'dmy' | 'ymd';
	dateSeparator: string;
	timeSeparator: string;
	/** January first. */
	months: readonly string[];
	shortMonths: readonly string[];
	/** Sunday first. */
	days: readonly string[];
	shortDays: readonly string[];
	am: string;
	pm: string;
	currency: string;
	/** Pattern of `DOLLAR` as Windows numbers them (`LOCALE_ICURRENCY`): 0 `$1`, 1 `1$`, 2 `$ 1`, 3 `1 $`. */
	positiveCurrency: number;
	/** `LOCALE_INEGCURR`, 0 to 15: 0 is `($1)`, 1 `-$1`, 8 `-1 $`. */
	negativeCurrency: number;
	/** Windows code page of `CHAR` and `CODE`; 0 for a language that has none. */
	codePage: number;
	/** Pictures of the long date and the time, for the format codes `[$-F800]` and `[$-F400]`. */
	longDate: string;
	longTime: string;
	/** Picture of the short date, for the limits of date groups in pivot tables. */
	shortDate: string;
	/** Absent where this package does not know them; date formats given to `TEXT` are then not calculated. */
	formatLetters?: XlsFormatLetters;
}

/** A name such as `de-DE`, or settings that differ from those of `name` (default `en-US`). */
export type XlsLocaleInput = string | Partial<XlsLocale>;

export interface LanguageNames {
	months: readonly string[];
	shortMonths: readonly string[];
	days: readonly string[];
	shortDays: readonly string[];
	am: string;
	pm: string;
}

const letters = (text: string): XlsFormatLetters => {
	const [year, month, day, hour, minute, second] = [...text] as [string, string, string, string, string, string];
	return { year, month, day, hour, minute, second };
};
/** From the descriptions of the function TEXT on support.microsoft.com in these languages. */
const LETTERS: Readonly<Record<string, XlsFormatLetters>> = {
	...Object.fromEntries(['en', 'ja', 'zh', 'ko'].map((name) => [name, { ...letters('ymdhms'), general: 'General' }])),
	de: letters('jmthms'),
	fr: letters('amjhms'),
	es: letters('amdhms'),
	it: letters('amghms'),
	nl: letters('jmdums'),
	pt: letters('amdhms'),
	sv: letters('åmdhms'),
	pl: letters('rmdgms'),
	da: letters('åmdtms'),
	fi: letters('vkptms'),
	nb: letters('åmdtms'),
	cs: letters('rmdhms'),
	hu: letters('éhnópm'),
	el: letters('εμηωλδ'),
	ru: letters('гмдчмс'),
};
const WORLD = 'en-US';
const fold = (text: string): string => text.toLowerCase();

function namesOf(language: string, inDates = false): LanguageNames {
	const [months, shortMonths, days, shortDays, halves, full, short] = language.split('|').map((part) => part.split(';')) as string[][];
	return {
		months: (inDates && full) || months!,
		shortMonths: (inDates && short) || shortMonths!,
		days: days!,
		shortDays: shortDays!,
		am: halves![0]!,
		pm: halves![1]!,
	};
}

const known = new Map<string, XlsLocale>();
function region(name: string): XlsLocale | undefined {
	const row = REGIONS.find((item) => fold(item[0]) === fold(name));
	if (!row) return undefined;
	const kept = known.get(row[0]);
	if (kept) return kept;
	const own = LETTERS[row[0].slice(0, 2)];
	const locale: XlsLocale = Object.freeze({
		name: row[0],
		decimalSeparator: row[3],
		thousandsSeparator: row[4],
		digitGroups: row[16].split(',').map(Number),
		listSeparator: row[5],
		dateOrder: row[6] as XlsLocale['dateOrder'],
		dateSeparator: row[7],
		timeSeparator: row[8],
		...namesOf(LANGUAGES[row[2]]!),
		currency: row[9],
		positiveCurrency: row[10],
		negativeCurrency: row[11],
		codePage: row[12],
		longDate: row[13],
		longTime: row[14],
		shortDate: row[15],
		...(own ? { formatLetters: own } : {}),
	});
	known.set(row[0], locale);
	return locale;
}

/** The settings without an option: those of the United States, which formulas in files are written for. */
export const ENGLISH: XlsLocale = region(WORLD)!;

/** Names of the regions that this package has settings for. */
export const XLS_LOCALES: readonly string[] = Object.freeze(REGIONS.map(([name]) => name));

/**
 * The settings that Windows 11 has for a region, with changes. Refuses a region it does not know
 * and settings that cannot be right.
 */
export function xlsLocale(input: XlsLocaleInput): XlsLocale {
	const wanted: Partial<XlsLocale> = typeof input === 'string' ? { name: input } : input;
	const bad = (): never => refuse('invalid-locale');
	if (!wanted || typeof wanted !== 'object') return bad();
	const { name = WORLD, ...own } = wanted;
	const base = typeof name === 'string' ? region(name) : undefined;
	if (!base) return refuse('locale-not-supported');
	const given = Object.entries(own).filter(([, value]) => value !== undefined);
	if (!given.length) return base;
	const locale: XlsLocale = { ...base, ...(Object.fromEntries(given) as Partial<XlsLocale>) };
	const text = (value: unknown, most: number, least = 0): boolean => typeof value === 'string' && value.length >= least && value.length <= most;
	const list = (value: unknown, count: number): boolean => Array.isArray(value) && value.length === count && value.every((item) => text(item, 80, 1));
	const whole = (value: unknown, most: number): boolean => Number.isInteger(value) && (value as number) >= 0 && (value as number) <= most;
	const fine =
		text(locale.decimalSeparator, 1, 1) &&
		text(locale.thousandsSeparator, 1) &&
		locale.decimalSeparator !== locale.thousandsSeparator &&
		Array.isArray(locale.digitGroups) && locale.digitGroups.length > 0 && locale.digitGroups.every((size) => whole(size, 9)) &&
		text(locale.listSeparator, 3, 1) &&
		['mdy', 'dmy', 'ymd'].includes(locale.dateOrder) &&
		text(locale.dateSeparator, 3, 1) &&
		text(locale.timeSeparator, 3, 1) &&
		list(locale.months, 12) && list(locale.shortMonths, 12) && list(locale.days, 7) && list(locale.shortDays, 7) &&
		text(locale.am, 40) && text(locale.pm, 40) &&
		text(locale.currency, 12) &&
		whole(locale.positiveCurrency, 3) && whole(locale.negativeCurrency, 15) && whole(locale.codePage, 65535) &&
		text(locale.longDate, 80, 1) && text(locale.longTime, 80, 1) && text(locale.shortDate, 80, 1);
	if (!fine) return bad();
	const own2 = locale.formatLetters;
	if (own2 && !['year', 'month', 'day', 'hour', 'minute', 'second'].every((key) => /^\p{L}$/u.test(own2[key as keyof XlsFormatLetters] ?? ''))) return bad();
	return Object.freeze(structuredClone(locale));
}

/**
 * Names behind a code such as `[$-407]` or `[$-de-DE]`. `system` stands for the long date or the
 * time of the regional settings; undefined for a language this package has no names of.
 */
export function languageOf(code: string): LanguageNames | 'date' | 'time' | 'own' | undefined {
	const name = REGIONS.find((item) => fold(item[0]) === fold(code));
	if (name) return namesOf(LANGUAGES[name[2]]!);
	if (/^x-sysdate$/i.test(code)) return 'date';
	if (/^x-systime$/i.test(code)) return 'time';
	if (!/^[0-9a-f]{1,8}$/i.test(code)) return undefined;
	const id = parseInt(code, 16);
	// The upper bytes ask for a calendar and other digits; 1 is the usual one.
	if (id >>> 24 > 1 || ((id >>> 16) & 0xff) > 1) return undefined;
	const low = id & 0xffff;
	if (low === 0xf800) return 'date';
	if (low === 0xf400) return 'time';
	if (low < 3) return 'own';
	const dated = low >>> 8 === 0xfc;
	const find = (test: (region: number) => boolean) => REGIONS.find((item) => test(parseInt(item[1], 16)));
	const row = dated || low < 0x100 ? find((item) => (item & 0xff) === (low & 0xff)) : find((item) => item === low);
	return row && namesOf(LANGUAGES[row[2]]!, dated);
}

/** Characters of a code page for the bytes 128 to 255; undefined where a byte alone is no character. */
export function upperCharacters(codePage: number): readonly (string | undefined)[] | undefined {
	const kept = pages.get(codePage);
	if (kept) return kept;
	const single = (codePage >= 1250 && codePage <= 1258) || codePage === 874;
	if (!single) return undefined;
	const decoder = new TextDecoder(`windows-${codePage}`);
	const list = Array.from({ length: 128 }, (_, i) => {
		const char = decoder.decode(Uint8Array.of(128 + i));
		return char === '\ufffd' ? undefined : char;
	});
	pages.set(codePage, list);
	return list;
}
const pages = new Map<number, readonly (string | undefined)[]>();

/** An amount with the currency of a region. */
export function currencyText(locale: XlsLocale, digits: string, negative: boolean): string {
	const pattern = negative
		? ['($n)', '-$n', '$-n', '$n-', '(n$)', '-n$', 'n-$', 'n$-', '-n $', '-$ n', 'n $-', '$ n-', '$ -n', 'n- $', '($ n)', '(n $)'][locale.negativeCurrency]!
		: ['$n', 'n$', '$ n', 'n $'][locale.positiveCurrency]!;
	return pattern.replace(/[$n]/g, (char) => (char === '$' ? locale.currency : digits));
}
