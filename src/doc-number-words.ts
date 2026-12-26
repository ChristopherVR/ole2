/**
 * Numbers in words and ordinals, as Word writes them. Word has these forms in
 * 28 languages and uses English for the others. It joins fixed pieces: the
 * thousands, the hundreds and the last two digits, each with a form for what
 * follows. Its mistakes, such as missing or double spaces, are kept.
 *
 * @module doc-number-words
 */
import { NUMBER_WORDS } from './doc-number-word-data.js';

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen',
	'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
const ORDINALS: Readonly<Record<string, string>> = { one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' };

/** English words for 0 to 999,999. */
function cardinal(n: number): string {
	if (n < 20) return ONES[n]!;
	if (n < 100) return `${TENS[Math.floor(n / 10)]}${n % 10 ? `-${ONES[n % 10]}` : ''}`;
	const [unit, word] = n < 1000 ? [100, 'hundred'] : [1000, 'thousand'];
	return `${cardinal(Math.floor(n / unit!))} ${word}${n % unit! ? ` ${cardinal(n % unit!)}` : ''}`;
}

const ordinalText = (n: number): string => cardinal(n).replace(/[a-z]+$/u, (w) => ORDINALS[w] ?? (w.endsWith('y') ? `${w.slice(0, -1)}ieth` : `${w}th`));

const english = (n: number) => (n % 100 > 10 && n % 100 < 14 ? 'th' : ['th', 'st', 'nd', 'rd'][n % 10] ?? 'th');

/** What follows the digits, by primary language (the low ten bits of a language id); English for all others. */
const SUFFIXES: Readonly<Record<number, string | ((n: number) => string)>> = {
	0x03: (n) => ['è', 'r', 'n', 'r', 't'][n] ?? (n === 14 ? 'èh' : 'è'), // Catalan
	0x05: '.', // Czech
	0x06: (n) => ({ 1: 'ste', 2: 'nden', 3: 'dje', 4: 'rde', 5: 'te', 6: 'te', 11: 'te', 12: 'te', 30: 'te' })[n % 100] ?? (n % 100 ? 'nde' : n ? 'ende' : 'te'), // Danish
	0x07: '.', 0x08: 'ο', 0x0a: 'º', 0x0b: '.', // German, Greek, Spanish, Finnish
	0x0c: (n) => (n === 0 ? '' : n === 1 ? 'er' : 'e'), // French
	0x0e: '.', 0x10: '°', 0x13: 'e', 0x14: '.', 0x15: '.', 0x16: 'º', 0x19: '-й', // Hungarian, Italian, Dutch, Norwegian, Polish, Portuguese, Russian
	0x1a: '.', // Croatian, Serbian, Bosnian
	0x1d: (n) => ([1, 2].includes(n % 10) && ![11, 12].includes(n % 100) ? ':a' : ':e'), // Swedish
	0x1f: '.', 0x24: '.', 0x25: '.', 0x2d: '.', // Turkish, Slovenian, Estonian, Basque
};

/** `1st`, `2.` or `3º`. */
export function ordinal(n: number, language = 0x409): string {
	const suffix = SUFFIXES[language & 0x3ff] ?? english;
	return `${n}${typeof suffix === 'string' ? suffix : suffix(n)}`;
}

/** Words of two digits: 1 to 19, whole tens, and what stands before (or after) and for the last digit of others. */
interface Pairs {
	readonly ones: readonly string[];
	readonly tens: readonly string[];
	readonly stems: readonly string[];
	readonly units: readonly string[];
	/** Units of the tens in `oddTens`, which go on with eleven to nineteen. */
	readonly odd: readonly string[] | undefined;
	readonly oddTens: readonly number[];
	readonly unitFirst: boolean;
	readonly own: ReadonlyMap<number, string>;
}
/** Words for 1 to 999: two digits alone, two digits after hundreds, whole hundreds, and hundreds before more. */
interface Part { readonly alone: Pairs; readonly after: Pairs; readonly whole: readonly string[]; readonly before: readonly string[]; readonly own: ReadonlyMap<number, string> }
interface Words {
	readonly zero: string;
	readonly own: ReadonlyMap<number, string>;
	readonly alone: Part;
	/** After thousands. */
	readonly rest: Part;
	/** Whole thousands, and thousands before more. */
	readonly thousands: Part;
	readonly thousandsBefore: Part;
	/** In place of `rest` after one thousand (o) or whole hundreds of them (h). */
	readonly other: Part | undefined;
	readonly otherAfter: string | undefined;
}

/** `3~text;7~text` */
const exceptions = (list: readonly string[]) => new Map(list.map((x) => { const at = x.indexOf('~'); return [Number(x.slice(0, at)), x.slice(at + 1)] as const; }));
const lower = (s: string) => s.slice(0, 1).toLowerCase() + s.slice(1);

/** A list is `a|b|c`, or `=n;flags;before;after;exceptions` for the words of list `n` with something around them. */
function wordLists(text: string): string[][] {
	const lists: string[][] = [];
	for (const item of text.split('/')) {
		if (!item.startsWith('=')) { lists.push(item.split('|')); continue; }
		const [from = '', flags = '', before = '', after = '', ...rest] = item.slice(1).split(';');
		const own = exceptions(rest), cut = Number(/\d/u.exec(flags)?.[0] ?? 0);
		// Flags: a small first letter, without the first character, and how many less at the end.
		lists.push(lists[Number(from)]!.map((w, i) => own.get(i) ?? before + (flags.includes('l') ? lower(w) : w).slice(flags.includes('s') ? 1 : 0, cut ? -cut : undefined) + after));
	}
	return lists;
}

function readWords(language: number, kind: 2 | 3): Words {
	const data = NUMBER_WORDS[language]!;
	const lists = wordLists(data[0]);
	const pairs = data[1].split('/').map((item): Pairs => {
		const [form = '', ...rest] = item.split(';');
		const [ones, tens, stems, units, odd] = form.split('.').map((x) => lists[Number.parseInt(x, 10)]!);
		return { ones: ones!, tens: tens!, stems: stems!, units: units!, odd, oddTens: form.includes('v') ? [7, 9] : form.includes('w') ? [3, 5, 7, 9] : [], unitFirst: form.endsWith('r'), own: exceptions(rest) };
	});
	const [first = '', ...parts] = data[kind].split('/');
	const [zero = '', ...own] = first.split(';');
	const [alone, rest, thousands, thousandsBefore, other] = parts.map((x): Part => {
		const [form = '', ...more] = x.split('@')[0]!.split(';');
		const [a, b, c, d] = form.split('.').map(Number);
		return { alone: pairs[a!]!, after: pairs[b!]!, whole: lists[c!]!, before: lists[d!]!, own: exceptions(more) };
	});
	return { zero, own: exceptions(own), alone: alone!, rest: rest!, thousands: thousands!, thousandsBefore: thousandsBefore!, other, otherAfter: parts[4]?.split('@')[1] };
}

function twoDigits(n: number, p: Pairs): string {
	const ten = Math.floor(n / 10), unit = n % 10;
	if (n < 20) return p.ones[n - 1]!;
	if (!unit) return p.tens[ten - 2]!;
	const stem = p.stems[ten - 2]!, last = (p.oddTens.includes(ten) ? p.odd! : p.units)[unit - 1]!;
	return p.own.get(n) ?? (p.unitFirst ? last + stem : stem + last);
}

function threeDigits(n: number, p: Part): string {
	const hundred = Math.floor(n / 100), rest = n % 100;
	if (!hundred) return twoDigits(n, p.alone);
	return p.own.get(n) ?? (rest ? p.before[hundred - 1]! + twoDigits(rest, p.after) : p.whole[hundred - 1]!);
}

const known = new Map<string, Words>();
const CYRILLIC = 0x41a;

/** Key of the words of a language id; undefined for English. */
function wordsOf(language: number): number | undefined {
	const primary = language & 0x3ff, sub = language >>> 10;
	// Croatian, Bosnian and Serbian share a primary language; the others follow it in all countries.
	if (primary === 0x1a) return [3, 7, 10, 12].includes(sub) ? CYRILLIC : sub > 12 ? undefined : primary;
	return NUMBER_WORDS[primary] ? primary : undefined;
}

/** A number from 0 to 999,999 in words: `twenty-one`, or `twenty-first` as an ordinal. */
export function numberWords(n: number, asOrdinal: boolean, language = 0x409): string {
	const own = wordsOf(language);
	if (own === undefined) return asOrdinal ? ordinalText(n) : cardinal(n);
	const key = `${own} ${asOrdinal}`;
	let words = known.get(key);
	if (!words) known.set(key, (words = readWords(own, asOrdinal ? 3 : 2)));
	if (!n) return words.zero;
	const thousand = Math.floor(n / 1000), rest = n % 1000;
	if (!thousand) return threeDigits(rest, words.alone);
	if (!rest) return threeDigits(thousand, words.thousands);
	const other = words.otherAfter === 'o' ? thousand === 1 : words.otherAfter === 'h' && thousand % 100 === 0;
	return words.own.get(n) ?? threeDigits(thousand, words.thousandsBefore) + threeDigits(rest, other ? words.other! : words.rest);
}

/** What joins the units and the hundredths of an amount, by primary language, where it is not `and`. */
const AND: Readonly<Record<number, string>> = {
	0x03: 'con', 0x05: 'a', 0x06: 'og', 0x07: 'und', 0x08: 'και', 0x0a: 'con', 0x0b: 'ja', 0x0c: 'et', 0x0e: 'és', 0x10: 'e', 0x13: 'en', 0x14: '', 0x15: 'i', 0x18: 'şi', 0x19: 'и', 0x1a: 'i',
	0x1b: '', 0x1d: '', 0x1f: 've', 0x24: '', 0x2d: 'koma',
};

/** `two and 50/100`; undefined in Portuguese, where Word 16 itself stops working. */
export function amountWords(whole: number, hundredths: number, language = 0x409): string | undefined {
	const primary = language & 0x3ff;
	if (primary === 0x16) return undefined;
	const and = wordsOf(language) === undefined ? 'and' : AND[primary] ?? 'and';
	const digits = String(hundredths).padStart(2, '0');
	const part = primary === 0x14 || primary === 0x1d ? `${digits}/00` : primary === 0x0c && !hundredths ? '00/' : primary === 0x13 && !hundredths ? 'NO/100' : `${digits}/100`;
	return `${numberWords(whole, false, language)} ${and}${and && ' '}${part}`;
}
