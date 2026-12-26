/**
 * Numbers in words and ordinals, as Word writes them. Word has these forms in
 * many languages and uses English for the others; the words of languages other
 * than English are not known here.
 *
 * @module doc-number-words
 */

const ONES = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen',
	'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen'];
const TENS = ['', '', 'twenty', 'thirty', 'forty', 'fifty', 'sixty', 'seventy', 'eighty', 'ninety'];
const ORDINALS: Readonly<Record<string, string>> = { one: 'first', two: 'second', three: 'third', five: 'fifth', eight: 'eighth', nine: 'ninth', twelve: 'twelfth' };

/** English words for 0 to 999,999. */
export function cardinal(n: number): string {
	if (n < 20) return ONES[n]!;
	if (n < 100) return `${TENS[Math.floor(n / 10)]}${n % 10 ? `-${ONES[n % 10]}` : ''}`;
	const [unit, word] = n < 1000 ? [100, 'hundred'] : [1000, 'thousand'];
	return `${cardinal(Math.floor(n / unit!))} ${word}${n % unit! ? ` ${cardinal(n % unit!)}` : ''}`;
}

export const ordinalText = (n: number): string => cardinal(n).replace(/[a-z]+$/u, (w) => ORDINALS[w] ?? (w.endsWith('y') ? `${w.slice(0, -1)}ieth` : `${w}th`));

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

/** Primary languages with words of their own in Word. */
const OWN_WORDS = new Set([0x02, 0x03, 0x05, 0x06, 0x07, 0x08, 0x0a, 0x0b, 0x0c, 0x0e, 0x10, 0x13, 0x14, 0x15, 0x16, 0x18, 0x19, 0x1a, 0x1b, 0x1d, 0x1f, 0x22, 0x24, 0x25, 0x26, 0x27, 0x2d]);

/** Whether Word writes numbers in English words under a language. */
export const hasEnglishWords = (language: number): boolean => !OWN_WORDS.has(language & 0x3ff);
