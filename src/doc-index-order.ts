/**
 * Order of index entries and the letters that head them, as Word sorts them:
 * hyphens and apostrophes do not count, symbols come before digits and digits
 * before letters, and small letters come first. Letters follow the rules of
 * the index's language. The order of the symbols, the accents and the heading
 * letters were taken from indexes that Word 16 made in 35 languages.
 *
 * @module doc-index-order
 */

/** Languages whose heading letters are known: BCP 47 tag, letters with a heading of their own beside the common ones, common ones without, and shared headings. */
type Language = readonly [tag: string, own?: string, not?: string, shared?: readonly string[]];
const USUAL = 'ÅÆÇÖÜŒ';
const LANGUAGES: Readonly<Record<number, Language>> = {
	1033: ['en-US'], 2057: ['en-GB'], 1031: ['de', 'ÅÆÇŒ', 'ÄØ'], 1036: ['fr', 'ÅÆÇÖÜ'], 1034: ['es-u-co-trad', USUAL], 3082: ['es', USUAL], 1040: ['it', USUAL],
	1043: ['nl', 'ÅÆÇÖŒ'], 2070: ['pt', 'ÅÆÇŒ', 'ÃÄËÏÕ'], 1053: ['sv', USUAL, '', ['V,W']], 1030: ['da', USUAL], 1044: ['nb', USUAL], 2068: ['nn', USUAL], 1035: ['fi', USUAL, '', ['V,W']],
	1029: ['cs', `${USUAL}ĆČĐŘŠŽ`], 1060: ['sl', `${USUAL}ĆČĐŘŠŽ`], 1051: ['sk', `${USUAL}ĆČĐŘŠŽ`], 1050: ['hr', `${USUAL}ĆČĐŠŽ`], 1063: ['lt', `${USUAL}ČŠŽ`],
	1038: ['hu', 'ÅÆÇŒÖŐÜŰ', '', ['A,Á', 'E,É', 'I,Í', 'O,Ó', 'U,Ú', 'Ö,Ő', 'Ü,Ű']], 1048: ['ro', `${USUAL}ĂÂÎŞŢ`, '', ['Ş=Ș', 'Ț=Ţ']], 1061: ['et', 'ÖÜ', 'ÃËÏÐÑØÝÞĲ'],
	1045: ['pl', '*'], 1066: ['vi', '*'], 1055: ['tr', `${USUAL}ĞİŞ`], 1049: ['ru', USUAL, 'Ё'], 1058: ['uk', USUAL], 1026: ['bg', USUAL], 1032: ['el', USUAL, 'ΪΫ'], 1039: ['is', USUAL], 1069: ['eu', USUAL], 1027: ['ca', USUAL], 1052: ['sq', USUAL],
};
const COMMON = 'ÃÄËÏÐÑÕØÝÞßĲĸſƠƯȘȚΪΫЀЁЃЇЌЍЎЙ';
/** Letters Word sorts with the letter they look like, unless they stand alone in the language. */
const LIKE: Readonly<Record<string, string>> = { đ: 'd', Đ: 'D', ł: 'l', Ł: 'L', ħ: 'h', Ħ: 'H', ŀ: 'l', Ŀ: 'L', ı: 'i', ø: 'o', Ø: 'O', þ: 'th', Þ: 'Th', æ: 'ae', Æ: 'Ae', œ: 'oe', Œ: 'Oe' };
/** Languages that sort {@link LIKE} letters as letters of their own. */
const DISTINCT: Readonly<Record<string, string>> = { hr: 'đĐ', pl: 'łŁ', tr: 'ı', vi: 'đĐ', da: 'øØæÆ', nb: 'øØæÆ', nn: 'øØæÆ', sv: 'øØ', fi: 'øØ', is: 'øØþÞæÆ' };
/** Letters that do not come apart into a letter and an accent. */
const BASE: Readonly<Record<string, string>> = { Æ: 'A', Œ: 'O', Đ: 'D', Ł: 'L', Ħ: 'H', Ŧ: 'T', Ŀ: 'L', ŉ: 'N', Ŋ: 'N', Ø: 'O', Ð: 'D', Þ: 'T', Ĳ: 'I' };

/** Marks that only decide between entries that are otherwise the same. */
const IGNORED = '-\u2013\'\u2014';
const SYMBOLS = '!"#$%&()*,./?@[]^_`{|}~¡¿‘’£€+<=>±×÷§©®°·…•';
/** As many characters in the order `Intl.Collator` gives them, to stand for the symbols. */
const STAND_INS = '_,;:!¡?¿.\'‹›"«»()[]{}§¶@*/\\&#%†‡•`´^¯°©®+±÷×';
const ACCENTS = '\u0301\u0300\u0307\u0302\u0308\u030c\u0306\u0304\u0303\u030a\u0328\u0327\u030b\u0326';

const stripped = (text: string, distinct = '') => [...text].filter((c) => !IGNORED.includes(c) && c !== '\u00ad').map((c) => {
	const at = SYMBOLS.indexOf(c);
	return at >= 0 ? STAND_INS[at]! : distinct.includes(c) ? c : LIKE[c] ?? c;
}).join('');
const accents = (text: string) => [...[...text].filter((c) => !IGNORED.includes(c)).join('').normalize('NFD').matchAll(/(?!\p{M})[^]|\p{M}/gu)].reduce<number[]>((out, [c]) => {
	const at = ACCENTS.indexOf(c);
	if (/\p{M}/u.test(c)) out[out.length - 1] = at + 1 || ACCENTS.length + 1;
	else out.push(LIKE[c] ? ACCENTS.length + 2 : 0);
	return out;
}, []);
const firstOf = (a: readonly number[], b: readonly number[]) => a.map((x, i) => x - (b[i] ?? 0)).find((x) => x !== 0) ?? 0;

/** Word sorts the Japanese syllables before Hebrew and what follows it. */
const firstScript = (text: string) => (/^[\u0590-\u0dff]/u.test(text) ? 1 : /^[\u3400-\u9fff\uf900-\ufaff\uac00-\ud7a3]/u.test(text) ? 2 : 0);

export interface IndexOrder {
	compare(a: string, b: string): number;
	/** Letter that heads an entry. */
	letter(entry: string): string;
}

/** The language with a Windows language code, or undefined when its headings are not known. */
export function indexOrder(language: number): IndexOrder | undefined {
	const known = LANGUAGES[language];
	if (!known) return undefined;
	const [tag, own = '', not = '', shared = []] = known;
	const distinct = DISTINCT[tag];
	const base = new Intl.Collator(tag, { sensitivity: 'base' }), full = new Intl.Collator(tag, { caseFirst: 'lower' });
	const ignored = (text: string) => [...text].flatMap((c, i) => (IGNORED.includes(c) ? [1000 * (IGNORED.indexOf(c) + 1) + i] : []));
	return {
		compare(a, b) {
			const x = stripped(a, distinct), y = stripped(b, distinct);
			return firstScript(x) - firstScript(y) || base.compare(x, y) || firstOf(accents(a), accents(b)) || full.compare(x, y) || firstOf([...ignored(a), 0], [...ignored(b), 0]) || (a < b ? -1 : Number(a > b));
		},
		letter(entry) {
			const first = [...entry].find((c) => c !== '-' && c !== '\u2013') ?? '';
			const c = first === 'ß' || first === 'ŉ' || first === 'ĸ' || first === 'ſ' ? first : first === '\u2122' ? first : first.toLocaleUpperCase(tag);
			const alone = own === '*' ? c !== c.normalize('NFD') || Boolean(BASE[c]) || COMMON.includes(c) : own.includes(c) || (COMMON.includes(c) && !not.includes(c));
			const letter = alone ? c : BASE[c] ?? (/^[\u00c0-\u024f\u0370-\u04ff]/u.test(c) ? c.normalize('NFD').replaceAll(/\p{M}/gu, '') : c);
			const replaced = shared.find((s) => s[1] === '=' && s[0] === letter)?.[2];
			return replaced ?? shared.find((s) => s.includes(',') && s.split(',').includes(letter)) ?? letter;
		},
	};
}

/** Windows language code of a BCP 47 tag, for the languages {@link indexOrder} knows. */
export function languageCode(tag: string): number | undefined {
	const wanted = tag.toLowerCase();
	const all = Object.entries(LANGUAGES), short = (t: string) => t.split('-')[0]!.toLowerCase();
	const hit = all.find(([, [t]]) => t.toLowerCase() === wanted) ?? all.find(([, [t]]) => short(t) === short(wanted) && !t.includes('-u-'));
	return hit && Number(hit[0]);
}
