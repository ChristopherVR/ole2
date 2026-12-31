/**
 * Order of index entries and the letters that head them, as Word sorts them:
 * hyphens and apostrophes do not count, symbols come before digits and digits
 * before letters, and small letters come first. Letters follow the rules of
 * the index's language, which `doc-index-languages` holds as Word 16 gave them.
 *
 * @module doc-index-order
 */
import { HAN, knowsReadings, knowsStrokes, koreanReading, strokeHeading } from './doc-index-han.js';
import { COMMON_ORDER, LANGUAGE_ORDERS, LANGUAGE_TAGS } from './doc-index-languages.js';

const TAGS: ReadonlyMap<number, string> = new Map(LANGUAGE_TAGS.split(' ').map((x) => { const [id, tag] = x.split('='); return [Number(id), tag!]; }));

/** Letters without a heading of their own: those of the first code pages, which count for the letter below the accent. */
const PLAIN = 'ÁÀÂÉÈÊÍÌÎÓÒÔÚÙÛŸΆΈΉΊΌΎΏ';
const LATIN_EXTENDED = /[\u0100-\u0131\u0134-\u0137\u0139-\u0151\u0154-\u017e]/u;
/** Letters that do not come apart into a letter and an accent. */
const BASE: Readonly<Record<string, string>> = { Đ: 'D', Ł: 'L', Ħ: 'H', Ŧ: 'T', Ŀ: 'L', Ŋ: 'N', ŉ: 'n', ΐ: 'Ϊ', ΰ: 'Ϋ' };

/** What languages change in the headings: letters that stand alone, letters that do not, and other headings. */
type Headings = readonly [own?: string, not?: string, other?: Readonly<Record<string, string>>];
const HEADINGS: Readonly<Record<number, Headings>> = {
	1024: ['', 'ÆÅÇŒÖÜ'], 0x09: ['', 'ÆÅÇŒÖÜ'], 0x0c: ['', 'Œ'], 0x07: ['', 'ÄÖØÜ'], 0x13: ['', 'Ü'], 0x16: ['', 'ÄÃËÏÖÕÜ'],
	0x19: ['', 'Ё'], 0x3f: ['', 'Ё'], 0x44: ['', 'Ё'], 0x08: ['', 'ΪΫ'], 0x05: ['ĆČĐŘŠŽ'], 0x1b: ['ĆČĐŘŠŽ'], 0x24: ['ĆČĐŘŠŽ'], 1050: ['ĆČĐŠŽ'], 0x27: ['ČŠŽ'], 0x1f: ['ĞİŞ'],
	0x06: ['', '', { ĸ: 'Q' }], 0x6f: ['', '', { ĸ: 'Q' }], 0x0b: ['', '', { V: 'V,W', W: 'V,W' }], 1053: ['', '', { V: 'V,W', W: 'V,W' }], 0x15: ['*'], 0x2a: ['*'],
	0x18: ['ĂÂÎŞŢ'], 0x0e: ['ŐŰ', '', { A: 'A,Á', E: 'E,É', I: 'I,Í', O: 'O,Ó', U: 'U,Ú', Ö: 'Ö,Ő', Ő: 'Ö,Ő', Ü: 'Ü,Ű', Ű: 'Ü,Ű' }],
	0x25: ['', 'ÆÃÅÇÐËĲÏÑŒØÞÝ'],
};
/** Letters written as two or three that have a heading of their own. */
const JOINED_HEADINGS: Readonly<Record<number, readonly string[]>> = {
	0x05: ['Ch'], 0x0a: ['Ch', 'Ll'], 0x16: ['Ch', 'Ll'], 0x06: ['Aa'], 0x14: ['Aa'], 0x0e: ['Dzs', 'Cs', 'Dz', 'Gy', 'Ly', 'Ny', 'Sz', 'Ty', 'Zs'], 1050: ['Dž', 'Lj', 'Nj'], 0x1b: ['Dz', 'Dž'],
};
const JOINED_NAMES: Readonly<Record<string, string>> = { Aa: 'Å', Dž: 'Dz' };
/** Letters that a language takes for the same: the heading is the one of the first entry. */
const FINALS = 'ךכ םמ ןנ ףפ ץצ';
const ALIKE: Readonly<Record<number, string>> = { 0x18: 'ŞȘ ŢȚ', 0x80: 'هە' };
/** Letters of joined ones, for the headings of languages that take them apart. */
const FIRST: Readonly<Record<string, string>> = { Æ: 'A', Œ: 'O', Ø: 'O', Ð: 'D', Þ: 'T', Ĳ: 'I' };

/** Marks that only decide between entries that are otherwise the same. */
const IGNORED = '-\u2013\'\u2014';
const SYMBOLS = '!"#$%&()*,./?@[]^_`{|}~¡¿‘’£€+<=>±×÷§©®°·…•';
/** As many characters in the order `Intl.Collator` gives them, to stand for the symbols. */
const STAND_INS = '_,;:!¡?¿.\'‹›"«»()[]{}§¶@*/\\&#%†‡•`´^¯°©®+±÷×';
/** Three letters stand in another order than in `Intl.Collator`. */
const TAMIL: Readonly<Record<string, string>> = { ஸ: 'ஶ', ஶ: 'ஷ', ஷ: 'ஸ' };
/** Letters that sort as two. */
const EXPANDED: Readonly<Record<string, string>> = { æ: 'ae', œ: 'oe', ß: 'ss', þ: 'th', ĳ: 'ij' };
/** A letter in Hawaiian; other languages pass over it. */
const OKINA = '\u02bb';
/** Its rank as an accent, behind the hook above and before the horn. */
const ABOVE_HOOK = 15.5;
/** More than the letters of any group. */
const EXTRA = 1000;

const FULL_WIDTH = new Set([0x04, 0x11, 0x12]);
const HANGUL = /[\uac00-\ud7a3]/u;
const INITIALS = 'ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ';

/** Part of an entry: a letter with its place, or other text that is compared as a whole. */
interface Token {
	/** Scripts stand in this order. */
	readonly script: number;
	readonly place: number;
	readonly accent: number;
	readonly text?: string;
}

/** Stands for an apostrophe that does not count. */
const PASSED = '\ue000';
const THAI = 4.5;
const scriptOf = (text: string): number =>
	/^[\u3040-\u30ff]/u.test(text) ? 2 : /^[\u0590-\u08ff]/u.test(text) ? 3 : /^[\u3400-\u9fff\uf900-\ufaff\uac00-\ud7a3]/u.test(text) ? 5 : /^[\u0e00-\u0eff]/u.test(text) ? THAI : /^\p{L}/u.test(text) ? 4 : 0;

const members = (text: string): string[] => [...text.matchAll(/\((.+?)\)|./gu)].map((m) => m[1] ?? m[0]);

/** Place of every letter of a language: its group, and where it stands in it. */
function letterOrder(changes: string): Map<string, readonly [group: number, index: number]> {
	const groups = COMMON_ORDER.split(' ').map(members);
	const take = (letter: string) => { for (const g of groups) if (g.includes(letter)) g.splice(g.indexOf(letter), 1); };
	for (const [, anchor, kind, text] of changes.matchAll(/(\(.+?\)|\S)([<>])(\S+)/gu)) {
		const at = members(anchor!)[0]!, moved = members(text!);
		moved.forEach(take);
		const group = groups.findIndex((g) => g.includes(at));
		if (kind === '<') groups.splice(group + 1, 0, moved);
		else groups[group]!.splice(groups[group]!.indexOf(at) + 1, 0, ...moved);
	}
	return new Map(groups.flatMap((g, i) => g.map((letter, k) => [letter, [i, k]] as const)));
}

export interface IndexOrder {
	/** Whether the order of the entries is known: not for Chinese characters in mainland order, rare ones elsewhere, or Hangul among Chinese characters in Japanese. */
	knows(entries: readonly string[]): boolean;
	compare(a: string, b: string): number;
	/** Letter that heads an entry, or undefined when the runtime does not know its strokes or its reading. A `current` heading stays when it fits. */
	letter(entry: string, current?: string): string | undefined;
}

const known = new Map<number, IndexOrder>();

/** The order of a Windows language code, or undefined for one Word does not have or whose order is not known. */
export function indexOrder(language: number): IndexOrder | undefined {
	const tag = TAGS.get(language);
	if (tag === undefined) return undefined;
	let order = known.get(language);
	if (!order) known.set(language, (order = makeOrder(language, tag)));
	return order;
}

function makeOrder(language: number, tag: string): IndexOrder {
	const primary = language & 0x3ff, simplified = language === 2052 || language === 4100, symbols = simplified ? '符号' : '符號';
	const dotted = primary === 0x1f || primary === 0x2c;
	const places = letterOrder(LANGUAGE_ORDERS[language] ?? LANGUAGE_ORDERS[primary] ?? '');
	const joined = [...places.keys()].filter((x) => x.length > 1).sort((a, b) => b.length - a.length);
	const base = new Intl.Collator(tag, { sensitivity: 'base', ignorePunctuation: false }), full = new Intl.Collator(tag, { caseFirst: 'lower' });
	const lower = (c: string) => (c === 'ς' ? 'σ' : c === 'İ' && !dotted ? c : dotted ? c.toLocaleLowerCase('tr') : c.toLowerCase());
	// In French the last accent decides.
	const accents = (list: readonly Token[]) => (primary === 0x0c ? [...list].reverse() : list).map((t) => t.accent);
	// The Thai order puts vowels that are written first behind their consonant.
	const ordered = (text: string) => (primary === 0x1e ? text.replaceAll(/([\u0e40-\u0e44])([\u0e01-\u0e2e])/gu, '$2$1') : text);
	const capital = (c: string) => Number(isUpper(c));
	const isUpper = (c: string) => c !== '' && c !== c.toLowerCase();
	// Korean puts apostrophes before the symbols.
	const passed = primary === 0x12 ? IGNORED.replace('\'', '') : primary === 0x75 ? `${IGNORED} ` : IGNORED;
	const spelled = (text: string) => [...text].filter((c) => (!passed.includes(c) || c === '\'') && c !== '\u00ad' && !(primary === 0x80 && c === 'ئ')).map((c) => (c === '\'' && passed.includes(c) ? PASSED : c)).join('');
	const standIns = (text: string) => [...text].map((c) => { const at = SYMBOLS.indexOf(c); return at < 0 ? TAMIL[c] ?? (c === '\'' && primary === 0x12 ? '_' : c) : STAND_INS[at]!; }).join('');

	const tokens = (text: string): Token[] => {
		const out: Token[] = [];
		const add = (letter: string, accent?: number): boolean => {
			const place = places.get(letter);
			if (place) out.push({ script: scriptOf(letter) % 4 || 1, place: place[0], accent: accent ?? place[1] });
			return place !== undefined;
		};
		for (let i = 0; i < text.length;) {
			const rest = text.slice(i);
			// Hungarian writes a long joined letter with its first letter twice.
			const doubled = primary === 0x0e && lower(rest[0]!) === lower(rest[1] ?? '');
			const pair = joined.find((x) => lower(doubled ? rest.slice(1, 1 + x.length) : rest.slice(0, x.length)) === x && !(!isUpper(rest[0]!) && isUpper(rest[1]!)));
			if (pair) {
				if (doubled) add(pair);
				add(pair);
				i += pair.length + Number(doubled);
				continue;
			}
			const c = String.fromCodePoint(rest.codePointAt(0)!), small = lower(c);
			i += c.length;
			// An apostrophe does not count, but it keeps letters from being joined.
			if (c === PASSED) continue;
			if (add(small)) continue;
			const before = out.at(-1);
			if (c === OKINA && before) { out[out.length - 1] = { ...before, accent: before.accent + ABOVE_HOOK }; continue; }
			const two = EXPANDED[small];
			if (two) { add(two[0]!, EXTRA); add(two[1]!, 0); continue; }
			const [plain, ...marks] = small.normalize('NFD');
			if (marks.length && add(plain!, EXTRA + 1)) continue;
			const last = out.at(-1), script = scriptOf(c);
			// Symbols come first, then fractions, then digits.
			if (script === THAI) out.push({ script, place: /[\u0e40-\u0e44\u0ec0-\u0ec4]/u.test(c) && primary !== 0x1e ? 0 : 1, accent: 0, text: c });
			else if (script === 0 && !(last && /\p{M}/u.test(c))) out.push({ script, place: /[\u00bc-\u00be\u2150-\u215e]/u.test(c) ? 1 : /\p{N}/u.test(c) ? 2 : 0, accent: 0, text: c });
			else if (last?.text !== undefined && (last.script === script || /\p{M}/u.test(c))) out[out.length - 1] = { ...last, text: last.text + c };
			else out.push({ script, place: 0, accent: 0, text: c });
		}
		return out;
	};
	const cache = new Map<string, { tokens: Token[]; text: string }>();
	const read = (text: string) => {
		let own = cache.get(text);
		if (!own) cache.set(text, (own = { tokens: tokens(standIns(ordered(spelled(text)))), text: standIns(spelled(text).replaceAll(PASSED, '')) }));
		return own;
	};
	const ignored = (text: string) => [...text].flatMap((c, i) => (passed.includes(c) ? [(primary === 0x12 ? -1 : 1) * (1000 * (passed.indexOf(c) + 1) + i)] : []));
	const firstOf = (a: readonly number[], b: readonly number[]) => a.map((x, i) => x - (b[i] ?? 0)).find((x) => x !== 0) ?? 0;

	const [own = '', not = '', other = {}] = HEADINGS[language] ?? HEADINGS[primary] ?? [];
	const joinedHeadings = JOINED_HEADINGS[language] ?? JOINED_HEADINGS[primary] ?? [], alike = `${ALIKE[primary] ?? ''} ${FINALS}`.trim().split(' ');
	return {
		knows: (entries) => (simplified ? !entries.some((x) => HAN.test(x)) : primary === 0x04 ? entries.every(knowsStrokes) : primary !== 0x12 || entries.every(knowsReadings)) &&
			(!(primary === 0x04 || primary === 0x11) || !entries.some((x) => HANGUL.test(x)) || !entries.some((x) => HAN.test(x))),
		compare(a, b) {
			const x = read(a), y = read(b);
			for (let i = 0; i < x.tokens.length && i < y.tokens.length; i++) {
				const p = x.tokens[i]!, q = y.tokens[i]!;
				const by = p.script - q.script || p.place - q.place || (p.text !== undefined && q.text !== undefined ? base.compare(p.text, q.text) : 0);
				if (by) return by;
			}
			return x.tokens.length - y.tokens.length || firstOf(accents(x.tokens), accents(y.tokens))
				|| (dotted ? firstOf([...a].map(capital), [...b].map(capital)) : 0) || full.compare(x.text, y.text) || firstOf([...ignored(a), 0], [...ignored(b), 0]) || (a < b ? -1 : Number(a > b));
		},
		letter(entry, current) {
			const own = heading(entry);
			const same = own !== undefined && current !== undefined && (own.toLowerCase() === current.toLowerCase() || alike.some((x) => x.includes(own) && x.includes(current)));
			return same ? current : own;
		},
	};

	function heading(entry: string): string | undefined {
		const text = entry.replaceAll(/[-\u2013]/gu, ''), pair = joinedHeadings.find((x) => text.toLowerCase().startsWith(x.toLowerCase()));
		if (pair) return language === 1050 ? pair : JOINED_NAMES[pair] ?? pair;
		const letters = [...text], first = letters[0] ?? '';
		// Thai writes some vowels before the consonant they follow.
		if (primary === 0x1e && /[\u0e40-\u0e44]/u.test(first)) return letters[1] ?? first;
		if (primary === 0x04 && /[\u0590-\u06ff\u10d0-\u10ff\u3040-\u30ff]/u.test(first)) return symbols;
		if (HAN.test(first) || /[\uac00-\ud7a3]/u.test(first)) {
			if (primary === 0x11 && HAN.test(first)) return '漢字';
			if (primary === 0x04) return HAN.test(first) ? strokeHeading(first) : symbols;
			if (primary !== 0x12) return first;
			const syllable = HAN.test(first) ? koreanReading(first) : first;
			return syllable && INITIALS[Math.floor((syllable.charCodeAt(0) - 0xac00) / 588)];
		}
		if (primary === 0x11 && /[\u3041-\u30f4]/u.test(first)) {
			const small = first >= 'ァ' ? String.fromCharCode(first.charCodeAt(0) - 0x60) : first;
			return small === 'ゔ' ? small : small.normalize('NFD')[0];
		}
		const code = first.charCodeAt(0);
		if (code > 0x20 && code < 0x7f && !/[a-z]/iu.test(first) && FULL_WIDTH.has(primary) && (primary === 0x11 || /\d/u.test(first))) return String.fromCharCode(code + 0xfee0);
		if (primary === 0x04 && (first === '№' || !/[\p{L}\d]/u.test(first))) return symbols;
		const upper = /^[\u10d0-\u10ff]/u.test(first) || 'ßĸſ\u2122ŉΐΰ'.includes(first) ? first : first.toLocaleUpperCase(dotted ? 'tr' : 'en');
		const letter = upper && own.includes(upper) ? upper : BASE[upper] && !(own === '*' && LATIN_EXTENDED.test(upper)) ? BASE[upper]
			: own !== '*' && (PLAIN.includes(upper) || LATIN_EXTENDED.test(upper))  ? upper.normalize('NFD').replaceAll(/\p{M}/gu, '') : upper;
		const plain = letter && not.includes(letter) ? FIRST[letter] ?? letter.normalize('NFD').replaceAll(/\p{M}/gu, '') : letter;
		const shown = other[plain] ?? plain;
		return FULL_WIDTH.has(primary) && /^[A-Zn]$/u.test(shown) ? String.fromCharCode(shown.toUpperCase().charCodeAt(0) + 0xfee0) : shown;
	}
}

/** Windows language code of a BCP 47 tag, for the languages {@link indexOrder} knows. */
export function languageCode(tag: string): number | undefined {
	const wanted = tag.toLowerCase(), all = [...TAGS];
	const short = (t: string) => t.split('-')[0]!.toLowerCase();
	// Modern Spanish; Word keeps 1034 for the order in which ch and ll are letters.
	if (short(wanted) === 'es' && (wanted === 'es' || wanted === 'es-es')) return 3082;
	const hit = all.find(([, t]) => t.toLowerCase() === wanted) ?? (wanted.startsWith('zh') && !/tw|hk|mo|hant/u.test(wanted) ? [2052] : all.find(([, t]) => short(t) === short(wanted)));
	return hit?.[0];
}
