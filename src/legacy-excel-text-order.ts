/**
 * Order of texts in Excel: hyphens and apostrophes only decide between texts
 * that are otherwise the same, symbols come before digits and digits before
 * letters, and accents count after all letters. Case never counts.
 * The places of symbols and accents were measured in Excel 16.
 *
 * @module legacy-excel-text-order
 */

const SYMBOLS = ' \u00a0\t\u2003\u200b!"#$%&()*,./:;?@[\\]^_`{|}~¡¦¨¯´¸¿˜‘’‚“”„‹›¢£¤¥€+<=>±«»×÷§©¬®°µ¶·…†‡•‰';
/** Marks that are passed over at first. */
const PASSED = "'-\u2212\u2010\u2011\u2012\u2013\u2014\u2015\u02bc";
/** Accents in the order they count. */
const ACCENTS = '\u0301\u0300\u0307\u0302\u0308\u030c\u0306\u0304\u0303\u030a\u0328\u0327\u030b\u0335\u0309\u0323\u0326';
const EXPANDED: Readonly<Record<string, string>> = { æ: 'ae', œ: 'oe', ß: 'ss', þ: 'th', ĳ: 'ij', ﬁ: 'fi', ﬂ: 'fl', ﬀ: 'ff' };
/** Letters that do not come apart, with the letter and the place of the difference; one half stands for a form, which counts after the accents. */
const VARIANTS: Readonly<Record<string, readonly [letter: string, accent: number]>> = {
	ª: ['a', 0.5], º: ['o', 0.5], ı: ['i', 0.5], '¹': ['1', 0.5], '²': ['2', 0.5], '³': ['3', 0.5],
	ĸ: ['k', 0.5], ŀ: ['l', 3], ƒ: ['f', 14], đ: ['d', 14], ħ: ['h', 14], ł: ['l', 14], ø: ['o', 14], ð: ['d', 18],
};
/** Fractions stand between 0 and 1. */
const FRACTIONS = '¼½¾';
const DIGITS = 1000;
const LETTERS = 2000;
const ONE = DIGITS + '1'.charCodeAt(0) * 10;

const BASE = new Intl.Collator('en', { sensitivity: 'base' });
const ACCENT = new Intl.Collator('en', { sensitivity: 'accent' });

const UNSEEN = /^\p{Cf}$/u;

interface Key {
	readonly text: string;
	/** Characters that count, and the place of each, or -1 for one that only the runtime knows. */
	readonly chars: readonly string[];
	readonly places: readonly number[];
	/** Undefined when an accent is not known. */
	readonly accents: readonly number[] | undefined;
	readonly forms: readonly number[];
	readonly passed: readonly (readonly [at: number, mark: number])[];
}

/** Keys of short texts, as sorting and lookups ask for the same ones again and again. */
const KEYS = new Map<string, Key>();
const [MAX_KEYS, MAX_KEPT_LENGTH] = [8192, 128];
function keyOf(source: string): Key {
	if (source.length > MAX_KEPT_LENGTH) return makeKey(source);
	let key = KEYS.get(source);
	if (!key) {
		if (KEYS.size >= MAX_KEYS) KEYS.clear();
		key = makeKey(source);
		KEYS.set(source, key);
	}
	return key;
}
function makeKey(source: string): Key {
	const chars: string[] = [];
	const places: number[] = [];
	const accents: number[] = [];
	const forms: number[] = [];
	const passed: [number, number][] = [];
	let known = true;
	const add = (char: string, place: number, accent = 0): void => {
		chars.push(char);
		places.push(place);
		accents.push(Math.floor(accent));
		forms.push(accent % 1);
	};
	for (const char of source.replace(/[\u01c4-\u01cc\u01f1-\u01f3]/g, (c) => c.normalize('NFKD')).normalize('NFC').toLowerCase()) {
		const code = char.charCodeAt(0);
		if (code >= 97 && code <= 122) add(char, LETTERS + code);
		else if (code >= 48 && code <= 57) add(char, DIGITS + code * 10);
		else if (PASSED.includes(char)) passed.push([chars.length, PASSED.indexOf(char)]);
		else if (char !== '\u200b' && UNSEEN.test(char)) continue;
		else if (FRACTIONS.includes(char)) add(char, ONE - 3 + FRACTIONS.indexOf(char));
		else if (SYMBOLS.includes(char) || char === 'ˆ') add(char, SYMBOLS.indexOf(char === 'ˆ' ? '^' : char));
		else if (char === '™') {
			add('t', LETTERS + 116, 0.5);
			add('m', LETTERS + 109, 0.5);
		} else if (EXPANDED[char]) for (const letter of EXPANDED[char]!) add(letter, LETTERS + letter.charCodeAt(0));
		else if (VARIANTS[char]) {
			const [letter, accent] = VARIANTS[char]!;
			add(letter, letter < 'a' ? DIGITS + letter.charCodeAt(0) * 10 : LETTERS + letter.charCodeAt(0), accent);
		} else {
			const parts = char.normalize('NFD');
			const [letter, accent] = [parts.charCodeAt(0), ACCENTS.indexOf(parts[1] ?? '?')];
			if (letter >= 97 && letter <= 122 && parts.length === 2 && accent >= 0) add(parts[0]!, LETTERS + letter, accent + 1);
			else {
				known = false;
				add(char === 'ς' ? 'σ' : char, -1);
			}
		}
	}
	return { text: chars.join(''), chars, places, accents: known ? accents : undefined, forms, passed };
}

/** Order of forms that the runtime takes for the same, such as wide letters; hiragana follows katakana. */
function forms(a: string, b: string): number {
	const kana = /^[\u3041-\u3096]/;
	let i = 0;
	while (a[i] === b[i]) i++;
	const [x, y] = [a.slice(i), b.slice(i)];
	return kana.test(x) !== kana.test(y) ? (kana.test(x) ? 1 : -1) : x < y ? -1 : 1;
}
const SOFT = /^[\0-\x7f]*\u00ad+$/;
const LETTER = /^\p{L}/u;
/** Letters without accents, digits and spaces, which the runtime sorts the same. */
const PLAIN = /^[0-9A-Za-z ]*$/;

const [PASS, UNSURE] = [-1, -2];
/** First character that can join the one before it to a letter or symbol of its own. */
const JOINING = 0x300;
/** Places of the first characters on their own; `PASS` for those that are passed over at first, `UNSURE` for the rest. */
let places: Int16Array | undefined;
function placesOfChars(): Int16Array {
	return Int16Array.from({ length: 0x250 }, (_, code) => {
		const { places: found } = makeKey(String.fromCharCode(code));
		return found.length === 0 ? PASS : found.length === 1 && found[0]! >= 0 ? found[0]! : UNSURE;
	});
}
/** Order of the first characters that differ, which decides nearly always; 0 when it takes a closer look. */
function firstDifference(left: string, right: string): number {
	places ??= placesOfChars();
	for (let i = 0, j = 0; ; i++, j++) {
		let [x, y] = [PASS, PASS];
		while (i < left.length && (x = places[left.charCodeAt(i)] ?? UNSURE) === PASS) i++;
		while (j < right.length && (y = places[right.charCodeAt(j)] ?? UNSURE) === PASS) j++;
		if (x < 0 || y < 0) return 0;
		if (x !== y) return left.charCodeAt(i + 1) >= JOINING || right.charCodeAt(j + 1) >= JOINING ? 0 : x - y;
	}
}

/** Order of two texts as `<`, `=`, sorted lists and pivot tables have it. */
export function compareText(left: string, right: string): number {
	if (left === right) return 0;
	if (left === '' || right === '') return left === '' ? -1 : 1;
	const first = firstDifference(left, right);
	if (first) return first;
	if (PLAIN.test(left) && PLAIN.test(right)) return ACCENT.compare(left, right);
	const [a, b] = [keyOf(left), keyOf(right)];
	const shared = Math.min(a.places.length, b.places.length);
	for (let i = 0; i < shared; i++) {
		const [x, y] = [a.places[i]!, b.places[i]!];
		if (x < 0 || y < 0) {
			if ((x < DIGITS && x >= 0 && LETTER.test(b.chars[i]!)) || (y < DIGITS && y >= 0 && LETTER.test(a.chars[i]!))) return x < 0 ? 1 : -1;
			const rest = BASE.compare(a.chars.slice(i).join(''), b.chars.slice(i).join(''));
			if (rest) return rest;
			break;
		}
		if (x !== y) return x - y;
	}
	if (a.accents && b.accents) {
		if (a.places.length !== b.places.length) return a.places.length - b.places.length;
		for (let i = 0; i < shared; i++) if (a.accents[i] !== b.accents[i]) return a.accents[i]! - b.accents[i]!;
		for (let i = 0; i < shared; i++) if (a.forms[i] !== b.forms[i]) return a.forms[i]! - b.forms[i]!;
	} else {
		const rest = ACCENT.compare(a.text, b.text);
		if (rest) return rest;
		if (a.text !== b.text) return forms(a.text, b.text);
	}
	for (let i = 0; i < Math.max(a.passed.length, b.passed.length); i++) {
		const [x, y] = [a.passed[i], b.passed[i]];
		if (!x || !y) return x ? 1 : -1;
		// The later mark comes first.
		if (x[0] !== y[0]) return y[0] - x[0];
		if (x[1] !== y[1]) return x[1] - y[1];
	}
	// A soft hyphen counts only behind a text that is the same without it.
	const [x, y] = [left.toLowerCase(), right.toLowerCase()];
	return SOFT.test(x) && x.startsWith(y) ? 1 : SOFT.test(y) && y.startsWith(x) ? -1 : 0;
}
