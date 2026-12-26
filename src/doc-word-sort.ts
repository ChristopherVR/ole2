/**
 * The order in which Word keeps the names and values of smart tags. Word looks
 * them up in that order, without regard to case, and drops all smart tags of a
 * document when a string is out of place. It is the "word sort" of Windows:
 * letters first by themselves, then by their accents, and last by hyphens and
 * apostrophes. Compared with Windows for the characters below only.
 *
 * @module doc-word-sort
 */

/** Characters in their order; those in one group differ like accents. */
const BASE = [
	...' !"#$%&()*,./:;?@[\\]^_`{|}~¡¿‘’“”£€+<=>±«»§©°¶…•', '0', '1', '2', '3', '4', '5', '6', '7', '8', '9', ...'abcdefghijklmnopqrstuvwxyz',
	...'αβγδεζηθικλμνξοπρστυφχψω', ...'абвгдежзиклмнопрстуфхцчшщъыьэюя',
];
const RANK = new Map(BASE.map((c, i) => [c, i + 1]));
/** Combining marks in the order of their accents. */
const ACCENTS = '\u0301\u0300\u0307\u0302\u0308\u030c\u0306\u0304\u0303\u030a\u0328\u0327\u030b';
/** Letters that sort as others; the digit is an accent after all marks. */
const LIKE: Readonly<Record<string, string>> = { ß: 'ss', æ: 'ae', œ: 'oe', ø: 'o1', đ: 'd1', ł: 'l1', ħ: 'h1', ς: 'σ' };
const LIGHT = "'-–—";

interface Key { base: number[]; accents: number[]; light: number[] }

/** The parts of a string to compare, or undefined with a character whose place is not known. */
function key(text: string): Key | undefined {
	const out: Key = { base: [], accents: [], light: [] };
	for (const c of text.normalize('NFC').toLowerCase()) {
		const light = LIGHT.indexOf(c);
		if (light >= 0) {
			// The later a hyphen, the earlier the string.
			out.light.push(-out.base.length, light);
			continue;
		}
		const like = LIKE[c];
		for (const x of like?.endsWith('1') ? [like] : like ?? c.normalize('NFD')) {
			const accent = ACCENTS.indexOf(x);
			if (accent >= 0) {
				if (!out.accents.length || out.accents.at(-1) !== 0) return undefined;
				out.accents[out.accents.length - 1] = accent + 1;
				continue;
			}
			const rank = RANK.get(x[0]!);
			if (rank === undefined) return undefined;
			out.base.push(rank);
			out.accents.push(x.length > 1 ? 99 : 0);
		}
	}
	return out;
}

function lists(a: readonly number[], b: readonly number[]): number {
	for (let i = 0; i < Math.min(a.length, b.length); i++) if (a[i] !== b[i]) return a[i]! - b[i]!;
	return a.length - b.length;
}

/** Negative, zero or positive as `a` sorts before, with or after `b`; undefined when that is not known. */
export function compareWords(a: string, b: string): number | undefined {
	const x = key(a), y = key(b);
	if (!x || !y) return undefined;
	return lists(x.base, y.base) || lists(x.accents, y.accents) || lists(x.light, y.light);
}
