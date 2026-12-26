/**
 * Count words and characters as Word does for NUMWORDS and NUMCHARS. The rules
 * were taken from the counts Word 16 gives for single characters between
 * letters and between spaces.
 *
 * @module doc-text-statistics
 */

/** Spaces, breaks and marks: they end a word and are not counted as characters. */
const SPACE = /[\u0007\t\n\u000b\u000c\r\u000e \u00a0\u2005\u3000]/u;
/** Characters without a width, optional hyphens and marks of notes on the text: they are not counted, and do not end a word. */
const NOTHING = /[\u0000\u0001\u0005\u0008\u0013-\u0015\u001f\u200b-\u200d]/u;
/** Dashes and bullets end a word without being one. */
const BREAK = /[\u2013\u2014\u2022\uf0b7]/u;
/** East Asian text: every character is a word. */
const SINGLE = /[\u1100-\u11ff\u2025\u2027-\u2029\u2035-\u2037\u203b\u2047-\u2049\u2160-\u2182\u2185-\u2189\u2460-\u24b5\u24d0-\u24f4\u24ff\u2501\u2503-\u250b\u250d-\u250f\u2511-\u2513\u2515-\u2517\u2519-\u254b\u2e80-\u2fff\u3001-\u31bf\u31f0-\u4dbf\u4e00-\ua4cf\uac00-\ud7a3\ue000-\uefff\uf900-\ufaff\ufe30-\uffee\u{20000}-\u{3ffff}]/u;

export interface TextStatistics {
	words: number;
	/** Without spaces. */
	characters: number;
}

/** Counts of visible text. */
export function countText(text: string): TextStatistics {
	let words = 0, characters = 0, inWord = false;
	for (const c of text) {
		if (NOTHING.test(c)) continue;
		if (SPACE.test(c)) { inWord = false; continue; }
		characters++;
		if (BREAK.test(c)) inWord = false;
		else if (SINGLE.test(c)) { words++; inWord = false; }
		else if (!inWord) { words++; inWord = true; }
	}
	return { words, characters };
}
