/**
 * The Korean Johab code page (1361). A Hangul syllable is its initial, vowel
 * and final, five bits each; symbols and Hanja stand at a computed place of
 * KS X 1001, which `euc-kr` of `TextDecoder` knows. The rest is one row of old
 * letters, for which Windows has characters of its own. Every pair of bytes was
 * compared with `MultiByteToWideChar`.
 *
 * @module vba-codepage-johab
 */

const INVALID = '\ufffd';
/** Bytes without a meaning, to which Windows gives characters for private use from U+F8EC. */
const UNUSED = [0xd4, 0xd5, 0xd6, 0xd7, 0xdf, 0xfa, 0xfb, 0xfc, 0xfd, 0xfe, 0xff];
/** What the five bits mean; -1 stands for no such letter, 0 for the empty place. */
const INITIAL = (bits: number): number => (bits >= 1 && bits <= 20 ? bits - 1 : -1);
const VOWEL = (bits: number): number => (bits === 2 ? 0 : (bits & 7) >= 2 && bits >= 3 && bits <= 29 ? bits - 2 - (bits >> 3) * 2 : -1);
const FINAL = (bits: number): number => (bits >= 1 && bits <= 17 ? bits - 1 : bits >= 19 && bits <= 29 ? bits - 2 : -1);

/** Row 4 of KS X 1001 from its 52nd character: letters that are no longer used. */
const OLD_LETTERS =
	'\u115f\u1114\u1115\u11c7\u11c8\u11cc\u11ce\u11d3\u11d7\u11d9\u111c\u11dd\u11df\u111d\u111e\u1120\u1122\u1123\u1127\u1128\u112b\u112c\u112d\u112e\u112f\u1132\u1136\u1140\u1147\u114c\u1145\u1146\u1157\u1158\u1159\u1184\u1185\u1188\u1191\u1192\u1194\u119e\u11a1';

function hangul(code: number): string {
	const [initial, vowel, final] = [INITIAL((code >> 10) & 31), VOWEL((code >> 5) & 31), FINAL(code & 31)];
	if (initial < 0 || vowel < 0 || final < 0) return INVALID;
	if (initial && vowel) return String.fromCharCode(0xac00 + ((initial - 1) * 21 + vowel - 1) * 28 + final);
	if ([initial, vowel, final].filter(Boolean).length !== 1) return INVALID;
	return String.fromCharCode(initial ? 0x10ff + initial : vowel ? 0x1160 + vowel : 0x11a7 + final);
}

let symbols: TextDecoder | undefined;
function pair(lead: number, trail: number): string {
	if (lead >= 0x84 && lead <= 0xd3) return hangul((lead << 8) | trail);
	const cell = trail >= 0x31 && trail <= 0x7e ? trail - 0x31 : trail >= 0x91 && trail <= 0xfe ? trail - 0x43 : -1;
	if (cell < 0) return INVALID;
	if (lead === 0xd8) return String.fromCharCode(0xe000 + cell);
	const row = (lead <= 0xde ? (lead - 0xd9) * 2 : (lead - 0xe0) * 2 + 41) + (cell >= 94 ? 1 : 0);
	const column = cell % 94;
	// Windows has no characters for the single modern letters in front of the old ones.
	if (row === 3) return OLD_LETTERS[column - 51] ?? INVALID;
	// Node leaves out these two later additions.
	if (row === 1 && (column === 69 || column === 70)) return column === 69 ? '\u20ac' : '\u00ae';
	symbols ??= new TextDecoder('euc-kr');
	const text = symbols.decode(Uint8Array.of(0xa1 + row, 0xa1 + column));
	return text.length === 1 ? text : INVALID;
}

export const johabDecoder = {
	decode(bytes: Uint8Array): string {
		let text = '';
		for (let at = 0; at < bytes.length; at++) {
			const byte = bytes[at]!;
			if (byte <= 0x83) text += String.fromCharCode(byte);
			else if (UNUSED.includes(byte)) text += String.fromCharCode(0xf8ec + UNUSED.indexOf(byte));
			else {
				const trail = bytes[at + 1];
				const char = trail === undefined ? INVALID : pair(byte, trail);
				text += char;
				// A letter of ASCII after a wrong byte stays.
				if (char !== INVALID || (trail !== undefined && trail >= 0x80)) at++;
			}
		}
		return text;
	},
};
