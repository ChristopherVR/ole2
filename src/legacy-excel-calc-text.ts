/**
 * Text functions of the formula calculator.
 *
 * @module legacy-excel-calc-text
 */
import { Pattern } from './legacy-excel-calc-criteria.js';
import { parseDateText } from './legacy-excel-calc-dates.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { formatValue } from './legacy-excel-calc-format.js';
import {
	E,
	finite,
	isError,
	Matrix,
	Reference,
	roundTo,
	toText,
	XlsUncalculated,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const TEXT: FunctionTable = new Map();
const def = definer(TEXT);

const LONGEST = 32767;
const bounded = (text: string): string => {
	if (text.length > LONGEST) throw E.VALUE;
	return text;
};
const length = (value: number): number => {
	const count = Math.trunc(value);
	if (count < 0) throw E.VALUE;
	return count;
};

def('LEN LENB', 't', (_, text: string) => text.length);
def('LEFT LEFTB', 'tn?', (_, text: string, count = 1) => text.slice(0, length(count)));
def('RIGHT RIGHTB', 'tn?', (_, text: string, count = 1) => {
	const kept = length(count);
	return kept === 0 ? '' : text.slice(-kept);
});
def('MID MIDB', 'tnn', (_, text: string, start, count) => {
	const from = Math.trunc(start);
	if (from < 1) throw E.VALUE;
	return text.slice(from - 1, from - 1 + length(count));
});
/** One character stays one: `ß` has no capital of its own. */
const upper = (char: string): string => (char.toUpperCase().length > char.length ? char : char.toUpperCase());
def('UPPER', 't', (_, text: string) => [...text].map(upper).join(''));
def('LOWER', 't', (_, text: string) => text.toLowerCase());
def('PROPER', 't', (_, text: string) =>
	text.replace(/\p{L}+/gu, (word) => {
		const [first = '', ...rest] = word;
		return upper(first) + rest.join('').toLowerCase();
	}),
);
def('TRIM', 't', (_, text: string) => text.replace(/ +/g, ' ').replace(/^ | $/g, ''));
// biome-ignore lint/suspicious/noControlCharactersInRegex: these are what the function removes.
def('CLEAN', 't', (_, text: string) => text.replace(/[\0-\x1f]/g, ''));
def('EXACT', 'tt', (_, a: string, b: string) => a === b);
def('REPT', 'tn', (_, text: string, times) => {
	const count = length(times);
	if (text.length * count > LONGEST) throw E.VALUE;
	return text.repeat(count);
});
def('CONCATENATE', 't*', (_, ...parts: string[]) => bounded(parts.join('')));
/** Texts of every value of a list of arguments, blank cells included. */
function texts(c: Parameters<typeof toCell>[0], args: readonly Operand[]): string[] {
	const out: string[] = [];
	for (const arg of args) {
		if (arg instanceof Reference || arg instanceof Matrix) {
			for (const value of toCell(c, arg).data) out.push(toText(value));
		} else out.push(toText(arg));
	}
	return out;
}
function toCell(c: { matrix(operand: Operand): Matrix }, operand: Reference | Matrix): Matrix {
	return c.matrix(operand);
}
def('CONCAT', 'r*', (c, ...args: Operand[]) => bounded(texts(c, args).join('')));
def('TEXTJOIN', 'rbr*', (c, between: Operand, skip: boolean, ...args: Operand[]) => {
	const separators = texts(c, [between]);
	const parts = texts(c, args).filter((text) => !skip || text !== '');
	return bounded(parts.map((part, i) => (i ? separators[(i - 1) % separators.length]! : '') + part).join(''));
});
def('SUBSTITUTE', 'tttn?', (_, text: string, old: string, fresh: string, which?: number) => {
	if (which !== undefined && Math.trunc(which) < 1) throw E.VALUE;
	if (!old) return text;
	if (which === undefined) return bounded(text.split(old).join(fresh));
	// A numbered occurrence may overlap the one before it.
	let at = -1;
	for (let left = Math.trunc(which); left > 0; left--) {
		at = text.indexOf(old, at + 1);
		if (at < 0) return text;
	}
	return bounded(text.slice(0, at) + fresh + text.slice(at + old.length));
});
def('REPLACE REPLACEB', 'tnnt', (_, text: string, start, count, fresh: string) => {
	const from = Math.trunc(start);
	if (from < 1) throw E.VALUE;
	return bounded(text.slice(0, from - 1) + fresh + text.slice(from - 1 + length(count)));
});
def('FIND FINDB', 'ttn?', (_, wanted: string, text: string, start = 1) => {
	const from = Math.trunc(start);
	if (from < 1 || from > Math.max(1, text.length + (wanted ? 0 : 1))) throw E.VALUE;
	const at = text.indexOf(wanted, from - 1);
	if (at < 0) throw E.VALUE;
	return at + 1;
});
def('SEARCH SEARCHB', 'ttn?', (_, wanted: string, text: string, start = 1) => {
	const from = Math.trunc(start);
	if (from < 1 || from > text.length) throw E.VALUE;
	const at = new Pattern(wanted).search(text, from - 1);
	if (at < 0) throw E.VALUE;
	return at + 1;
});

/** Characters 128 to 159 of the Windows code page for Western languages. */
const HIGH = '€\u0081‚ƒ„…†‡ˆ‰Š‹Œ\u008dŽ\u008f\u0090‘’“”•–—˜™š›œ\u009džŸ';
def('CHAR', 'n', (_, code) => {
	const at = Math.trunc(code);
	if (at < 1 || at > 255) throw E.VALUE;
	return at >= 128 && at < 160 ? HIGH[at - 128]! : String.fromCharCode(at);
});
def('CODE', 't', (_, text: string) => {
	if (!text) throw E.VALUE;
	const code = text.charCodeAt(0);
	if (code < 128 || (code >= 160 && code < 256)) return code;
	const at = HIGH.indexOf(text[0]!);
	// Excel looks for a similar character of the system's code page.
	if (at < 0) throw new XlsUncalculated('character-outside-code-page');
	return at + 128;
});
def('UNICHAR', 'n', (_, code) => {
	const at = Math.trunc(code);
	if (at < 1 || at > 0x10ffff) throw E.VALUE;
	if ((at >= 0xd800 && at < 0xe000) || (at & 0xfffe) === 0xfffe) throw E.NA;
	return String.fromCodePoint(at);
});
def('UNICODE', 't', (_, text: string) => {
	const code = text.codePointAt(0);
	if (code === undefined) throw E.VALUE;
	return code;
});
def('VALUE', 'x', (c, value: Scalar) => {
	if (typeof value === 'boolean') throw E.VALUE;
	return c.number(value);
});
def('NUMBERVALUE', 'tt?t?', (c, text: string, decimal = '.', group = ',') => {
	const [point, comma] = [decimal[0], group[0]];
	if (!point || !comma || point === comma) throw E.VALUE;
	let source = text.replace(/\s/g, '');
	if (!source) return 0;
	const percent = /%*$/.exec(source)![0].length;
	source = source.slice(0, source.length - percent);
	const at = source.indexOf(point);
	const [whole, part] = at < 0 ? [source, ''] : [source.slice(0, at), source.slice(at + 1)];
	if (part.includes(point) || part.includes(comma)) throw E.VALUE;
	const plain = whole.replaceAll(comma, '') + (at < 0 ? '' : `.${part}`);
	return finite(c.number(plain) / 100 ** percent);
});
const rulesOf = (c: { rules: { date1904: boolean } }): boolean => c.rules.date1904;
def('DATEVALUE', 't', (c, text: string) => {
	const value = /^[\d.\s]*$/.test(text) ? undefined : parseDateText(text, c.rules);
	if (value === undefined) throw E.VALUE;
	return Math.floor(value);
});
def('TIMEVALUE', 't', (c, text: string) => {
	const value = /^[\d.\s]*$/.test(text) ? undefined : parseDateText(text, c.rules);
	if (value === undefined) throw E.VALUE;
	return value - Math.floor(value);
});
def('TEXT', 'xt', (c, value: Scalar, format: string) => {
	if (isError(value)) throw value;
	if (format === '') return typeof value === 'number' && value < 0 ? '-' : typeof value === 'number' || value === null ? '' : toText(value);
	if (typeof value === 'boolean') return toText(value);
	let shown: number | string = value ?? 0;
	if (typeof shown === 'string') {
		try {
			shown = c.number(shown);
		} catch (error) {
			if (!isError(error)) throw error;
		}
	}
	return bounded(formatValue(shown, format, rulesOf(c)));
});
/** `FIXED` and `DOLLAR`: rounded, then with that many decimals. */
const fixed = (value: number, digits: number, commas: boolean): string => {
	const places = Math.trunc(digits);
	if (places > 127) throw E.VALUE;
	const rounded = roundTo(value, places);
	const zeros = places > 0 ? `.${'0'.repeat(places)}` : '';
	return formatValue(rounded, `${commas ? '#,##0' : '0'}${zeros}`, false);
};
def('FIXED', 'nn?b?', (_, value, digits = 2, plain = false) => fixed(value, digits, !plain));
def('DOLLAR USDOLLAR', 'nn?', (c, value, digits = 2) => {
	const text = fixed(Math.abs(value), digits, true);
	const { currency } = c.rules;
	return value < 0 ? `(${currency}${text})` : `${currency}${text}`;
});
def('ENCODEURL', 't', (_, text: string) =>
	encodeURIComponent(text).replace(/[!'()*~]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`),
);
/** Part of a text before or after the nth delimiter. */
const cut = (name: string, before: boolean): void =>
	def(name, 'trn?n?n?x?', (c, text: string, between: Operand, which = 1, fold = 0, atEnd = 0, absent?: Scalar) => {
		const marks = texts(c, [between]).sort((a, b) => b.length - a.length);
		const nth = Math.trunc(which);
		if (nth === 0 || Math.abs(nth) > text.length + 1) throw E.VALUE;
		if (marks.includes('')) return nth > 0 === before ? '' : text;
		const source = fold ? text.toLowerCase() : text;
		const found: { at: number; size: number }[] = [];
		for (let i = 0; i < source.length; ) {
			const mark = marks.find((item) => source.startsWith(fold ? item.toLowerCase() : item, i));
			if (mark) found.push({ at: i, size: mark.length });
			i += mark ? mark.length : 1;
		}
		if (atEnd) {
			if (nth > 0) found.push({ at: text.length, size: 0 });
			else found.unshift({ at: 0, size: 0 });
		}
		const hit = found.at(nth > 0 ? nth - 1 : nth);
		if (!hit) {
			if (absent === undefined || absent === null) throw E.NA;
			return absent;
		}
		return before ? text.slice(0, hit.at) : text.slice(hit.at + hit.size);
	});
cut('TEXTBEFORE', true);
cut('TEXTAFTER', false);
