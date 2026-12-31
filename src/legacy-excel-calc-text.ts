/**
 * Text functions of the formula calculator.
 *
 * @module legacy-excel-calc-text
 */
import { Pattern } from './legacy-excel-calc-criteria.js';
import { parseDateText } from './legacy-excel-calc-dates.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { currencyText, ENGLISH, upperCharacters } from './legacy-excel-locale.js';
import { formatValue } from './legacy-excel-calc-format.js';
import {
	E,
	finite,
	isError,
	Matrix,
	parseNumber,
	Reference,
	roundTo,
	toText,
	XlsUncalculated,
	type Operand,
	type Scalar,
	type TextRules,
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
			for (const value of toCell(c, arg).data) out.push(toText(value, c.rules));
		} else out.push(toText(arg, c.rules));
	}
	return out;
}
function toCell(c: { rules: TextRules; matrix(operand: Operand): Matrix }, operand: Reference | Matrix): Matrix {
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
	const at = new Pattern(wanted, true).search(text, from - 1);
	if (at < 0) throw E.VALUE;
	return at + 1;
});

const unknownCharacter = (): never => {
	throw new XlsUncalculated('character-outside-code-page');
};
def('CHAR', 'n', (c, code) => {
	const at = Math.trunc(code);
	if (at >= 1 && at < 128) return String.fromCharCode(at);
	const upper = upperCharacters(c.rules.locale.codePage);
	// East Asian code pages have characters of two bytes, which such a number can name.
	if (!upper && at > 0) return unknownCharacter();
	if (at < 1 || at > 255) throw E.VALUE;
	return upper![at - 128] ?? unknownCharacter();
});
def('CODE', 't', (c, text: string) => {
	if (!text) throw E.VALUE;
	const code = text.charCodeAt(0);
	if (code < 128) return code;
	const at = upperCharacters(c.rules.locale.codePage)?.indexOf(text[0]) ?? -1;
	// Excel looks for a similar character of the system's code page.
	return at < 0 ? unknownCharacter() : at + 128;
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
const invalid = (): never => {
	throw E.VALUE;
};
def('NUMBERVALUE', 'tt?t?', (c, text: string, decimal = c.rules.locale.decimalSeparator, group = c.rules.locale.thousandsSeparator) => {
	const [point, comma] = [decimal[0], group[0]];
	if (!point || !comma || point === comma) throw E.VALUE;
	let source = text.replace(/\s/g, '');
	if (!source) return 0;
	const percent = /%*$/.exec(source)![0].length;
	source = source.slice(0, source.length - percent);
	const at = source.indexOf(point);
	const [whole, part] = at < 0 ? [source, ''] : [source.slice(0, at), source.slice(at + 1)];
	if (part.includes(point) || part.includes(comma)) throw E.VALUE;
	const bare = whole.replaceAll(comma, '');
	if (at < 0 && !bare) return 0;
	// A point or a comma may still stand there only as a sign of the region itself.
	const { decimalSeparator, thousandsSeparator } = c.rules.locale;
	if ((bare.includes('.') && decimalSeparator !== '.') || (bare.includes(',') && thousandsSeparator !== ',')) throw E.VALUE;
	const plain = bare + (at < 0 ? '' : `.${part}`);
	return finite((parseNumber(plain, { ...c.rules, locale: ENGLISH, regional: false }) ?? invalid()) / 100 ** percent);
});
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
	if (format === '') return typeof value === 'number' && value < 0 ? '-' : typeof value === 'number' || value === null ? '' : toText(value, c.rules);
	if (typeof value === 'boolean') return toText(value, c.rules);
	let shown: number | string = value ?? 0;
	if (typeof shown === 'string') {
		try {
			shown = c.number(shown);
		} catch (error) {
			if (!isError(error)) throw error;
		}
	}
	return bounded(formatValue(shown, format, c.rules));
});
/** `FIXED` and `DOLLAR`: rounded, then with that many decimals. */
const fixed = (rules: TextRules, value: number, digits: number, commas: boolean): string => {
	const places = Math.trunc(digits);
	if (places > 127) throw E.VALUE;
	const rounded = roundTo(value, places);
	const zeros = places > 0 ? `.${'0'.repeat(places)}` : '';
	return formatValue(rounded, `${commas ? '#,##0' : '0'}${zeros}`, rules, true);
};
def('FIXED', 'nn?b?', (c, value, digits = 2, plain = false) => fixed(c.rules, value, digits, !plain));
def('DOLLAR USDOLLAR', 'nn?', (c, value, digits = 2) => {
	const { rules } = c;
	const text = fixed(rules, Math.abs(value), digits, true);
	// Tens and more that round to nothing lose the sign; decimals keep it.
	return currencyText({ ...rules.locale, currency: rules.currency }, text, value < 0 && !(digits <= -1 && text === '0'));
});
def('ENCODEURL', 't', (_, text: string) =>
	encodeURIComponent(text).replace(/[!'()*~]/g, (char) => `%${char.charCodeAt(0).toString(16).toUpperCase()}`),
);
