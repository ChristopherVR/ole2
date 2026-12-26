/**
 * Values, errors and conversions of the formula calculator. The rules for
 * rounding, comparison and number text were measured in Excel 16.
 *
 * @module legacy-excel-calc-values
 */
import type { XlsLocale } from './legacy-excel-locale.js';
import { parseDateText } from './legacy-excel-calc-dates.js';
import type { XlsErrorCode, XlsRange } from './legacy-excel-workbook-types.js';

/** An Excel error. Thrown to end a calculation, or held as a cell value. */
export class XlsCalcError {
	constructor(readonly code: XlsErrorCode) {}
}
export const E = {
	NULL: new XlsCalcError('#NULL!'),
	DIV: new XlsCalcError('#DIV/0!'),
	VALUE: new XlsCalcError('#VALUE!'),
	REF: new XlsCalcError('#REF!'),
	NAME: new XlsCalcError('#NAME?'),
	NUM: new XlsCalcError('#NUM!'),
	NA: new XlsCalcError('#N/A'),
	DATA: new XlsCalcError('#GETTING_DATA'),
} as const;
/** `#CALC!`, for an array without elements. A `.xls` file holds it as `#VALUE!`. */
export const EMPTY_ARRAY = new XlsCalcError('#VALUE!');
const BY_CODE = new Map(Object.values(E).map((error) => [error.code, error]));
export const errorOf = (code: XlsErrorCode): XlsCalcError => BY_CODE.get(code) ?? E.NA;

/** The formula needs something this calculator does not do. Its stored result stays. */
export class XlsUncalculated {
	constructor(
		readonly reason: string,
		/** The cell waits for a circular reference. */
		readonly circular = false,
	) {}
}

export type Scalar = number | string | boolean | null | XlsCalcError;

/** Largest array a formula may build. */
export const MAX_ELEMENTS = 1 << 20;

export class Matrix {
	constructor(
		readonly rows: number,
		readonly cols: number,
		readonly data: Scalar[],
	) {}
	static of(rows: number, cols: number, value: (row: number, col: number) => Scalar): Matrix {
		if (rows * cols > MAX_ELEMENTS) throw new XlsUncalculated('array-too-large');
		if (rows < 1 || cols < 1) throw E.VALUE;
		const data: Scalar[] = new Array(rows * cols);
		for (let r = 0, at = 0; r < rows; r++) for (let c = 0; c < cols; c++) data[at++] = value(r, c);
		return new Matrix(rows, cols, data);
	}
	/** Element with Excel's stretching of single rows and columns. */
	get(row: number, col: number): Scalar {
		const r = this.rows === 1 ? 0 : row;
		const c = this.cols === 1 ? 0 : col;
		return r < this.rows && c < this.cols ? this.data[r * this.cols + c]! : E.NA;
	}
	at(row: number, col: number): Scalar {
		return this.data[row * this.cols + col]!;
	}
}

/** Values of a range in another workbook, with its position. Blank cells are null. */
export class LinkedMatrix extends Matrix {
	constructor(
		rows: number,
		cols: number,
		data: Scalar[],
		readonly range: XlsRange,
		/** `SUPBOOK` and sheet it comes from. */
		readonly link?: { book: number; sheet: number },
	) {
		super(rows, cols, data);
	}
	static from(range: XlsRange, value: (row: number, col: number) => Scalar, rows: number, cols: number, link?: { book: number; sheet: number }): LinkedMatrix {
		const { data } = Matrix.of(rows, cols, (row, col) => value(range.firstRow + row, range.firstCol + col));
		return new LinkedMatrix(rows, cols, data, range, link);
	}
}

export interface Area {
	/** Tab indexes of a 3-D span. */
	first: number;
	last: number;
	r1: number;
	c1: number;
	r2: number;
	c2: number;
}
export class Reference {
	constructor(readonly areas: readonly Area[]) {}
}
export type Operand = Scalar | Matrix | Reference;

export const isError = (value: unknown): value is XlsCalcError => value instanceof XlsCalcError;

/** A finite number, or `#NUM!`. */
export function finite(value: number): number {
	if (!Number.isFinite(value)) throw E.NUM;
	// Excel has neither negative zero nor denormals.
	return value === 0 || Math.abs(value) < 2.2250738585072014e-308 ? 0 : value;
}

/** Settings a conversion can depend on. */
export interface TextRules {
	date1904: boolean;
	dateOrder: 'mdy' | 'dmy' | 'ymd' | undefined;
	currency: string;
	/** Regional settings; `dateOrder` and `currency` take precedence. */
	locale: XlsLocale;
	/** The caller named the settings. */
	regional?: boolean;
	/** Year used for a date without one. */
	year(): number;
}

export function toNumber(value: Scalar, rules: TextRules): number {
	if (typeof value === 'number') return value;
	if (value === null) return 0;
	if (typeof value === 'boolean') return value ? 1 : 0;
	if (isError(value)) throw value;
	const parsed = parseNumber(value, rules);
	if (parsed === undefined) throw E.VALUE;
	return parsed;
}

export function toBoolean(value: Scalar, rules: TextRules): boolean {
	if (typeof value === 'boolean') return value;
	if (typeof value === 'string') {
		if (/^true$/i.test(value)) return true;
		if (/^false$/i.test(value)) return false;
		throw E.VALUE;
	}
	return toNumber(value, rules) !== 0;
}

export function toText(value: Scalar, rules?: TextRules): string {
	if (typeof value === 'string') return value;
	if (value === null) return '';
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	if (isError(value)) throw value;
	return generalText(value, rules?.locale.decimalSeparator);
}

/** Number as text with at most 15 significant digits, as `&` and `General` write it. */
export function generalText(value: number, decimal = '.'): string {
	if (value === 0) return '0';
	const [mantissa = '', exponentText = '0'] = Math.abs(value).toExponential(14).split('e');
	const digits = mantissa.replace('.', '').replace(/0+$/, '');
	const exponent = Number(exponentText);
	const sign = value < 0 ? '-' : '';
	let fixed: string;
	if (exponent < 0) fixed = `0.${'0'.repeat(-exponent - 1)}${digits}`;
	else if (digits.length <= exponent + 1) fixed = digits.padEnd(exponent + 1, '0');
	else fixed = `${digits.slice(0, exponent + 1)}.${digits.slice(exponent + 1)}`;
	if (fixed.length <= 20) return sign + fixed.replace('.', decimal);
	const power = String(Math.abs(exponent)).padStart(2, '0');
	return `${sign}${digits[0]}${digits.length > 1 ? `${decimal}${digits.slice(1)}` : ''}E${exponent < 0 ? '-' : '+'}${power}`;
}

/** Number written in a text, including percentages, currency, fractions, dates and times. */
export function parseNumber(source: string, rules: TextRules): number | undefined {
	let text = source.trim();
	if (!text || text.length > 255) return undefined;
	const date = mayBeDate(text, rules) ? parseDateText(text, rules) : undefined;
	if (date !== undefined) return date;
	if (rules.regional) {
		const plain = plainNumber(text, rules.locale);
		if (plain === undefined) return undefined;
		text = plain;
	}
	let sign = 1;
	let percent = false;
	const enclosed = /^\((.*)\)$/.exec(text);
	if (enclosed) {
		sign = -1;
		text = enclosed[1]!.trim();
		if (/^[+-]/.test(text)) return undefined;
	}
	const signed = /^([+-]) *(.*)$/.exec(text);
	if (signed) {
		if (signed[1] === '-') sign = -sign;
		text = signed[2]!;
	}
	if (/^%/.test(text) || text.endsWith('%')) {
		percent = true;
		text = text.replace(/^%|%$/, '').trim();
	}
	if (rules.currency && text.startsWith(rules.currency)) text = text.slice(rules.currency.length).trim();
	else if (rules.regional && rules.currency && rules.locale.positiveCurrency % 2 && text.endsWith(rules.currency)) text = text.slice(0, -rules.currency.length).trim();
	const inner = /^([+-])(.*)$/.exec(text);
	if (inner && !signed && !enclosed) {
		if (inner[1] === '-') sign = -sign;
		text = inner[2]!;
	}
	const fraction = /^(?:(\d+) +)?(\d{1,5})\/(\d{1,5})$/.exec(text);
	if (fraction && fraction[1] !== undefined) {
		const bottom = Number(fraction[3]);
		if (bottom === 0 || percent) return undefined;
		return sign * (Number(fraction[1]) + Number(fraction[2]) / bottom);
	}
	if (/,/.test(text)) {
		if (!/^\d{1,3}(,\d{3,})+(\.\d*)?(e[+-]?\d+)?$/i.test(text)) return undefined;
		text = text.replace(/,/g, '');
	}
	if (!/^(\d+\.?\d*|\.\d+)(e[+-]?\d+)?$/i.test(text)) return undefined;
	const value = sign * Number(text) * (percent ? 0.01 : 1);
	return Number.isFinite(value) ? value + 0 : undefined;
}

const mayBeDate = (text: string, { regional, locale }: TextRules): boolean =>
	/[:/-]|[a-z]{3}|\d ?[ap]m?$/i.test(text) || (regional === true && (text.includes(locale.dateSeparator.trim()) || /\p{L}{2}/u.test(text)));

/** Rewrites the separators of a number to those of a file. Undefined when a separator is out of place. */
function plainNumber(text: string, { decimalSeparator: point, thousandsSeparator: group, currency }: XlsLocale): string | undefined {
	// A currency such as "kr." has characters of its own.
	const at = currency ? text.indexOf(currency) : -1;
	if (at >= 0) {
		const parts = [text.slice(0, at), text.slice(at + currency.length)].map((part) => plainNumber(part, { decimalSeparator: point, thousandsSeparator: group, currency: '' } as XlsLocale));
		return parts.includes(undefined) ? undefined : parts.join(currency);
	}
	const spaced = /[\u00a0\u202f]/.test(group);
	// Whether Excel takes a plain space for the one of the regional settings was not found out.
	if (spaced && /\d \d{3}/.test(text) && !text.includes('/')) throw new XlsUncalculated('number-text-depends-on-region');
	let out = '';
	for (const char of text) {
		if (char === point) out += '.';
		else if (char === ' ' && group === ' ' && /^\D*\d+ +\d+\/\d+\D*$/.test(text)) out += char;
		else if (group && (char === group || (spaced && /[\u00a0\u202f]/.test(char)))) out += ',';
		else if (char === '.' || char === ',') return undefined;
		else out += char;
	}
	return out;
}

/** Significant digits Excel compares and rounds with. */
export const round15 = (value: number): number =>
	Number.isInteger(value) && Math.abs(value) < 1e15 ? value : Number(value.toPrecision(15));

const RANK = (value: Scalar): number =>
	typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2;
const COLLATOR = new Intl.Collator('en', { sensitivity: 'accent' });

export function compareText(a: string, b: string): number {
	return a === b ? 0 : COLLATOR.compare(a, b);
}

/** Order of two values: numbers before text before logical values; blanks take the other type. */
export function compare(left: Scalar, right: Scalar): number {
	if (isError(left)) throw left;
	if (isError(right)) throw right;
	const [a, b] = [left ?? blankLike(right), right ?? blankLike(left)];
	if (typeof a === 'number' && typeof b === 'number') return Math.sign(round15(a) - round15(b));
	if (typeof a === 'string' && typeof b === 'string') return compareText(a, b);
	if (typeof a === 'boolean' && typeof b === 'boolean') return Number(a) - Number(b);
	return RANK(a) - RANK(b);
}
function blankLike(other: Scalar): Scalar {
	return typeof other === 'string' ? '' : typeof other === 'boolean' ? false : 0;
}

/** Exponent distance below which the result of an addition counts as zero. */
function vanishes(result: number, left: number, right: number): boolean {
	if (result === 0) return false;
	const top = Math.max(Math.abs(left), Math.abs(right));
	return Math.floor(Math.log2(Math.abs(result))) <= Math.floor(Math.log2(top)) - 50;
}

/** Addition that treats a remainder of rounding errors as zero, as `SUM` does. */
export function snapAdd(left: number, right: number): number {
	const result = left + right;
	return vanishes(result, left, right) ? 0 : result;
}

export function sum(values: Iterable<number>): number {
	let total = 0;
	for (const value of values) total = snapAdd(total, value);
	return finite(total);
}

/** Round half away from zero on the decimal digits Excel shows. */
export function roundTo(value: number, digits: number): number {
	const places = Math.trunc(digits);
	if (places > 20 || value === 0) return value;
	if (places < -308) return 0;
	return shift(Math.sign(value) * Math.floor(round15(shift(Math.abs(value), places)) + 0.5), -places);
}

/** `value * 10^places` through decimal text, which adds no rounding error of its own. */
export function shift(value: number, places: number): number {
	const [mantissa = '0', exponent = '0'] = String(value).split('e');
	return Number(`${mantissa}e${Number(exponent) + places}`);
}

/**
 * `base^exponent` as the operator, `POWER` and most functions of interest work it out: whole exponents by
 * repeated squaring, others by the logarithm, and negative ones from the positive power.
 */
export function raise(base: number, exponent: number): number {
	const size = Math.abs(exponent);
	let result = 1;
	if (Number.isInteger(size)) {
		let square = base;
		for (let k = size; k > 0; k = Math.floor(k / 2)) {
			if (k % 2 === 1) result *= square;
			if (k > 1) square *= square;
		}
	} else result = Math.exp(size * Math.log(base));
	return exponent < 0 ? 1 / result : result;
}
