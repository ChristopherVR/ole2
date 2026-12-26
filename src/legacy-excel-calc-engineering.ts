/**
 * Engineering functions of the formula calculator: number systems, bits,
 * complex numbers and units.
 *
 * @module legacy-excel-calc-engineering
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { UNITS, type Unit } from './legacy-excel-calc-units.js';
import {
	E,
	finite,
	generalText,
	parseNumber,
	isError,
	Matrix,
	Reference,
	toText,
	XlsUncalculated,
		type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const ENGINEERING: FunctionTable = new Map();
const def = definer(ENGINEERING);

const needs = (test: boolean): void => {
	if (!test) throw E.NUM;
};

// Number systems. Ten digits hold a number in two's complement.
const digitsOf = (value: Scalar): string => {
	if (isError(value)) throw value;
	if (typeof value === 'boolean') throw E.VALUE;
	return value === null ? '0' : toText(value).toUpperCase();
};
function read(text: string, base: number): number {
	needs(/^[0-9A-F]{0,10}$/.test(text) && [...text].every((digit) => Number.parseInt(digit, 16) < base));
	const value = text ? Number.parseInt(text, base) : 0;
	return text.length === 10 && value >= base ** 10 / 2 ? value - base ** 10 : value;
}
function write(value: number, base: number, places: number | undefined): string {
	const half = base ** 10 / 2;
	needs(value >= -half && value < half);
	if (value < 0) return (value + base ** 10).toString(base).toUpperCase();
	const text = value.toString(base).toUpperCase();
	if (places === undefined) return text;
	const width = Math.trunc(places);
	needs(width > 0 && width <= 10 && width >= text.length);
	return text.padStart(width, '0');
}
const SYSTEMS: Record<string, number> = { BIN: 2, OCT: 8, HEX: 16 };
for (const [from, base] of Object.entries(SYSTEMS)) {
	def(`${from}2DEC`, 'x', (_, value: Scalar) => read(digitsOf(value), base));
	def(`DEC2${from}`, 'aa?', (_, value, places?: number) => write(Math.trunc(value), base, places));
	for (const [to, target] of Object.entries(SYSTEMS))
		if (to !== from)
			def(`${from}2${to}`, 'xa?', (_, value: Scalar, places?: number) => write(read(digitsOf(value), base), target, places));
}
def('DELTA', 'aa?', (_, a, b = 0) => (a === b ? 1 : 0));
def('GESTEP', 'aa?', (_, value, step = 0) => (value >= step ? 1 : 0));

const LIMIT = 2 ** 48;
const bits = (value: number): bigint => {
	needs(value >= 0 && value < LIMIT && Number.isInteger(value));
	return BigInt(value);
};
def('BITAND', 'nn', (_, a, b) => Number(bits(a) & bits(b)));
def('BITOR', 'nn', (_, a, b) => Number(bits(a) | bits(b)));
def('BITXOR', 'nn', (_, a, b) => Number(bits(a) ^ bits(b)));
const shifted = (value: number, by: number): number => {
	const places = Math.trunc(by);
	const whole = bits(value);
	needs(Math.abs(places) <= 53);
	// Excel loses everything here instead of reporting an overflow.
	if (places > 48) return 0;
	const result = Number(places >= 0 ? whole << BigInt(places) : whole >> BigInt(-places));
	needs(result < LIMIT);
	return result;
};
def('BITLSHIFT', 'nn', (_, value, by) => shifted(value, by));
def('BITRSHIFT', 'nn', (_, value, by) => shifted(value, -by));

// Complex numbers, written as text.
interface Complex {
	re: number;
	im: number;
	unit?: string | undefined;
}
/** Both parts are numbers as `VALUE` reads them, so that `1 1/2-$3i` is one too. */
function complex(c: CalcContext, value: Scalar): Complex {
	if (isError(value)) throw value;
	if (typeof value === 'boolean') throw E.VALUE;
	if (typeof value === 'number') return { re: value, im: 0 };
	if (value === null) return { re: 0, im: 0 };
	const read = (text: string): number => {
		const number = parseNumber(text, c.rules);
		if (number === undefined) throw E.NUM;
		return number;
	};
	const text = value.trim();
	const unit = /[ij]$/.exec(text)?.[0];
	const body = unit ? text.slice(0, -1) : text;
	// The first sign that belongs neither to the start nor to an exponent parts them.
	let at = 1;
	while (at < body.length && !(/[+-]/.test(body[at]!) && !/[\d.]e$/i.test(body.slice(0, at)))) at++;
	if (!unit) {
		if (at < body.length) throw E.NUM;
		return { re: read(body), im: 0 };
	}
	const imaginary = (part: string): number => (part === '' ? 1 : part === '-' ? -1 : read(part));
	if (at >= body.length) return { re: 0, im: imaginary(body.replace(/^\+/, '')), unit };
	return { re: read(body.slice(0, at)), im: (body[at] === '-' ? -1 : 1) * (at + 1 === body.length ? 1 : read(body.slice(at + 1))), unit };
}
/** Numbers in complex ones stay without an exponent up to 21 digits. */
const numberText = (value: number, decimal: string): string => {
	const size = Math.abs(value);
	return size >= 1e20 && size < 1e21 ? `${value < 0 ? '-' : ''}${BigInt(Number(size.toPrecision(15)))}` : generalText(value, decimal);
};
function show(c: CalcContext, { re, im, unit = 'i' }: Complex): string {
	const [a, b] = [finite(re), finite(im)];
	const point = c.rules.locale.decimalSeparator;
	if (b === 0) return numberText(a, point);
	const size = Math.abs(b) === 1 ? '' : numberText(Math.abs(b), point);
	if (a === 0) return `${b < 0 ? '-' : ''}${size}${unit}`;
	return `${numberText(a, point)}${b < 0 ? '-' : '+'}${size}${unit}`;
}
def('COMPLEX', 'aax?', (c, re, im, suffix: Scalar = 'i') => {
	const unit = suffix === null ? 'i' : suffix;
	if (unit !== 'i' && unit !== 'j') throw E.VALUE;
	return show(c, { re, im, unit });
});
const part = (name: string, run: (z: Complex) => number): void =>
	def(name, 'x', (c, value: Scalar) => finite(run(complex(c, value))));
const map = (name: string, run: (z: Complex) => Complex): void =>
	def(name, 'x', (c, value: Scalar) => {
		const z = complex(c, value);
		return show(c, { ...run(z), unit: z.unit });
	});
const size = ({ re, im }: Complex): number => Math.hypot(re, im);
const angle = ({ re, im }: Complex): number => {
	if (re === 0 && im === 0) throw E.DIV;
	return Math.atan2(im, re);
};
const divide = (a: Complex, b: Complex): Complex => {
	const scale = b.re ** 2 + b.im ** 2;
	needs(scale !== 0);
	return { re: (a.re * b.re + a.im * b.im) / scale, im: (a.im * b.re - a.re * b.im) / scale };
};
const times = (a: Complex, b: Complex): Complex => ({ re: a.re * b.re - a.im * b.im, im: a.re * b.im + a.im * b.re });
const ONE: Complex = { re: 1, im: 0 };
part('IMABS', size);
part('IMREAL', (z) => z.re);
part('IMAGINARY', (z) => z.im);
part('IMARGUMENT', angle);
map('IMCONJUGATE', (z) => ({ re: z.re, im: -z.im }));
const sin = ({ re, im }: Complex): Complex => ({ re: Math.sin(re) * Math.cosh(im), im: Math.cos(re) * Math.sinh(im) });
const cos = ({ re, im }: Complex): Complex => ({ re: Math.cos(re) * Math.cosh(im), im: -Math.sin(re) * Math.sinh(im) });
const sinh = ({ re, im }: Complex): Complex => ({ re: Math.sinh(re) * Math.cos(im), im: Math.cosh(re) * Math.sin(im) });
const cosh = ({ re, im }: Complex): Complex => ({ re: Math.cosh(re) * Math.cos(im), im: Math.sinh(re) * Math.sin(im) });
map('IMSIN', sin);
map('IMCOS', cos);
map('IMSINH', sinh);
map('IMCOSH', cosh);
map('IMTAN', (z) => divide(sin(z), cos(z)));
map('IMCOT', (z) => divide(cos(z), sin(z)));
map('IMSEC', (z) => divide(ONE, cos(z)));
map('IMCSC', (z) => divide(ONE, sin(z)));
map('IMSECH', (z) => divide(ONE, cosh(z)));
map('IMCSCH', (z) => divide(ONE, sinh(z)));
map('IMEXP', ({ re, im }) => ({ re: Math.exp(re) * Math.cos(im), im: Math.exp(re) * Math.sin(im) }));
const logarithm = (name: string, base: number): void =>
	map(name, (z) => {
		needs(size(z) !== 0);
		return { re: Math.log(size(z)) / base, im: angle(z) / base };
	});
logarithm('IMLN', 1);
logarithm('IMLOG10', Math.LN10);
logarithm('IMLOG2', Math.LN2);
map('IMSQRT', (z) => {
	if (size(z) === 0) return { re: 0, im: 0 };
	const root = Math.sqrt(size(z));
	return { re: root * Math.cos(angle(z) / 2), im: root * Math.sin(angle(z) / 2) };
});
def('IMPOWER', 'xx', (c, value: Scalar, power: Scalar) => {
	const z = complex(c, value);
	if (typeof power === 'boolean') throw E.VALUE;
	const n = c.number(power);
	if (size(z) === 0) {
		needs(n > 0);
		return '0';
	}
	const scale = size(z) ** n;
	return show(c, { re: scale * Math.cos(n * angle(z)), im: scale * Math.sin(n * angle(z)), unit: z.unit });
});
const same = (a: Complex, b: Complex, mismatch = E.VALUE): string | undefined => {
	if (a.unit && b.unit && a.unit !== b.unit) throw mismatch;
	return a.unit ?? b.unit;
};
const pair = (name: string, run: (a: Complex, b: Complex) => Complex): void =>
	def(name, 'xx', (c, left: Scalar, right: Scalar) => {
		const [a, b] = [complex(c, left), complex(c, right)];
		return show(c, { ...run(a, b), unit: same(a, b, E.NUM) });
	});
pair('IMDIV', divide);
pair('IMSUB', (a, b) => ({ re: a.re - b.re, im: a.im - b.im }));
const folded = (name: string, start: Complex, run: (a: Complex, b: Complex) => Complex): void =>
	def(name, 'r*', (c, ...args: Operand[]) => {
		let total = start;
		const add = (value: Scalar): void => {
			if (value === null) return;
			const next = complex(c, value);
			total = { ...run(total, next), unit: same(total, next) };
		};
		for (const arg of args) {
			if (arg instanceof Matrix || arg instanceof Reference) c.each(arg, add);
			else add(arg);
		}
		return show(c, total);
	});
folded('IMSUM', { re: 0, im: 0 }, (a, b) => ({ re: a.re + b.re, im: a.im + b.im }));
folded('IMPRODUCT', ONE, times);

// The Bessel functions are left out: Excel's own results are approximations with
// four to eight correct digits.

// Units.
const PREFIXES: Record<string, number> = {
	Y: 24, Z: 21, E: 18, P: 15, T: 12, G: 9, M: 6, k: 3, h: 2, da: 1, e: 1, d: -1, c: -2, m: -3, u: -6, n: -9, p: -12, f: -15, a: -18, z: -21, y: -24,
};
const BINARY = ['ki', 'Mi', 'Gi', 'Ti', 'Pi', 'Ei', 'Zi', 'Yi'];
function unitOf(name: string): Unit | undefined {
	const plain = UNITS.get(name);
	if (plain) return plain;
	const binary = UNITS.get(name.slice(2));
	const step = BINARY.indexOf(name.slice(0, 2));
	if (binary?.kind === 'information' && step >= 0) return { ...binary, factor: binary.factor * 1024 ** (step + 1) };
	for (const length of [2, 1]) {
		const power = PREFIXES[name.slice(0, length)];
		const base = UNITS.get(name.slice(length));
		if (power === undefined || !base?.metric) continue;
		return { ...base, factor: base.factor * Number(`1e${power * base.metric}`) };
	}
	return undefined;
}
def('CONVERT', 'att', (_, value, from: string, to: string) => {
	const [a, b] = [unitOf(from), unitOf(to)];
	if (!a || !b || a.kind !== b.kind) throw E.NA;
	if (a === b) return value;
	if (a.kind === 'temperature') return finite((value * a.factor + ((a.offset ?? 0) - (b.offset ?? 0))) / b.factor);
	return finite((value * a.factor) / b.factor);
});
