/**
 * Bessel functions of the formula calculator, to about 14 digits. Excel's own
 * results have 7 to 9 correct digits.
 *
 * @module legacy-excel-calc-bessel
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { E, finite, XlsUncalculated } from './legacy-excel-calc-values.js';

export const BESSEL: FunctionTable = new Map();
const def = definer(BESSEL);
const EULER = 0.5772156649015329;
const LIMIT = 100_000;

/** `J0(x)` to beyond the largest order that matters, by downward recurrence (`x > 0`). */
function seriesJ(x: number, n: number): Float64Array {
	const most = Math.max(n, x);
	const start = 2 * Math.ceil((most + 40 + 10 * Math.sqrt(most)) / 2);
	const values = new Float64Array(start + 2);
	values[start] = 1e-290;
	let sum = 0;
	for (let k = start; k > 0; k--) {
		values[k - 1] = ((2 * k) / x) * values[k]! - values[k + 1]!;
		if (Math.abs(values[k - 1]!) > 1e250) {
			for (let i = k - 1; i <= start; i++) values[i]! *= 1e-250;
			sum *= 1e-250;
		}
		if (k % 2 === 1) sum += k === 1 ? values[0]! : 2 * values[k - 1]!;
	}
	for (let i = 0; i <= start; i++) values[i]! /= sum;
	return values;
}

function order(x: number, n: number): number {
	const whole = Math.trunc(n);
	if (whole < 0) throw E.NUM;
	if (Math.abs(x) > LIMIT || whole > LIMIT) throw new XlsUncalculated('calculation-too-large');
	return whole;
}

def('BESSELJ', 'aa', (_, x, nArg) => {
	const n = order(x, nArg);
	if (x === 0) return n === 0 ? 1 : 0;
	const value = seriesJ(Math.abs(x), n)[n]!;
	return finite(x < 0 && n % 2 === 1 ? -value : value);
});

def('BESSELY', 'aa', (_, x, nArg) => {
	const n = order(x, nArg);
	if (x <= 0) throw E.NUM;
	const j = seriesJ(x, 1);
	const log = Math.log(x / 2) + EULER;
	let [even, odd] = [0, 0];
	for (let k = 1; 2 * k + 1 < j.length; k++) {
		const sign = k % 2 === 1 ? 1 : -1;
		even += (sign * j[2 * k]!) / k;
		odd += (sign * (2 * k + 1) * j[2 * k + 1]!) / (k * (k + 1));
	}
	let below = (2 * log * j[0]! + 4 * even) / Math.PI;
	let value = (2 * ((log - 1) * j[1]! - j[0]! / x + odd)) / Math.PI;
	if (n === 0) return finite(below);
	for (let k = 1; k < n; k++) [below, value] = [value, ((2 * k) / x) * value - below];
	return finite(value);
});

def('BESSELI', 'aa', (_, x, nArg) => {
	const n = order(x, nArg);
	if (x === 0) return n === 0 ? 1 : 0;
	const size = Math.abs(x);
	if (size > 720) throw E.NUM;
	const half = size / 2;
	// The logarithm keeps the first term within range.
	let log = 0;
	for (let k = 1; k <= n; k++) log += Math.log(half / k);
	let term = 1;
	let sum = 1;
	for (let k = 1; term > sum * 1e-17; k++) {
		term *= (half * half) / (k * (n + k));
		sum += term;
	}
	const value = n < 100 && half < 100 ? sum * power(half, n) : Math.exp(log + Math.log(sum));
	return finite(x < 0 && n % 2 === 1 ? -value : value);
});
/** `x^n / n!` */
function power(x: number, n: number): number {
	let value = 1;
	for (let k = 1; k <= n; k++) value *= x / k;
	return value;
}

def('BESSELK', 'aa', (_, x, nArg) => {
	const n = order(x, nArg);
	if (x <= 0) throw E.NUM;
	/** `∫ exp(-x cosh t) cosh(m t) dt`, on which the trapezoidal rule converges very fast. */
	const integral = (m: number): number => {
		const step = 1 / 64;
		let sum = Math.exp(-x) / 2;
		for (let i = 1; ; i++) {
			const power = x * Math.cosh(i * step);
			const part = Math.exp(m * i * step - power) + Math.exp(-m * i * step - power);
			sum += part / 2;
			if (power > 40 + x && part <= sum * 1e-18) return sum * step;
		}
	};
	let below = integral(0);
	let value = integral(1);
	if (n === 0) return finite(below);
	for (let k = 1; k < n; k++) [below, value] = [value, ((2 * k) / x) * value + below];
	return finite(value);
});
