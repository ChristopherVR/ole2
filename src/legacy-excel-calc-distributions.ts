/**
 * Special functions and probability distributions for the formula calculator:
 * the gamma and beta functions, their incomplete forms and inverses.
 *
 * Densities are formed from the deviance and Stirling error of their arguments
 * instead of differences of large logarithms, which keeps close to full double
 * precision over the whole range.
 *
 * @module legacy-excel-calc-distributions
 */
import { E, XlsUncalculated } from './legacy-excel-calc-values.js';

const HALF_LOG_2PI = 0.5 * Math.log(2 * Math.PI);
/** Longest series or fraction before a result is given up. */
const MAX_TERMS = 200000;
const EPSILON = 2 ** -53;

/** Remainder of Stirling's formula for `log(Gamma(x + 1))`, from the Bernoulli numbers. */
function stirlingError(x: number): number {
	if (x >= 15) {
		const s = 1 / (x * x);
		return (
			(1 / 12 -
				(1 / 360 -
					(1 / 1260 - (1 / 1680 - (1 / 1188 - (691 / 360360 - s / 156) * s) * s) * s) * s) *
					s) /
			x
		);
	}
	// error(x) - error(x + 1) = (x + 1/2) log(1 + 1/x) - 1
	let total = 0;
	let at = x;
	if (at === 0) return Infinity;
	for (; at < 15; at++) total += (at + 0.5) * Math.log1p(1 / at) - 1;
	return total + stirlingError(at);
}

/** `x log(x / m) + m - x` without cancellation near `x = m`. */
function deviance(x: number, m: number): number {
	if (x === 0) return m;
	if (Math.abs(x - m) < 0.1 * (x + m)) {
		const v = (x - m) / (x + m);
		let total = (x - m) * v;
		let term = 2 * x * v;
		for (let j = 1; j < 1000; j++) {
			term *= v * v;
			const next = total + term / (2 * j + 1);
			if (next === total) return next;
			total = next;
		}
	}
	return x * Math.log(x / m) + m - x;
}

export function logGamma(x: number): number {
	if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - logGamma(1 - x);
	let shift = 1;
	let at = x;
	while (at < 15) shift *= at++;
	return (at - 0.5) * Math.log(at) - at + HALF_LOG_2PI + stirlingError(at) - Math.log(shift);
}

export function gamma(x: number): number {
	if (Number.isInteger(x) && x > 0) return factorial(x - 1);
	if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gamma(1 - x));
	if (x > 172) return Infinity;
	let shift = 1;
	let at = x;
	while (at < 15) shift *= at++;
	const half = at ** ((at - 0.5) / 2);
	return (half * (half * Math.exp(-at)) * Math.sqrt(2 * Math.PI) * Math.exp(stirlingError(at))) / shift;
}

const FACTORIALS = [1];
export function factorial(n: number): number {
	if (n > 170) return Infinity;
	while (FACTORIALS.length <= n) {
		// The double nearest to the exact product.
		let exact = 1n;
		for (let i = 2n; i <= BigInt(FACTORIALS.length); i++) exact *= i;
		FACTORIALS.push(Number(exact));
	}
	return FACTORIALS[n]!;
}

export function combinations(n: number, k: number): number {
	const count = Math.min(k, n - k);
	if (count < 0) return 0;
	if (count > 100000) return Infinity;
	let result = 1;
	for (let i = 1; i <= count && Number.isFinite(result); i++) {
		const next = (result * (n - count + i)) / i;
		result = next < 2 ** 53 ? Math.round(next) : next;
	}
	return result;
}

/** `m^x e^-m / Gamma(x + 1)`, also for fractional `x`. */
export function poissonDensity(x: number, m: number): number {
	if (m === 0) return x === 0 ? 1 : 0;
	if (x === 0) return Math.exp(-m);
	if (x < 1e-8) return Math.exp(-m + x * Math.log(m) - logGamma(x + 1));
	return Math.exp(-stirlingError(x) - deviance(x, m)) / Math.sqrt(2 * Math.PI * x);
}

/** Binomial density with fractional arguments allowed. */
export function binomialDensity(x: number, n: number, p: number, q = 1 - p): number {
	if (x < 0 || x > n) return 0;
	if (p === 0) return x === 0 ? 1 : 0;
	if (q === 0) return x === n ? 1 : 0;
	if (x === 0) return Math.exp(p < 0.1 ? n * Math.log1p(-p) : n * Math.log(q));
	if (x === n) return Math.exp(n * Math.log(p));
	const log =
		stirlingError(n) -
		stirlingError(x) -
		stirlingError(n - x) -
		deviance(x, n * p) -
		deviance(n - x, n * q);
	return Math.exp(log) * Math.sqrt(n / (2 * Math.PI * x * (n - x)));
}

/** Regularized incomplete gamma functions: lower and upper tail. */
export function gammaTails(a: number, x: number): { lower: number; upper: number } {
	if (x <= 0) return { lower: 0, upper: 1 };
	if (x === Infinity) return { lower: 1, upper: 0 };
	const front = poissonDensity(a, x);
	if (x < a + 1) {
		let term = 1;
		let total = 1;
		for (let n = 1; ; n++) {
			term *= x / (a + n);
			total += term;
			if (term < total * EPSILON) break;
			if (n > MAX_TERMS) throw new XlsUncalculated('no-convergence');
		}
		const lower = Math.min(1, front * total);
		return { lower, upper: 1 - lower };
	}
	// Continued fraction for the upper tail; front * a / x is x^a e^-x / Gamma(a) / x.
	const tiny = 1e-300;
	let b = x + 1 - a;
	let c = 1 / tiny;
	let d = 1 / b;
	let h = d;
	for (let i = 1; ; i++) {
		const an = -i * (i - a);
		b += 2;
		d = an * d + b;
		if (Math.abs(d) < tiny) d = tiny;
		c = b + an / c;
		if (Math.abs(c) < tiny) c = tiny;
		d = 1 / d;
		const step = d * c;
		h *= step;
		if (Math.abs(step - 1) < 4 * EPSILON) break;
		if (i > MAX_TERMS) throw new XlsUncalculated('no-convergence');
	}
	const upper = Math.min(1, front * a * h);
	return { lower: 1 - upper, upper };
}

/** Regularized incomplete beta function and its complement. */
export function betaTails(a: number, b: number, x: number, y = 1 - x): { lower: number; upper: number } {
	if (x <= 0) return { lower: 0, upper: 1 };
	if (y <= 0) return { lower: 1, upper: 0 };
	if (x > (a + 1) / (a + b + 2)) {
		const { lower, upper } = betaFraction(b, a, y, x);
		return { lower: upper, upper: lower };
	}
	return betaFraction(a, b, x, y);
}
function betaFraction(a: number, b: number, x: number, y: number): { lower: number; upper: number } {
	// x^a y^b / (a B(a, b)) as a binomial density.
	const front = binomialDensity(a, a + b, x, y) * (b / (a + b));
	const tiny = 1e-300;
	let c = 1;
	let d = 1 - ((a + b) * x) / (a + 1);
	if (Math.abs(d) < tiny) d = tiny;
	d = 1 / d;
	let h = d;
	for (let m = 1; ; m++) {
		const even = (m * (b - m) * x) / ((a + 2 * m - 1) * (a + 2 * m));
		d = 1 + even * d;
		if (Math.abs(d) < tiny) d = tiny;
		c = 1 + even / c;
		if (Math.abs(c) < tiny) c = tiny;
		d = 1 / d;
		h *= d * c;
		const odd = (-(a + m) * (a + b + m) * x) / ((a + 2 * m) * (a + 2 * m + 1));
		d = 1 + odd * d;
		if (Math.abs(d) < tiny) d = tiny;
		c = 1 + odd / c;
		if (Math.abs(c) < tiny) c = tiny;
		d = 1 / d;
		const step = d * c;
		h *= step;
		if (Math.abs(step - 1) < 4 * EPSILON) break;
		if (m > MAX_TERMS) throw new XlsUncalculated('no-convergence');
	}
	const lower = Math.min(1, front * h);
	return { lower, upper: 1 - lower };
}

export function erf(x: number): number {
	return Math.sign(x) * gammaTails(0.5, x * x).lower;
}
export function erfc(x: number): number {
	const { lower, upper } = gammaTails(0.5, x * x);
	return x >= 0 ? upper : 1 + lower;
}

/** `1 / √(2π)`. */
export const NORMAL = 1 / Math.sqrt(2 * Math.PI);
export const normalDensity = (z: number): number => Math.exp((-z * z) / 2) * NORMAL;
export function normalCdf(z: number): number {
	const { lower, upper } = gammaTails(0.5, (z * z) / 2);
	return z < 0 ? upper / 2 : 0.5 + lower / 2;
}

/**
 * Solve `tail(x) = p` on an interval for a monotonic function by bisection
 * narrowed with secant steps, down to neighbouring doubles.
 */
export function solve(tail: (x: number) => number, p: number, from: number, to: number): number {
	let [a, b] = [from, to];
	let fa = tail(a) - p;
	let fb = tail(b) - p;
	if (fa === 0) return a;
	if (fb === 0) return b;
	if (fa * fb > 0) throw E.NUM;
	for (let i = 0; i < 400; i++) {
		// Illinois step, with bisection every third time to guarantee progress.
		let x = i % 3 === 2 ? (a + b) / 2 : (a * fb - b * fa) / (fb - fa);
		if (!(x > Math.min(a, b) && x < Math.max(a, b))) x = (a + b) / 2;
		if (x === a || x === b) break;
		const fx = tail(x) - p;
		if (fx === 0) return x;
		if (fx * fb < 0) {
			a = b;
			fa = fb;
		} else fa /= 2;
		b = x;
		fb = fx;
		if (Math.abs(a - b) <= Math.abs(b) * 2 * EPSILON) break;
	}
	return b;
}

/** Upper bound where an increasing function passes `p`, by doubling. */
export function bracket(tail: (x: number) => number, p: number, start: number): number {
	const rising = tail(0) < p;
	let at = start;
	for (let i = 0; i < 1100; i++, at *= 2) if (rising ? tail(at) >= p : tail(at) <= p) return at;
	throw E.NUM;
}

export function normalInverse(p: number): number {
	if (p <= 0 || p >= 1) throw E.NUM;
	if (p === 0.5) return 0;
	// The smaller tail keeps its relative precision.
	const q = Math.min(p, 1 - p);
	let z = solve(normalCdf, q, -40, 0);
	z -= (normalCdf(z) - q) / normalDensity(z);
	return p < 0.5 ? z : -z;
}

/** Student's t: probability of exceeding `t`. */
export function studentUpper(t: number, df: number): number {
	const { lower } = betaTails(df / 2, 0.5, df / (df + t * t), (t * t) / (df + t * t));
	return t >= 0 ? lower / 2 : 1 - lower / 2;
}
export function studentDensity(t: number, df: number): number {
	return (
		(Math.exp(logGamma((df + 1) / 2) - logGamma(df / 2)) / Math.sqrt(df * Math.PI)) *
		(1 + (t * t) / df) ** (-(df + 1) / 2)
	);
}
/** `t` exceeded with probability `q` (at most one half). */
export function studentUpperInverse(q: number, df: number): number {
	if (q === 0.5) return 0;
	const tail = (t: number): number => studentUpper(t, df);
	return solve(tail, q, 0, bracket(tail, q, 1));
}

export function fTails(x: number, d1: number, d2: number): { lower: number; upper: number } {
	if (x <= 0) return { lower: 0, upper: 1 };
	const total = d1 * x + d2;
	return betaTails(d1 / 2, d2 / 2, (d1 * x) / total, d2 / total);
}
