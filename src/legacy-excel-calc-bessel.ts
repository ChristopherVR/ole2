/**
 * Bessel functions of the formula calculator, with the approximations that Excel uses: the
 * rational and polynomial fits of Hart and of Abramowitz and Stegun for the orders 0 and 1, and
 * recurrences for the others. They have 7 to 9 correct digits, and so have these results: they
 * equal those of Excel, two slips in the coefficients of BESSELJ included.
 *
 * @module legacy-excel-calc-bessel
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { E, finite, XlsUncalculated } from './legacy-excel-calc-values.js';

export const BESSEL: FunctionTable = new Map();
const def = definer(BESSEL);
const LIMIT = 100_000;
/** `2 / π` and phases, with the digits that Excel has. */
const TWO_OVER_PI = 0.636619772;
const [PHASE_0, PHASE_1] = [0.785398164, 2.356194491];

/** A polynomial by its coefficients, the constant first. */
function poly(y: number, coefficients: readonly number[]): number {
	let total = coefficients[coefficients.length - 1]!;
	for (let i = coefficients.length - 2; i >= 0; i--) total = coefficients[i]! + y * total;
	return total;
}

const J0 = [57568490574, -13362590354, 651619640.7, -11214424.18, 77392.33017, -184.9052456];
const J0_BELOW = [57568490411, 1029532985, 9494680.718, 59272.64853, 267.8532712, 1];
const J1 = [72362614232, -7895059235, 242396853.1, -2972611.439, 15704.4826, -30.16036606];
const J1_BELOW = [144725228442, 2300535178, 18583304.74, 99447.43394, 376.9991397, 1];
const Y0 = [-2957821389, 7062834065, -512359803.6, 10879881.29, -86327.92757, 228.4622733];
const Y0_BELOW = [40076544269, 745249964.8, 7189466.438, 47447.2647, 226.1030244, 1];
const Y1 = [-0.4900604943e13, 0.127527439e13, -0.5153438139e11, 0.7349264551e9, -0.4237922726e7, 0.8511937935e4];
const Y1_BELOW = [0.249958057e14, 0.4244419664e12, 0.3733650367e10, 0.2245904002e8, 0.102042605e6, 0.3549632885e3, 1];
const P0 = [1, -0.1098628627e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6];
const Q0 = [-0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934945152e-7];
const P1 = [1, 0.183105e-2, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6];
const Q1 = [0.04687499995, -0.2002690873e-3, 0.8449199096e-5, -0.88228987e-6, 0.105787412e-6];
// BESSELJ of Excel has two digits of the second coefficient swapped, another last coefficient,
// and one coefficient twice. BESSELY has the published ones.
const P0_J = [1, -0.1098628267e-2, 0.2734510407e-4, -0.2073370639e-5, 0.2093887211e-6];
const Q0_J = [-0.1562499995e-1, 0.1430488765e-3, -0.6911147651e-5, 0.7621095161e-6, -0.934935152e-7];
const P1_J = [1, 0.183105e-2, -0.3516396496e-4, -0.3516396496e-4, 0.2457520174e-5, -0.240337019e-6];
const I0 = [1, 3.5156229, 3.0899424, 1.2067492, 0.2659732, 0.360768e-1, 0.45813e-2];
const I0_FAR = [
	0.39894228, 0.1328592e-1, 0.225319e-2, -0.157565e-2, 0.916281e-2, -0.2057706e-1, 0.2635537e-1, -0.1647633e-1,
	0.392377e-2,
];
const I1 = [0.5, 0.87890594, 0.51498869, 0.15084934, 0.2658733e-1, 0.301532e-2, 0.32411e-3];
const I1_FAR = [
	0.39894228, -0.3988024e-1, -0.362018e-2, 0.163801e-2, -0.1031555e-1, 0.2282967e-1, -0.2895312e-1, 0.1787654e-1,
	-0.420059e-2,
];
const K0 = [-0.57721566, 0.4227842, 0.23069756, 0.348859e-1, 0.262698e-2, 0.1075e-3, 0.74e-5];
const K0_FAR = [1.25331414, -0.7832358e-1, 0.2189568e-1, -0.1062446e-1, 0.587872e-2, -0.25154e-2, 0.53208e-3];
const K1 = [1, 0.15443144, -0.67278579, -0.18156897, -0.1919402e-1, -0.110404e-2, -0.4686e-4];
const K1_FAR = [1.25331414, 0.23498619, -0.365562e-1, 0.1504268e-1, -0.780353e-2, 0.325614e-2, -0.68245e-3];

function j0(x: number): number {
	if (x < 8) return poly(x * x, J0) / poly(x * x, J0_BELOW);
	const [z, phase] = [8 / x, x - PHASE_0];
	return Math.sqrt(TWO_OVER_PI / x) * (Math.cos(phase) * poly(z * z, P0_J) - z * Math.sin(phase) * poly(z * z, Q0_J));
}
function j1(x: number): number {
	if (x < 8) return (x * poly(x * x, J1)) / poly(x * x, J1_BELOW);
	const [z, phase] = [8 / x, x - PHASE_1];
	return Math.sqrt(TWO_OVER_PI / x) * (Math.cos(phase) * poly(z * z, P1_J) - z * Math.sin(phase) * poly(z * z, Q1));
}
function y0(x: number): number {
	if (x < 8) return poly(x * x, Y0) / poly(x * x, Y0_BELOW) + TWO_OVER_PI * j0(x) * Math.log(x);
	const [z, phase] = [8 / x, x - PHASE_0];
	return Math.sqrt(TWO_OVER_PI / x) * (Math.sin(phase) * poly(z * z, P0) + z * Math.cos(phase) * poly(z * z, Q0));
}
function y1(x: number): number {
	if (x < 8)
		return (x * poly(x * x, Y1)) / poly(x * x, Y1_BELOW) + TWO_OVER_PI * (j1(x) * Math.log(x) - 1 / x);
	const [z, phase] = [8 / x, x - PHASE_1];
	return Math.sqrt(TWO_OVER_PI / x) * (Math.sin(phase) * poly(z * z, P1) + z * Math.cos(phase) * poly(z * z, Q1));
}
const i0 = (x: number): number =>
	x < 3.75 ? poly((x / 3.75) ** 2, I0) : (Math.exp(x) / Math.sqrt(x)) * poly(3.75 / x, I0_FAR);
const i1 = (x: number): number =>
	x < 3.75 ? x * poly((x / 3.75) ** 2, I1) : (Math.exp(x) / Math.sqrt(x)) * poly(3.75 / x, I1_FAR);
const k0 = (x: number): number =>
	x <= 2
		? -Math.log(x / 2) * i0(x) + poly((x * x) / 4, K0)
		: (Math.exp(-x) / Math.sqrt(x)) * poly(2 / x, K0_FAR);
const k1 = (x: number): number =>
	x <= 2
		? Math.log(x / 2) * i1(x) + (1 / x) * poly((x * x) / 4, K1)
		: (Math.exp(-x) / Math.sqrt(x)) * poly(2 / x, K1_FAR);

/** Order `n` from the orders 0 and 1, `sign` that of the order before the last. */
function upward(x: number, n: number, zero: number, one: number, sign: 1 | -1): number {
	if (n === 0) return zero;
	let [below, value] = [zero, one];
	for (let k = 1; k < n; k++) [below, value] = [value, k * (2 / x) * value + sign * below];
	return value;
}

function order(n: number): number {
	const whole = Math.trunc(n);
	if (whole < 0) throw E.NUM;
	if (whole > LIMIT) throw new XlsUncalculated('calculation-too-large');
	return whole;
}
/** The sines and cosines of Excel end here. */
const angle = (x: number): number => {
	if (Math.abs(x) >= 2 ** 27) throw E.NUM;
	return x;
};
const odd = (x: number, n: number, value: number): number => finite(x < 0 && n % 2 === 1 ? -value : value);

def('BESSELJ', 'aa', (_, x, nArg) => {
	const n = order(nArg);
	if (x === 0) return n === 0 ? 1 : 0;
	const size = Math.abs(angle(x));
	if (n < 2) return odd(x, n, n === 0 ? j0(size) : j1(size));
	if (size > n) return odd(x, n, upward(size, n, j0(size), j1(size), -1));
	// Downward from a higher order, scaled by the sum of the even ones.
	let [above, value, found, sum] = [0, 1, 0, 0];
	for (let k = 2 * Math.trunc((n + Math.trunc(Math.sqrt(40 * n))) / 2), even = false; k > 0; k--, even = !even) {
		[above, value] = [value, k * (2 / size) * value - above];
		if (Math.abs(value) > 1e10) {
			value *= 1e-10;
			above *= 1e-10;
			found *= 1e-10;
			sum *= 1e-10;
		}
		if (even) sum += value;
		if (k === n) found = above;
	}
	return odd(x, n, found / (2 * sum - value));
});

def('BESSELY', 'aa', (_, x, nArg) => {
	const n = order(nArg);
	if (x <= 0) throw E.NUM;
	return finite(upward(x, n, y0(angle(x)), y1(x), -1));
});

def('BESSELI', 'aa', (_, x, nArg) => {
	const n = order(nArg);
	if (x === 0) return n === 0 ? 1 : 0;
	const size = Math.abs(x);
	if (n < 2) return odd(x, n, n === 0 ? i0(size) : i1(size));
	let [above, value, found] = [0, 1, 0];
	for (let k = 2 * (n + Math.trunc(Math.sqrt(40 * n))); k > 0; k--) {
		[above, value] = [value, above + k * (2 / size) * value];
		if (Math.abs(value) > 1e10) {
			value *= 1e-10;
			above *= 1e-10;
			found *= 1e-10;
		}
		if (k === n) found = above;
	}
	return odd(x, n, found * (i0(size) / value));
});

def('BESSELK', 'aa', (_, x, nArg) => {
	const n = order(nArg);
	if (x <= 0) throw E.NUM;
	const value = finite(upward(x, n, k0(x), k1(x), 1));
	return value < 2.2250738585072014e-308 ? 0 : value;
});
