/**
 * The exponential function and the logarithm, rounded to the nearest number. `Math.exp` and
 * `Math.log` differ between JavaScript engines in the last digit; those that Excel uses are
 * nearly always the nearest number.
 *
 * @module legacy-excel-calc-rounded
 */

/** A number and what is missing from it. */
type Pair = readonly [high: number, low: number];
const LN2: Pair = [0.6931471805599453, 2.3190468138462996e-17];

const sum = (a: number, b: number): Pair => {
	const high = a + b;
	const part = high - a;
	return [high, a - (high - part) + (b - part)];
};
const product = (a: number, b: number): Pair => {
	const split = (value: number): Pair => {
		const wide = 134217729 * value;
		const high = wide - (wide - value);
		return [high, value - high];
	};
	const [[aHigh, aLow], [bHigh, bLow]] = [split(a), split(b)];
	const high = a * b;
	return [high, aLow * bLow - (high - aHigh * bHigh - aLow * bHigh - aHigh * bLow)];
};
const add = (a: Pair, b: Pair): Pair => {
	const [high, low] = sum(a[0], b[0]);
	return sum(high, low + a[1] + b[1]);
};
const multiply = (a: Pair, b: Pair): Pair => {
	const [high, low] = product(a[0], b[0]);
	return sum(high, low + a[0] * b[1] + a[1] * b[0]);
};

/** `exp(x)` over `2^power`, to about 100 bits, for `x` within -700 to 700. */
function exponential(x: number): { value: Pair; power: number } {
	const power = Math.round(x / LN2[0]);
	const rest = add([x, 0], multiply([-power, 0], LN2));
	const small: Pair = [rest[0] / 256, rest[1] / 256];
	let value: Pair = [1, 0];
	for (let k = 10; k > 0; k--) {
		const [high, low] = multiply(small, value);
		const share = high / k;
		const [back, lost] = product(share, k);
		value = add([1, 0], [share, (high - back - lost + low) / k]);
	}
	for (let k = 0; k < 8; k++) value = multiply(value, value);
	return { value, power };
}

/** `exp(x)`, rounded to the nearest number. */
export function exp(x: number): number {
	if (!(Math.abs(x) < 700)) return Math.exp(x);
	const { value, power } = exponential(x);
	return (value[0] + value[1]) * 2 ** power;
}
/** The natural logarithm, rounded to the nearest number. */
export function log(x: number): number {
	const near = Math.log(x);
	if (!(Math.abs(near) < 700) || near === 0) return near;
	const { value, power } = exponential(near);
	const scaled = x / 2 ** power;
	return near + (scaled - value[0] - value[1]) / value[0];
}
/** `exp(x) - 1` as Excel calculates it: corrected for small numbers by what the logarithm makes of the rounded power. */
export function exponentialLessOne(x: number): number {
	const power = exp(x);
	if (Math.abs(x) >= 1) return power - 1;
	return power === 1 ? x : ((power - 1) * x) / log(power);
}
