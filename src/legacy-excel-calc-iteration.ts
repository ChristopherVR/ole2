/**
 * The iterations with which Excel finds rates and yields. Their start, steps and stopping rule
 * decide the last digits of the result, so they are followed instead of a better root search.
 * Found by comparing the results of Excel 16 with the points that each method visits.
 *
 * @module legacy-excel-calc-iteration
 */

/** `base^n` by repeated squaring, or by the logarithm for a fraction. */
function power(base: number, n: number): number {
	if (!Number.isInteger(n)) return Math.exp(n * Math.log(base));
	let [result, square] = [1, base];
	for (let k = n; k > 0; k = Math.floor(k / 2)) {
		if (k % 2 === 1) result *= square;
		square *= square;
	}
	return result;
}

/** Outcome of an iteration: a root, `none` where Excel reports an error, or no answer from this rule. */
export type Root = number | 'none' | undefined;

/** Steps after which Excel gives up. */
const STEPS = 200;
/** Points this close are one point. */
const NEAR = 1e-7;

/**
 * Secant steps from two points that are 0.001 apart, until the value and the last step are both
 * below 1e-7. They may pass points that are no rate; only the result has to be one. Two equal
 * values end the steps: with a value below 1e-4 that is a root, otherwise there is none.
 * Results up to `low` are none either.
 */
function secant(f: (x: number) => number, first: number, step: (value: number) => number, low: number): Root {
	let [a, ya] = [first, f(first)];
	let b = first + step(ya);
	let yb = f(b);
	for (let i = 0; i <= STEPS; i++) {
		if (!Number.isFinite(yb)) return 'none';
		if (Math.abs(yb) < NEAR && Math.abs(b - a) < NEAR) return b > low ? b : 'none';
		if (ya === yb) {
			if (b <= low) return 'none';
			if (Math.abs(b - a) < NEAR && Math.abs(yb) < 1e-4) return b;
			// Neighbouring numbers, or a return to the start: the last bit of the values decides.
			return a !== b || i <= 3 ? undefined : 'none';
		}
		const next = b - ((b - a) * yb) / (yb - ya);
		[a, ya] = [b, yb];
		b = next;
		yb = f(b);
	}
	return 'none';
}

/** RATE: secant steps on the balance after the last period. */
export function rateRoot(n: number, payment: number, pv: number, fv: number, early: boolean, guess: number): Root {
	const f = (rate: number): number => {
		if (rate === 0) return pv + payment * n + fv;
		const grown = power(1 + rate, n);
		return pv * grown + payment * ((1 + (early ? rate : 0)) * ((grown - 1) / rate)) + fv;
	};
	if (Math.abs(f(guess)) < NEAR) return guess;
	// A rate of -100 % makes the balance zero too, but it is no answer.
	return secant(f, guess, (y) => (y > 0 ? -0.001 : 0.001), -1 + 1e-6);
}

/** Whether a rate between -99.9 % and 100 000 % turns the present value of flows to zero. */
function crosses(f: (factor: number) => number): boolean {
	let before = f(1e-3);
	for (let factor = 1e-3; factor < 1e3; factor *= 1.005) {
		const value = f(factor);
		if (value * before <= 0) return true;
		before = value;
	}
	return false;
}

/** Discount factors Excel starts from when the guess leads to no rate: that of 10 %, and 1.1. */
const OTHER_STARTS = [1 / 1.1, 1.1];
/** In a longer run the rounding of each step decides where it ends. */
const SURE = 90;

/** IRR: secant steps on the discount factor, from the guess and then from two other starts. */
export function irrRoot(given: readonly number[], guess: number): Root {
	// Periods before the first flow have no part in it.
	const flows = given.slice(Math.max(0, given.findIndex((flow) => flow !== 0)));
	let runs = 0;
	const f = (factor: number): number => {
		runs++;
		const rate = 1 / factor;
		let [total, power] = [0, 1];
		for (const flow of flows) {
			total += flow / power;
			power *= rate;
		}
		return total;
	};
	let long = false;
	for (const start of [1 / (1 + guess), ...OTHER_STARTS]) {
		runs = 0;
		const found = secant(f, start, (y) => (y > 0 ? 0.001 : -0.001), 0);
		if (found === undefined) return undefined;
		if (found !== 'none') return runs > SURE ? undefined : 1 / found - 1;
		long ||= runs > SURE;
	}
	return long && crosses(f) ? undefined : 'none';
}

/**
 * XIRR: the interval from zero to the guess, doubled until the value changes its sign, or for a
 * negative rate from the guess to zero and then to -100 %; it is then halved.
 */
export function xirrRoot(flows: readonly number[], years: readonly number[], guess: number): Root {
	const at = (rate: number): [value: number, size: number] => {
		let [value, size] = [0, 0];
		flows.forEach((flow, i) => {
			const part = flow / (1 + rate) ** years[i]!;
			value += part;
			size += Math.abs(part);
		});
		return [value, size];
	};
	const zero = at(0)[0];
	const start = guess === 0 ? 1e-5 : guess;
	let [low, high] = [0, start];
	let rising: boolean;
	if (start > 0 && zero * flows[0]! <= 0) {
		let [below, above] = [zero, at(high)[0]];
		while (below * above > 0) {
			if (high > 1e15) return 'none';
			[low, below] = [high, above];
			high *= 2;
			above = at(high)[0];
		}
		rising = above === 0 ? below < 0 : above > 0;
	} else {
		const edge = -Math.abs(start);
		if (edge <= -1) return 'none';
		const value = at(edge)[0];
		if (zero * value <= 0) {
			[low, high] = [edge, 0];
			rising = value < 0;
		} else {
			if (value * at(-1 + 1e-12)[0] > 0) return 'none';
			[low, high] = [-1, edge];
			rising = value > 0;
		}
	}
	for (let i = 0; i < 60; i++) {
		const middle = (low + high) / 2;
		const [value, size] = at(middle);
		const narrow = (high - low) / 2 <= 1e-8 * (Math.abs(middle) + 0.5);
		if (narrow && (middle > 0 || Math.abs(value) <= 1e-8 * size)) return middle;
		if (value === 0 || value > 0 === rising) high = middle;
		else low = middle;
	}
	// Next to -100 % the halving ends before the value is small enough.
	return 'none';
}

/**
 * YIELD: Newton steps from the usual estimate for a redemption of 100, until the next one is
 * below 1e-10. That last step is not made.
 */
export function yieldRoot(
	excess: (yld: number) => [value: number, slope: number],
	rate: number,
	cost: number,
	years: number,
): Root {
	const gain = 100 - cost;
	let yld = (100 * rate + gain / years) / ((cost + 100) / 2 - gain / years / 4);
	for (let i = 0; i < 100; i++) {
		const [value, slope] = excess(yld);
		const step = value / slope;
		if (!Number.isFinite(step)) return undefined;
		if (Math.abs(step) < 1e-10) return yld;
		yld -= step;
	}
	return undefined;
}
