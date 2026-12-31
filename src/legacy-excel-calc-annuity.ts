/**
 * The steps with which Excel calculates payments at a constant rate (`PMT`, `IPMT`, `PPMT`).
 * Their order decides the last digits. It was found by comparing Excel 16 with each way to
 * calculate the parts: `1 - (1 + rate)^-n` with its own logarithm and exponential function
 * for small numbers, and a division that is rounded first to 64 and then to 53 bits.
 *
 * @module legacy-excel-calc-annuity
 */
import { exp, log } from './legacy-excel-calc-rounded.js';

/** `log(1 + rate)`; for small rates by the series of the area tangent. */
function logarithm(rate: number): number {
	if (Math.abs(rate) >= 0.375) return log(1 + rate);
	const part = rate / (2 + rate);
	const square = part * part;
	let [sum, power] = [0, square];
	// Each term is at most a fifteenth of the one before.
	for (let k = 3; k < 60; k += 2) {
		const next = sum + power / k;
		if (next === sum) break;
		sum = next;
		power *= square;
	}
	return 2 * (part + part * sum);
}
/** `exp(x) - 1`, corrected for small numbers by what the logarithm makes of the rounded power. */
function exponentialLessOne(x: number): number {
	const power = exp(x);
	if (Math.abs(x) >= 1) return power - 1;
	return power === 1 ? x : ((power - 1) * x) / log(power);
}

const NUMBER = new Float64Array(1);
const BITS = new BigUint64Array(NUMBER.buffer);
/** Distance from a number to the next one, and whether its last bit is set. */
function lastBit(value: number): { unit: number; odd: boolean } {
	NUMBER[0] = value;
	return { unit: 2 ** (Number((BITS[0]! >> 52n) & 0x7ffn) - 1075), odd: (BITS[0]! & 1n) === 1n };
}
/** The part of `a * b` that is lost when it is rounded. */
function lost(a: number, b: number, product: number): number {
	const split = (value: number): [number, number] => {
		const wide = 134217729 * value;
		const high = wide - (wide - value);
		return [high, value - high];
	};
	const [[aHigh, aLow], [bHigh, bLow]] = [split(a), split(b)];
	return aLow * bLow - (product - aHigh * bHigh - aLow * bHigh - aHigh * bLow);
}
/** `a / b` rounded to 64 bits and then to 53: what comes close to the middle of two numbers goes to the even one. */
function quotient(a: number, b: number): number {
	const result = a / b;
	const inRange = (value: number): boolean => Math.abs(value) > 1e-140 && Math.abs(value) < 1e140;
	if (!inRange(a) || !inRange(b) || !inRange(result)) return result;
	const product = result * b;
	const rest = (a - product - lost(result, b, product)) / b;
	const { unit, odd } = lastBit(result);
	return odd && Math.abs(rest) >= unit * (0.5 - 2 ** -12) ? result + Math.sign(rest) * unit : result;
}

/** What a payment is made of; for a rate above -1 that is not 0. */
export interface Annuity {
	/** False when the rate and the time are too large for a number; Excel then reports an error. */
	bounded: boolean;
	/** The payment of every period. */
	payment: number;
	/** The interest in the payment of `period`. */
	interest(period: number): number;
	/** The rest of the payment of `period`. */
	principal(period: number): number;
}
/** Payments that turn `pv` into `-fv` within `n` periods, at the end of each period or at its start. */
export function annuity(rate: number, n: number, pv: number, fv: number, start: boolean): Annuity {
	const grows = logarithm(rate);
	const fallen = (periods: number): number => -exponentialLessOne(-periods * grows);
	const share = quotient(pv + fv, fallen(n));
	const factor = start ? 1 / (1 / rate + 1) : rate;
	const payment = -factor * (share - fv);
	return {
		bounded: Number.isFinite(share) && Number.isFinite(fallen(n)),
		payment,
		interest: (period) => (start && period === 1 ? 0 : -factor * (share * fallen(n - period + 1) - fv)),
		principal: (period) => (start && period === 1 ? payment : -factor * (share * exp(-(n - period + 1) * grows))),
	};
}
