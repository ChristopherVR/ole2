/**
 * Limits, steps and positions of value axes.
 *
 * @module chart-picture/axis-scale
 */

import type { XlsChartAxis } from '../legacy-excel-chart-read.js';

/** Round limits and a step for a scale that covers `low` to `high`. */
export function niceScale(low: number, high: number, axis: XlsChartAxis | undefined, room: number, percent = false): { min: number; max: number; step: number } {
	let bottom = Math.min(low, high);
	let top = Math.max(low, high);
	if (!Number.isFinite(bottom) || !Number.isFinite(top)) [bottom, top] = [0, 1];
	if (axis?.logarithmic) {
		const power = (value: number, round: (x: number) => number): number => 10 ** round(Math.log10(value) - (round === Math.ceil ? 1e-9 : -1e-9));
		const min = axis.min && axis.min > 0 ? axis.min : power(bottom > 0 ? Math.min(bottom, 1) : 1, Math.floor);
		const max = axis.max && axis.max > min ? axis.max : Math.max(min * 10, power(Math.max(top, 1), Math.ceil));
		return { min, max, step: 10 };
	}
	// Bars start at zero unless all values are close together.
	if (bottom > 0 && top - bottom > top / 6) bottom = 0;
	if (top < 0 && top - bottom > -bottom / 6) top = 0;
	if (bottom === top) {
		if (top > 0) bottom = 0;
		else if (top < 0) top = 0;
		else top = 1;
	}
	const [first, last] = [axis?.min ?? bottom, axis?.max ?? top];
	const span = Math.max(Math.abs(last - first), Number.MIN_VALUE * 1e10);
	const raw = span / Math.max(2, Math.min(10, Math.floor(room / 24)));
	const power = 10 ** Math.floor(Math.log10(raw));
	const step = axis?.majorUnit ?? ([1, 2, 5, 10].find((factor) => factor * power >= raw * 0.999) ?? 10) * power;
	// Shares of a whole end at 100%.
	const pad = percent ? 0 : (last - first) * 0.05;
	const min = axis?.min ?? (first === 0 ? 0 : Math.floor((first - (first < 0 ? pad : 0)) / step) * step);
	const max = axis?.max ?? (last === 0 ? 0 : Math.ceil((last + pad) / step - 1e-9) * step);
	return { min, max: max > min ? max : min + step, step };
}

export class Scale {
	readonly min: number;
	readonly max: number;
	readonly step: number;
	readonly #log: boolean;
	constructor(
		range: { min: number; max: number; step: number },
		readonly axis: XlsChartAxis | undefined,
	) {
		({ min: this.min, max: this.max, step: this.step } = range);
		this.#log = axis?.logarithmic === true;
	}
	/** Position from 0 to 1. */
	at(value: number): number {
		const map = (x: number): number => (this.#log ? Math.log10(Math.max(x, Number.MIN_VALUE)) : x);
		const share = (map(value) - map(this.min)) / (map(this.max) - map(this.min));
		const bounded = Math.max(0, Math.min(1, share || 0));
		return this.axis?.reversed ? 1 - bounded : bounded;
	}
	/** Whether a value lies on the scale, give or take a rounding error. */
	holds(value: number): boolean {
		const slack = (this.max - this.min) * 1e-6;
		return value >= this.min - slack && value <= this.max + slack;
	}
	get crossing(): number {
		const at = this.axis?.crossesAt;
		return at === 'max' ? this.max : Math.max(this.min, Math.min(this.max, at ?? (this.#log ? this.min : 0)));
	}
	*ticks(step = this.step): Generator<number> {
		if (this.#log) {
			for (let value = this.min, i = 0; value <= this.max * 1.0001 && i < 400; value *= 10, i++) yield value;
			return;
		}
		for (let i = 0; i <= 200; i++) {
			const value = this.min + step * i;
			if (value > this.max + step * 1e-6) return;
			// Steps such as 0.1 do not add up exactly.
			yield Number(value.toPrecision(12));
		}
	}
}
