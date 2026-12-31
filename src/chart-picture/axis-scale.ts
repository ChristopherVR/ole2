/**
 * Limits, steps and positions of value axes.
 *
 * @module chart-picture/axis-scale
 */

import type { XlsChartAxis } from '../legacy-excel-chart-read.js';

/** Most steps of an axis whose limits are automatic. */
const MOST_STEPS = 10;
export interface ScaleRoom {
	/** Length of the axis, and the least distance between two of its labels. */
	room: number;
	spacing: number;
	/** Shares of a whole end at 100%, and 3-D charts at a step that their data reach. */
	exact?: boolean;
	/** Steps are counted over the data and not over the whole axis. */
	bare?: boolean;
	/** Bubbles take room beyond their middles. */
	bubbles?: boolean;
}

/** The limits and the step Excel chooses for data from `low` to `high`, with those that are set. */
export function niceScale(low: number, high: number, axis: XlsChartAxis | undefined, { room, spacing, exact = false, bare = false, bubbles = false }: ScaleRoom): { min: number; max: number; step: number } {
	let bottom = Math.min(low, high);
	let top = Math.max(low, high);
	if (!Number.isFinite(bottom) || !Number.isFinite(top)) [bottom, top] = [0, 1];
	if (axis?.logarithmic) {
		const power = (value: number, round: (x: number) => number): number => 10 ** round(Math.log10(value) - (round === Math.ceil ? 1e-9 : -1e-9));
		const min = axis.min && axis.min > 0 ? axis.min : power(bottom > 0 ? Math.min(bottom, 1) : 1, Math.floor);
		const max = axis.max && axis.max > min ? axis.max : Math.max(min * 10, power(Math.max(top, 1), Math.ceil));
		return { min, max, step: 10 };
	}
	if (bottom === top && top === 0) top = 1;
	// The axis starts at zero unless all values are close together, and then half their spread before them.
	const close = top !== bottom && (top - bottom) / Math.max(Math.abs(top), Math.abs(bottom)) <= 1 / 6;
	const spread = top - bottom;
	const pad = exact ? 0 : 0.05;
	let [first, last] = [bottom - spread * pad, top + spread * pad];
	if (bottom >= 0) [first, last] = close ? [bottom - spread / 2, last] : [0, top + top * pad];
	else if (top <= 0) [first, last] = close ? [first, top + spread / 2] : [bottom + bottom * pad, 0];
	if (bubbles) {
		if (top > 0 || first < 0) last = top + spread * 0.2;
		if (bottom < 0 || bottom - spread * 0.2 < 0) first = bottom - spread * 0.2;
	}
	[first, last] = [axis?.min ?? first, axis?.max ?? last];
	const span = Math.max(Math.abs(last - first), Number.MIN_VALUE * 1e10);
	const most = Math.max(first < 0 && last > 0 ? 2 : 1, Math.min(MOST_STEPS, Math.floor(room / spacing)));
	const down = (step: number): number => axis?.min ?? Math.floor(first / step + 1e-9) * step;
	const up = (step: number): number => axis?.max ?? Math.ceil(last / step - 1e-9) * step;
	let step = axis?.majorUnit;
	for (let power = Math.floor(Math.log10(span / most)), tries = 0; !step && tries < 6; power++, tries++)
		step = [1, 2, 5].map((factor) => factor * 10 ** power).find((size) => (bare ? (span / size) * spacing <= room && span / size <= MOST_STEPS : (up(size) - down(size)) / size <= most + 1e-6));
	step ??= span;
	const [min, max] = [down(step), up(step)];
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
	/** Distance between two small marks. */
	get minorStep(): number {
		return this.axis?.minorUnit ?? this.step / 5;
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
