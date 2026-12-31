/**
 * How Excel finds the length of a season (`FORECAST.ETS.SEASONALITY`, and the
 * forecasts that are not told one). It looks at the values less the straight
 * line through them in two ways:
 *
 * - The strengths of all waves that fit a whole number of times into the series.
 *   One that stands out gives the length.
 * - How alike the series is to itself moved by some steps, near the lengths of the
 *   stronger waves. A clear hill there wins over the first way.
 *
 * All of the first way is known. Of the second, known is which hills Excel looks at:
 * their top is the most alike place of a range, ends included, at least 0.45 alike and
 * not longer than two fifths of the series. The answer was always one of these tops or
 * the wave. Which of them is known when the strongest wave leads to the most alike top
 * and that one is clear. In other cases {@link seasonLength} gives `undefined`.
 *
 * @module legacy-excel-smoothing-season
 */
import { lineSlope, mean } from './legacy-excel-smoothing.js';

/** Longest series whose seasons were compared with Excel. */
const LONGEST = 1000;
/** From this likeness on, Excel sees a series as repeating. */
const ALIKE = 0.45;
/** Two places whose likeness differs less than this can both be the one Excel takes. */
const NEAR = 0.02;
const nearest = (value: number): number => Math.floor(value + 0.5 + 1e-9);
const nearestBelow = (value: number): number => Math.ceil(value - 0.5 - 1e-9);

/** Strength of the waves that fit 1, 2, 3... times, with the ends of the series faded. */
function strengths(rest: readonly number[]): number[] {
	const count = rest.length;
	const ends = Math.floor(count / 10);
	const faded = rest.map((value, i) => {
		const place = Math.min(i, count - 1 - i);
		return place < ends ? value * 0.5 * (1 - Math.cos((Math.PI * (2 * place + 1)) / (2 * ends))) : value;
	});
	return Array.from({ length: Math.floor(count / 2) }, (_, k) => {
		let [across, up] = [0, 0];
		faded.forEach((value, i) => {
			const angle = (2 * Math.PI * (((k + 1) * i) % count)) / count;
			across += value * Math.cos(angle);
			up += value * Math.sin(angle);
		});
		return across * across + up * up;
	});
}

/** Likeness of the series to itself, by the number of steps it is moved. */
function likeness(rest: readonly number[]): number[] {
	const count = rest.length;
	const all = rest.reduce((sum, value) => sum + value * value, 0);
	return Array.from({ length: count - 1 }, (_, lag) => {
		let sum = 0;
		for (let i = lag; i < count; i++) sum += rest[i]! * rest[i - lag]!;
		return (sum / all) * (count / (count - lag));
	});
}

/** The length of the wave that stands out, 0 for none. */
function strongest(waves: readonly number[], count: number, longest: number): number {
	const order = waves.map((_, k) => k).sort((a, b) => waves[b]! - waves[a]!);
	const [first, second] = [waves[order[0]!]!, waves[order[1]!] ?? 0];
	const length = nearestBelow(count / (order[0]! + 1));
	if (length < 2 || length > longest) return 0;
	if (length < 6) return first >= (2 - 3 / count) * second ? length : 0;
	return first >= mean(waves) + 2.5 * deviation(waves) ? length : 0;
}
/** Excel takes the wave that never repeats for one of strength 0 here, but does not count it. */
function deviation(waves: readonly number[]): number {
	const average = mean(waves);
	return Math.sqrt(waves.reduce((sum, value) => sum + (value - average) ** 2, average ** 2) / (waves.length - 1));
}

/** Slope and mean squared distance of the line through some values at `lags`. */
function line(alike: readonly number[], lags: readonly number[]): { slope: number; distance: number } {
	const values = lags.map((lag) => alike[lag]!);
	const [middle, average] = [mean(lags), mean(values)];
	const slope = lags.reduce((sum, lag, i) => sum + (lag - middle) * (values[i]! - average), 0) / lags.reduce((sum, lag) => sum + (lag - middle) ** 2, 0);
	return { slope, distance: mean(values.map((value, i) => (value - average - slope * (lags[i]! - middle)) ** 2)) };
}
const range = (from: number, to: number): number[] => Array.from({ length: Math.max(0, to - from + 1) }, (_, i) => from + i);

/** How far the likeness goes up and down again within `from` to `to`; the smaller of both, `undefined` for a short range. */
function hill(alike: readonly number[], from: number, to: number): number | undefined {
	const around = [...range(Math.max(2, from - 3), from - 1), ...range(to - 1, Math.min(to + 1, alike.length - 1))];
	const level = line(alike, around).slope;
	let best: { distance: number; height: number } | undefined;
	for (let top = from + 2; top <= to - 2; top++) {
		const [left, right] = [line(alike, range(from, top)), line(alike, range(top, to))];
		const distance = left.distance + right.distance;
		if (!best || distance < best.distance) best = { distance, height: Math.min(left.slope - level, level - right.slope) };
	}
	return best?.height;
}

/** The season Excel finds in a series, 0 for none; `undefined` when that is not known. */
export function seasonLength(values: readonly number[]): number | undefined {
	const count = values.length;
	if (count < 5) return 0;
	if (count > LONGEST) return undefined;
	const [slope, average, middle] = [lineSlope(values), mean(values), (count - 1) / 2];
	const rest = values.map((value, i) => value - average - slope * (i - middle));
	const scale = Math.max(...values.map(Math.abs));
	if (Math.max(...rest.map(Math.abs)) <= 1e-12 * scale) return undefined;

	const longest = Math.floor((2 * count) / 5);
	const waves = strengths(rest);
	const alike = likeness(rest);
	const wave = strongest(waves, count, longest);
	const [average_, spread] = [mean(waves), deviation(waves)];
	const places = waves
		.map((strength, k) => ({ length: nearest(count / (k + 1)), strength }))
		.filter(({ length, strength }) => strength >= average_ && length >= 4 && length <= longest)
		.sort((a, b) => b.strength - a.strength)
		.map(({ length, strength }) => {
			const from = Math.max(2, nearest((length * count) / (count + length)) - 1);
			const to = Math.min(alike.length - 1, nearest((length * count) / (count - length)) + 1);
			const top = range(from, to).reduce((a, b) => (alike[b]! > alike[a]! ? b : a));
			const others = range(from, to).filter((lag) => lag !== top);
			const next = others.reduce((most, lag) => Math.max(most, alike[lag]!), -Infinity);
			// A top at an end can also stand for the best place within the range.
			const inner = to - from > 1 ? range(from + 1, to - 1).reduce((a, b) => (alike[b]! > alike[a]! ? b : a)) : top;
			return { from, to, top, inner, next, strength: (strength - average_) / spread };
		})
		.filter(({ top }) => alike[top]! >= ALIKE);
	const hints = places.filter(({ top }) => top <= longest);
	// Excel takes one of these hills, or the wave.
	if (hints.every(({ top, inner }) => top === wave && (inner === top || alike[inner]! < ALIKE))) return wave;

	const first = hints[0]!;
	if (places.some(({ top }) => alike[top]! > alike[first.top]!) || alike[first.top]! - first.next < NEAR) return undefined;
	const isStrongest = Math.max(...waves) <= average_ + first.strength * spread * (1 + 1e-9);
	return (isStrongest && isClear(alike, first, count, wave)) || isTold(alike, first, count, wave, isStrongest) ? first.top : undefined;
}

interface Hint {
	from: number;
	to: number;
	top: number;
	strength: number;
}
/** Whether the likeness rises to its top and falls after it so clearly that Excel always takes it. */
function isClear(alike: readonly number[], { from, to, top, strength }: Hint, count: number, wave: number): boolean {
	const inside = Math.min(top - from, to - top);
	if (count < 14 || strength < 1.5 || inside < 1) return false;
	const height = Math.min(line(alike, range(from, Math.max(from + 1, top - 1))).slope, -line(alike, range(top + 1, Math.max(top + 2, to))).slope);
	// A short range is judged by one step more.
	if (inside === 2 && line(alike, range(top + 1, Math.min(alike.length - 1, to + 1))).slope > -0.1) return false;
	const high = alike[top]!;
	if (inside >= 3) return height >= 0.12 || (height >= 0.08 && high >= 0.8);
	if (inside === 2) return height >= 0.2 && high >= 0.75;
	return to - from === 2 && top === wave && height >= 0.2 && high >= 0.5;
}
/** The same by the height above the likeness around the range, for lengths from six steps. */
function isTold(alike: readonly number[], { from, to, top, strength }: Hint, count: number, wave: number, strongest: boolean): boolean {
	if (top < 6 || top - from < 2 || to - top < 2) return false;
	const height = hill(alike, from, to);
	if (height === undefined) return false;
	return count < 40
		? height >= 0.03 && alike[top]! >= 0.5 && strength >= 1
		: height >= 0.06 && alike[top]! >= 0.6 && strength >= 1 && strongest && (!wave || wave === top);
}
