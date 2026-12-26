/**
 * The exponential smoothing of Excel (`FORECAST.ETS` and its relatives).
 * Microsoft names the model (AAA: added error, trend and season) but not how
 * Excel sets it up. The rules here were found by comparing thousands of
 * series with Excel:
 *
 * - The first slope is that of the straight line through the values (less their
 *   season), and the first value is hit exactly. Short series are continued for
 *   this, and for the choice of the parameters.
 * - The parameters come from a fixed list. Those with the least squared error
 *   win. From 11 values on, the last part of the series is not smoothed for this
 *   choice, but forecast from what is before it.
 * - When the slope changes too much for its size, Excel drops the fitted level and
 *   slope and goes on from the last value with the first slope.
 *
 * @module legacy-excel-smoothing
 */

type Parameters = readonly [level: number, slope: number, season: number];

/** The least number above 1, less 1: what Excel gives as the season parameter when there is no season. */
const NO_SEASON = 2 ** -52;
const PLAIN: readonly Parameters[] = (
	[
		[0.002, 0.001], [0.1, 0.001], [0.1, 0.099], [0.126, 0.001], [0.126, 0.125], [0.166667, 0.0833333], [0.25, 0.001],
		[0.25, 0.249], [0.333333, 0.166667], [0.5, 0.001], [0.5, 0.25], [0.5, 0.499], [0.666667, 0.166667], [0.666667, 0.5],
		[0.75, 0.001], [0.75, 0.749], [0.833333, 0.0833333], [0.833333, 0.75], [0.9, 0.001], [0.9, 0.899], [0.998, 0.099],
		[0.998, 0.249], [0.998, 0.499], [0.998, 0.749], [0.998, 0.899],
	] as const
).map(([level, slope]) => [level, slope, NO_SEASON]);
const SEASONAL: readonly Parameters[] = [
	[0.002, 0.001, 0.125], [0.002, 0.001, 0.25], [0.002, 0.001, 0.5], [0.002, 0.001, 0.75], [0.1, 0.001, 0.899],
	[0.1, 0.099, 0.899], [0.126, 0.001, 0.001], [0.126, 0.125, 0.001], [0.166667, 0.0833333, 0.0833333],
	[0.166667, 0.0833333, 0.75], [0.25, 0.001, 0.749], [0.25, 0.249, 0.749], [0.251, 0.001, 0.001], [0.251, 0.001, 0.25],
	[0.251, 0.25, 0.001], [0.251, 0.25, 0.25], [0.333333, 0.166667, 0.166667], [0.333333, 0.166667, 0.5],
	[0.5, 0.001, 0.499], [0.5, 0.25, 0.001], [0.5, 0.25, 0.25], [0.5, 0.499, 0.499], [0.501, 0.001, 0.001],
	[0.501, 0.5, 0.001], [0.666667, 0.166667, 0.166667], [0.666667, 0.5, 0.166667], [0.75, 0.001, 0.249],
	[0.75, 0.749, 0.249], [0.751, 0.001, 0.001], [0.751, 0.75, 0.001], [0.833333, 0.0833333, 0.0833333],
	[0.833333, 0.75, 0.0833333], [0.9, 0.001, 0.099], [0.9, 0.899, 0.099], [0.998, 0.099, 0.001], [0.998, 0.249, 0.001],
	[0.998, 0.499, 0.001], [0.998, 0.749, 0.001], [0.998, 0.899, 0.001],
];
/** Results this close are the same but for rounding. */
const CLOSE = 1e-9;

export const mean = (values: readonly number[]): number => values.reduce((sum, value) => sum + value, 0) / values.length;
const squares = (values: readonly number[]): number => values.reduce((sum, value) => sum + value * value, 0);

/** Slope of the straight line through values with equal steps. */
export function lineSlope(values: readonly number[]): number {
	const [middle, average] = [(values.length - 1) / 2, mean(values)];
	let [above, below] = [0, 0];
	values.forEach((value, i) => {
		above += (i - middle) * (value - average);
		below += (i - middle) ** 2;
	});
	return below ? above / below : 0;
}

interface Start {
	/** The series, continued when it is short. */
	values: number[];
	slope: number;
	level: number;
	/** What is added in each part of a season; one 0 without a season. */
	season: number[];
}

/** Goes on with a season for each of the first values, moved along `slope`. */
function continued(values: readonly number[], period: number, length: number, slope: number): number[] {
	const longer = [...values];
	for (let k = values.length; k < length; k++) longer.push(values[k % period]! + (k - (k % period)) * slope);
	return longer;
}

function plainStart(values: readonly number[]): Start {
	const longer = continued(values, 2, 7, lineSlope(values));
	const slope = lineSlope(longer);
	return { values: longer, slope, level: values[0]! - slope, season: [0] };
}

function seasonalStart(given: readonly number[], period: number): Start {
	const parts = Array.from({ length: period }, (_, part) => lineSlope(given.filter((_value, i) => i % period === part)));
	const values = continued(given, period, 3 * period + Math.ceil(period / 2), mean(parts) / period);
	const [sums, counts] = [new Array<number>(period).fill(0), new Array<number>(period).fill(0)];
	const inside = Math.floor(period / 2) - 1;
	for (let k = 0; k < Math.min(values.length - 2 * period, 3 * period); k++) {
		sums[(k + inside) % period]! += values[k + inside]! - mean(values.slice(k, k + 2 * period));
		counts[(k + inside) % period]!++;
	}
	const season = sums.map((sum, i) => sum / counts[i]!);
	const average = mean(season);
	season.forEach((value, i) => (season[i] = value - average));
	const slope = lineSlope(values.map((value, i) => value - season[i % period]!));
	return { values, slope, level: given[0]! - slope - season[0]!, season };
}

interface Run {
	level: number;
	slope: number;
	/** By the place in the series, not from its end. */
	season: number[];
	errors: number[];
	slopes: number[];
}
function run(values: readonly number[], start: Start, [byLevel, bySlope, bySeason]: Parameters): Run {
	const season = [...start.season];
	const seasonal = season.length > 1;
	const [errors, slopes]: number[][] = [[], []];
	let { level, slope } = start;
	values.forEach((value, i) => {
		const part = i % season.length;
		const error = value - (level + slope + season[part]!);
		level += slope + byLevel * error;
		slope += bySlope * error;
		if (seasonal) season[part]! += bySeason * error;
		errors!.push(error);
		slopes!.push(slope);
	});
	return { level, slope, season, errors: errors!, slopes: slopes! };
}

/** Values at the end that are forecast, not smoothed, to choose the parameters; 0 for a short series. */
function heldBack(count: number, period: number): number {
	if (count < 11) return 0;
	const most = period > 1 ? Math.max(10, 2 * period) : 10;
	return Math.max(Math.ceil(count / 5), Math.min(most, Math.floor((2 * count) / 5)));
}

/** Squared error by which parameters are chosen. */
function cost(start: Start, parameters: Parameters): number {
	const { length } = start.season;
	const from = start.values.length - heldBack(start.values.length, length);
	const { level, slope, season, errors } = run(start.values.slice(0, from), start, parameters);
	const later = start.values.slice(from).map((value, i) => value - (level + (i + 1) * slope + season[(from + i) % length]!));
	return squares(errors) + squares(later);
}

/** Whether Excel drops a fit because of its changing slope; `undefined` when rounding decides. */
function unsteady(slopes: readonly number[]): boolean | undefined {
	const count = slopes.length;
	const used = slopes.slice(count <= 10 ? 1 : Math.floor(count / 2) + 1);
	const k = used.length;
	if (k < 2) return false;
	const average = mean(used);
	const spread = mean(used.map((slope) => (slope - average) ** 2));
	const limit = average ** 2 * (count <= 10 || count % 2 === 0 ? (k / (k + 1)) ** 2 : 1 + 1 / (k * (k - 1)));
	if (Math.abs(spread - limit) <= CLOSE * limit) return spread === 0 && limit === 0 ? false : undefined;
	return spread > limit;
}

export interface Fit {
	parameters: Parameters;
	/** The errors of all values, each forecast from those before it. */
	errors: number[];
	/** How many values at the end the measures of error are for. */
	measured: number;
	/** The value for a number of steps after the last one, which need not be whole. */
	at: (steps: number) => number;
	/** The spread of a forecast relative to that of the errors, squared. */
	variance: (steps: number) => number;
}

function fitted(values: readonly number[], start: Start, parameters: Parameters): Fit | undefined {
	const period = start.season.length;
	const { level, slope, season, errors, slopes } = run(values, start, parameters);
	const drop = unsteady(slopes);
	if (drop === undefined) return undefined;
	const last = values.length - 1;
	const part = (steps: number): number => season[(((last + steps) % period) + period) % period]!;
	const base = drop ? values[last]! - part(0) : level;
	const [byLevel, bySlope, bySeason] = [parameters[0], drop ? 0.001 : parameters[1], period > 1 ? parameters[2] : 0];
	const whole = (steps: number): number => base + steps * (drop ? start.slope : slope) + part(steps);
	const wide = (steps: number): number => {
		let sum = steps > 0 ? 1 : 0;
		for (let step = 1; step < steps; step++) sum += (byLevel + step * bySlope + (step % period === 0 ? bySeason : 0)) ** 2;
		return sum;
	};
	const between = (of: (steps: number) => number) => (steps: number): number => {
		// Towards 0: before the end of the series Excel goes on with the line of the step after it.
		const below = Math.trunc(steps);
		return below === steps ? of(steps) : of(below) + (steps - below) * (of(below + 1) - of(below));
	};
	return {
		parameters: [byLevel, bySlope, parameters[2]],
		errors,
		measured: heldBack(values.length, period) || values.length,
		at: between(whole),
		variance: between(wide),
	};
}

/** Whether a series is long enough for Excel to use a season of this length. */
export const seasonFits = (count: number, period: number): boolean => period > 1 && Math.floor((7 * count) / 10) > period;

/**
 * The fits Excel may have made for at least two values: several when they are equally
 * good, `undefined` when rounding decides more than the parameters.
 */
export function smoothingFits(values: readonly number[], season: number): Fit[] | undefined {
	const period = seasonFits(values.length, season) ? season : 1;
	const start = period > 1 ? seasonalStart(values, period) : plainStart(values);
	const list = period > 1 ? SEASONAL : PLAIN;
	const costs = list.map((parameters) => cost(start, parameters));
	const most = Math.min(...costs) * (1 + CLOSE) + 1e-24 * squares(values);
	const fits = list.filter((_, i) => costs[i]! <= most).map((parameters) => fitted(values, start, parameters));
	return fits.every((fit) => fit !== undefined) ? fits : undefined;
}
