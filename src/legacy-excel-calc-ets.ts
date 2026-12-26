/**
 * The exponential smoothing of Excel (`FORECAST.ETS` and its relatives) for
 * short series without a season. Microsoft names the model (AAA) but not how
 * Excel chooses the smoothing parameters. For series of 3 to 10 values it was
 * found by comparing thousands of samples:
 *
 * - The first slope is that of the straight line through the values, and the
 *   first value is hit exactly. Fewer than seven values are first continued to
 *   seven: the first two values in turn, moved along that line.
 * - The parameters are the pair of a fixed list with the least squared error.
 * - From six values on, Excel sometimes drops the result for a pair with a fast
 *   changing slope. When it does is unknown, so those series are left out, and
 *   so are longer series and those that may have a season.
 *
 * @module legacy-excel-calc-ets
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { normalInverse } from './legacy-excel-calc-distributions.js';
import { E, Matrix, type Scalar } from './legacy-excel-calc-values.js';

export const SMOOTHING: FunctionTable = new Map();
const def = definer(SMOOTHING);

/** Smoothing of the level and of the slope that Excel tries. */
const PAIRS: readonly (readonly [level: number, slope: number])[] = [
	[0.002, 0.001], [0.1, 0.001], [0.1, 0.099], [0.126, 0.001], [0.126, 0.125], [1 / 6, 1 / 12], [0.25, 0.001],
	[0.25, 0.249], [1 / 3, 1 / 6], [0.5, 0.001], [0.5, 0.25], [0.5, 0.499], [2 / 3, 1 / 6], [2 / 3, 0.5],
	[0.75, 0.001], [0.75, 0.749], [5 / 6, 1 / 12], [5 / 6, 0.75], [0.9, 0.001], [0.9, 0.899], [0.998, 0.099],
	[0.998, 0.249], [0.998, 0.499], [0.998, 0.749], [0.998, 0.899],
];
const SHORTEST = 7;
const LONGEST = 10;

function lineSlope(values: readonly number[]): number {
	const middle = (values.length - 1) / 2;
	const mean = values.reduce((sum, value) => sum + value, 0) / values.length;
	let [above, below] = [0, 0];
	values.forEach((value, i) => {
		above += (i - middle) * (value - mean);
		below += (i - middle) ** 2;
	});
	return above / below;
}

interface Fit {
	pair: readonly [number, number];
	level: number;
	slope: number;
	errors: number[];
}
function smooth(values: readonly number[], pair: readonly [number, number], start: number): Fit {
	let level = values[0]! - start;
	let slope = start;
	const errors = values.map((value) => {
		const error = value - (level + slope);
		level += slope + pair[0] * error;
		slope += pair[1] * error;
		return error;
	});
	return { pair, level, slope, errors };
}
const squares = (values: readonly number[]): number => values.reduce((sum, value) => sum + value * value, 0);

/** The fits Excel may have made: several when they are equally good, `undefined` when its choice is unknown. */
function fits(values: readonly number[]): Fit[] | undefined {
	const line = lineSlope(values);
	const longer = [...values];
	for (let k = values.length; k < SHORTEST; k++) longer.push(values[k % 2]! + (k - (k % 2)) * line);
	const start = lineSlope(longer);
	const sums = PAIRS.map((pair) => squares(smooth(longer, pair, start).errors));
	const least = Math.min(...sums);
	const nothing = 1e-24 * squares(values);
	const chosen = PAIRS.filter((_, i) => sums[i]! <= least * (1 + 1e-9) + nothing);
	if (values.length > 5 && least > nothing && chosen.some(([, slope]) => slope > 0.001)) return undefined;
	return chosen.map((pair) => smooth(values, pair, start));
}

/** Values in the order of the timeline and its step, or `undefined` for a timeline that has gaps or repeats. */
function series(values: Matrix, timeline: Matrix): { values: number[]; last: number; step: number } | undefined {
	if (values.data.length !== timeline.data.length) throw E.NA;
	const points: [number, number][] = [];
	for (let i = 0; i < values.data.length; i++) {
		const [time, value] = [timeline.data[i], values.data[i]];
		if (typeof time !== 'number' || typeof value !== 'number') return undefined;
		points.push([time, value]);
	}
	if (points.length > LONGEST) return undefined;
	if (points.length < 2) throw E.DIV;
	points.sort((a, b) => a[0] - b[0]);
	const step = points[1]![0] - points[0]![0];
	if (points.at(-1)![0] === points[0]![0]) throw E.NUM;
	if (points.some(([time], i) => !(step > 0) || Math.abs(time - (points[0]![0] + i * step)) > 1e-9 * step)) return undefined;
	return { values: points.map(([, value]) => value), last: points.at(-1)![0], step };
}

/** The one value for a cell in an argument; `undefined` when it is left out. */
const single = (arg: Matrix | undefined): Scalar | undefined => {
	const value = arg && arg.data.length === 1 ? arg.at(0, 0) : undefined;
	return value === null || value === '' ? undefined : value;
};

/** Whether Excel certainly looks for no season: it is told so, or the series is too short for one. */
const seasonless = (season: Matrix | undefined, count: number): boolean => {
	const value = season === undefined ? 1 : single(season);
	return value === 0 || (value === 1 && count <= 4);
};

type Found = ReturnType<typeof series>;
/** What all possible fits agree on, else `undefined`. */
function agreed(found: Found, season: Matrix | undefined, result: (fit: Fit, values: readonly number[]) => number): number | undefined {
	if (!found || !seasonless(season, found.values.length)) return undefined;
	const results = fits(found.values)?.map((fit) => result(fit, found.values));
	if (!results || !results.every(Number.isFinite)) return undefined;
	const scale = Math.max(...found.values.map(Math.abs));
	return results.every((value) => Math.abs(value - results[0]!) <= 1e-9 * scale) ? results[0] : undefined;
}

const rounded = (value: number): number => Number(value.toPrecision(6));
const rootMeanSquare = (fit: Fit): number => Math.sqrt(squares(fit.errors) / fit.errors.length);
const mean = (values: readonly number[]): number => values.reduce((sum, value) => sum + value, 0) / values.length;
const share = (a: number, b: number): number => (a === 0 ? 0 : a / b);
/** Error of a value relative to both. Beside a value of 0, an error by rounding alone counts as 1 or 0 in Excel: not known. */
const relative = (value: number, error: number, scale: number): number =>
	value === 0 && Math.abs(error) < 1e-12 * scale ? Number.NaN : share(2 * Math.abs(error), Math.abs(value) + Math.abs(value - error));
const STATISTICS: readonly ((fit: Fit, values: readonly number[]) => number)[] = [
	(fit) => rounded(fit.pair[0]),
	(fit) => rounded(fit.pair[1]),
	() => 2 ** -52,
	(fit, values) => share(mean(fit.errors.map(Math.abs)), mean(values.slice(1).map((value, i) => Math.abs(value - values[i]!)))),
	(fit, values) => mean(fit.errors.map((error, i) => (i === 0 ? 0 : relative(values[i]!, error, Math.max(...values.map(Math.abs)))))),
	(fit) => mean(fit.errors.map(Math.abs)),
	rootMeanSquare,
];

/** Runs `find`; what it does not know is asked from the caller. */
const smoothing = (name: string, types: string, find: (...args: Matrix[]) => number | undefined): void =>
	def(name, types, (c: CalcContext, ...args: Matrix[]) => {
		const value = find(...args);
		if (value !== undefined) return value;
		return c.outside(name, args.map((arg) => (arg.data.length === 1 ? arg.at(0, 0) : arg)), 'undocumented-algorithm');
	});

/** Steps from the end of the series to the target. */
const ahead = (target: Matrix, found: Found): number | undefined => {
	const value = single(target);
	return found && typeof value === 'number' ? (value - found.last) / found.step : undefined;
};

smoothing('FORECAST.ETS', 'mmmm?m?m?', (target, values, timeline, season, ...rest) => {
	const found = series(values!, timeline!);
	const steps = ahead(target!, found);
	if (rest.length || steps === undefined || steps < 0) return undefined;
	return agreed(found, season, (fit) => fit.level + steps * fit.slope);
});
smoothing('FORECAST.ETS.STAT', 'mmmm?m?m?', (values, timeline, kind, season, ...rest) => {
	const found = series(values!, timeline!);
	const type = single(kind);
	if (rest.length || typeof type !== 'number' || !found) return undefined;
	const statistic = Math.trunc(type);
	if (statistic < 1 || statistic > 8) throw E.NUM;
	return statistic === 8 ? found.step : agreed(found, season, STATISTICS[statistic - 1]!);
});
smoothing('FORECAST.ETS.CONFINT', 'mmmm?m?m?m?', (target, values, timeline, confidence, season, ...rest) => {
	const found = series(values!, timeline!);
	const steps = ahead(target!, found);
	const level = single(confidence) ?? 0.95;
	if (rest.length || steps === undefined || typeof level !== 'number') return undefined;
	if (level < 0 || level >= 1 || steps <= 0) throw E.NUM;
	if (!Number.isInteger(steps) || steps > 10_000) return undefined;
	return agreed(found, season, (fit) => {
		let spread = 1;
		for (let step = 1; step < steps; step++) spread += (fit.pair[0] + step * fit.pair[1]) ** 2;
		return level === 0 ? 0 : normalInverse((1 + level) / 2) * rootMeanSquare(fit) * Math.sqrt(spread);
	});
});
smoothing('FORECAST.ETS.SEASONALITY', 'mmm?m?', (values, timeline, ...rest) => {
	const found = series(values!, timeline!);
	return found && !rest.length && found.values.length <= 4 ? 0 : undefined;
});
