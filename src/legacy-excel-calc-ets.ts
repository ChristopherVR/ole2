/**
 * `FORECAST.ETS` and its relatives. How Excel fits a series is in
 * `legacy-excel-smoothing`, how it finds a season in `legacy-excel-smoothing-season`
 * and what it makes of a timeline in `legacy-excel-smoothing-timeline`. What is not
 * known there is asked from the caller.
 *
 * @module legacy-excel-calc-ets
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { normalInverse } from './legacy-excel-calc-distributions.js';
import { E, Matrix, type Scalar } from './legacy-excel-calc-values.js';
import { mean, smoothingFits, type Fit } from './legacy-excel-smoothing.js';
import { seasonLength } from './legacy-excel-smoothing-season.js';
import { orderedSeries, type Series } from './legacy-excel-smoothing-timeline.js';

export const SMOOTHING: FunctionTable = new Map();
const def = definer(SMOOTHING);

/** The one value for a cell in an argument; `undefined` when it is left out. */
const single = (arg: Matrix | undefined): Scalar | undefined => {
	const value = arg && arg.data.length ? arg.at(0, 0) : undefined;
	return value === null || value === '' ? undefined : value;
};
/** A whole number from `least` to `most` in an argument, `fallback` when it is left out. */
function choice(c: CalcContext, arg: Matrix | undefined, fallback: number, least: number, most: number): number {
	const value = c.number(single(arg) ?? fallback);
	if (!Number.isInteger(value) || value < least || value > most) throw E.NUM;
	return value;
}

interface Asked {
	series: Series;
	/** Length of the season, 0 for none, `undefined` when it is not known. */
	season: number | undefined;
}
/** The series in the arguments; `undefined` for one Excel may see in a way that is not known. */
function asked(c: CalcContext, values: Matrix, timeline: Matrix, season?: Matrix, fill?: Matrix, join?: Matrix): Asked | undefined {
	const length = choice(c, season, 1, 0, Number.MAX_SAFE_INTEGER);
	const filled = choice(c, fill, 1, 0, 1) === 1;
	const joined = choice(c, join, 1, 1, 7);
	if (values.data.length !== timeline.data.length) throw E.NA;
	const points: [number, number][] = [];
	for (let i = 0; i < values.data.length; i++) {
		const [time, value] = [timeline.data[i], values.data[i]];
		if (typeof time !== 'number' || typeof value !== 'number') return undefined;
		points.push([time, value]);
	}
	const series = orderedSeries(points, filled, joined, c.rules.date1904);
	return series && { series, season: length === 1 ? seasonLength(series.values) : length };
}

/** What all possible fits agree on, else `undefined`. */
function agreed({ series, season }: Asked, result: (fit: Fit, values: readonly number[]) => number): number | undefined {
	if (season === undefined) return undefined;
	const results = smoothingFits(series.values, season)?.map((fit) => result(fit, series.values));
	if (!results || !results.every(Number.isFinite)) return undefined;
	const scale = Math.max(...series.values.map(Math.abs));
	return results.every((value) => Math.abs(value - results[0]!) <= 1e-9 * scale) ? results[0] : undefined;
}

const rounded = (value: number): number => Number(value.toPrecision(6));
const rootMeanSquare = (errors: readonly number[]): number => Math.sqrt(mean(errors.map((error) => error * error)));
const share = (a: number, b: number): number => (a === 0 ? 0 : a / b);
/** Error of a value relative to both. Beside a value of 0, an error by rounding alone counts as 1 or 0 in Excel: not known. */
const relative = (value: number, error: number, scale: number): number =>
	value === 0 && Math.abs(error) < 1e-12 * scale ? Number.NaN : share(2 * Math.abs(error), Math.abs(value) + Math.abs(value - error));
const measured = (fit: Fit): number[] => fit.errors.slice(-fit.measured);
const STATISTICS: readonly ((fit: Fit, values: readonly number[]) => number)[] = [
	(fit) => rounded(fit.parameters[0]),
	(fit) => rounded(fit.parameters[1]),
	(fit) => fit.parameters[2],
	(fit, values) => {
		const before = fit.measured === values.length ? values : values.slice(0, -fit.measured);
		return share(mean(measured(fit).map(Math.abs)), mean(before.slice(1).map((value, i) => Math.abs(value - before[i]!))));
	},
	(fit, values) => {
		const from = values.length - fit.measured;
		const scale = Math.max(...values.map(Math.abs));
		return mean(measured(fit).map((error, i) => relative(values[from + i]!, error, scale)));
	},
	(fit) => mean(measured(fit).map(Math.abs)),
	(fit) => rootMeanSquare(measured(fit)),
];

/** Runs `find`; what it does not know is asked from the caller. */
const smoothing = (name: string, types: string, find: (c: CalcContext, ...args: Matrix[]) => number | undefined): void =>
	def(name, types, (c: CalcContext, ...args: Matrix[]) => {
		const value = find(c, ...args);
		if (value !== undefined) return value;
		return c.outside(name, args.map((arg) => (arg.data.length === 1 ? arg.at(0, 0) : arg)), 'undocumented-algorithm');
	});

const target = (c: CalcContext, arg: Matrix): number => c.number(single(arg) ?? 0);

smoothing('FORECAST.ETS', 'mmmm?m?m?', (c, at, values, timeline, season, fill, join) => {
	const time = target(c, at!);
	const found = asked(c, values!, timeline!, season, fill, join);
	if (!found) return undefined;
	if (time < found.series.first) throw E.NUM;
	const steps = found.series.stepsTo(time);
	return steps === undefined ? undefined : agreed(found, (fit) => fit.at(steps));
});
smoothing('FORECAST.ETS.STAT', 'mmmm?m?m?', (c, values, timeline, kind, season, fill, join) => {
	const statistic = choice(c, kind, 0, 1, 8);
	const found = asked(c, values!, timeline!, season, fill, join);
	return found && (statistic === 8 ? found.series.step : agreed(found, STATISTICS[statistic - 1]!));
});
smoothing('FORECAST.ETS.CONFINT', 'mmmm?m?m?m?', (c, at, values, timeline, confidence, season, fill, join) => {
	const time = target(c, at!);
	const level = c.number(single(confidence) ?? 0.95);
	if (level < 0 || level >= 1) throw E.NUM;
	const found = asked(c, values!, timeline!, season, fill, join);
	const steps = found?.series.stepsTo(time);
	if (!found || steps === undefined) return undefined;
	if (steps === 0 || steps <= -1) throw E.NUM;
	if (steps < 0 || steps > 10_000) return undefined;
	return agreed(found, (fit) => (level === 0 ? 0 : normalInverse((1 + level) / 2) * rootMeanSquare(fit.errors) * Math.sqrt(fit.variance(steps))));
});
smoothing('FORECAST.ETS.SEASONALITY', 'mmm?m?', (c, values, timeline, fill, join) => asked(c, values!, timeline!, undefined, fill, join)?.season);
