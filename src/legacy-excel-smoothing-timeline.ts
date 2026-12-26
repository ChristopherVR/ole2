/**
 * Puts values in the order of their timeline for the forecasts of Excel: joins
 * values of the same time, finds the step and fills what is missing.
 *
 * Dates a month, a quarter, half a year or a year apart count as equal steps, also
 * for the time that is asked for. Other timelines may be a little irregular. How Excel
 * sees more irregular ones, and dates that are nearly calendar steps, is unknown:
 * {@link orderedSeries} gives `undefined` for these.
 *
 * @module legacy-excel-smoothing-timeline
 */
import { dateToSerial, daysInMonth, serialToDate } from './legacy-excel-calc-dates.js';
import { E } from './legacy-excel-calc-values.js';

export interface Series {
	values: number[];
	first: number;
	/** The distance Excel gives as step size; `undefined` when it is not known. */
	step: number | undefined;
	/** Steps from the end of the series to a time; `undefined` when not known. */
	stepsTo: (time: number) => number | undefined;
}

const sum = (values: readonly number[]): number => values.reduce((a, b) => a + b, 0);
/** What Excel can do with values of the same time, by its number less 1. */
const JOINS: readonly ((values: readonly number[]) => number)[] = [
	(values) => sum(values) / values.length,
	(values) => values.length,
	(values) => values.length,
	(values) => Math.max(...values),
	(values) => {
		const sorted = [...values].sort((a, b) => a - b);
		const middle = sorted.length >> 1;
		return sorted.length % 2 ? sorted[middle]! : (sorted[middle - 1]! + sorted[middle]!) / 2;
	},
	(values) => Math.min(...values),
	sum,
];
/** Share of missing values above which Excel gives up. */
const MISSING = 0.3;
/** Distances may differ this much from the step, or a number of steps. */
const LOOSE = 0.05;

/** Months in the calendar steps Excel knows, with the distances in days it takes for them. */
const CALENDAR = [
	[1, 30, 31],
	[3, 90, 92],
	[6, 181, 184],
	[12, 365, 366],
	[24, 730, 731],
	[36, 1095, 1096],
	[60, 1826, 1827],
	[120, 3652, 3653],
] as const;
/** Largest difference between a distance and the least one, or a multiple of it, for the least to be the step. */
const LIKE_LEAST = 0.05;
/** First day after the 29 February 1900 that only Excel knows. */
const AFTER_LEAP = 61;

const parts = (distance: number, step: number): number => Math.round(distance / step);
const fits = (distance: number, step: number, loose: number): boolean =>
	parts(distance, step) > 0 && Math.abs(distance / parts(distance, step) - step) <= loose * step * (1 + 1e-9);
/** Over missing values only whole steps are known. */
const spans = (distance: number, step: number): boolean => fits(distance, step, parts(distance, step) === 1 ? LOOSE : 1e-9);

/** The distance most have; otherwise the least, if the others are about multiples of it; otherwise the most frequent one. */
function usualDistance(distances: readonly number[]): number {
	const counts = new Map<number, number>();
	for (const distance of distances) counts.set(distance, (counts.get(distance) ?? 0) + 1);
	const most = Math.max(...counts.values());
	const least = Math.min(...distances);
	// A distance of two steps counts as two.
	const all = sum(distances.map((distance) => parts(distance, least)));
	if (most * 2 <= all && distances.every((distance) => fits(distance, least, LIKE_LEAST))) return least;
	return Math.min(...[...counts].filter(([, count]) => count === most).map(([distance]) => distance));
}

/** The date `months` after a day, going on into the next month where that one is too short. */
function monthsAfter(serial: number, months: number): number | undefined {
	const date = serialToDate(Math.floor(serial), false)!;
	const start = date.year * 12 + date.month - 1 + months;
	const first = dateToSerial(Math.floor(start / 12), (start % 12) + 1, 1, false);
	return first === undefined ? undefined : first + date.day - 1 + (serial - Math.floor(serial));
}

type Steps = Pick<Series, 'step' | 'stepsTo'> & { counts: number[] };

/** Steps by the calendar; `undefined` for other times, `null` for times that are nearly so. */
function calendarSteps(times: readonly number[], distances: readonly number[], step: number, date1904: boolean): Steps | null | undefined {
	const months = CALENDAR.find(([, least, most]) => step >= least && step <= most)?.[0];
	if (!months) return undefined;
	// Only dates from 1900 were compared with Excel.
	if (date1904) return null;
	const dates = times.map((time) => serialToDate(Math.floor(time), false));
	if (!dates.every((date) => date !== undefined) || times[0]! < AFTER_LEAP) return null;
	const day = Math.max(...dates.map((date) => date.day));
	const ends = dates.every((date) => date.day === daysInMonth(date.year, date.month));
	const same = (i: number): boolean => dates[i]!.day === Math.min(ends ? 31 : day, daysInMonth(dates[i]!.year, dates[i]!.month));
	const counts = dates.slice(1).map((date, i) => ((date.year - dates[i]!.year) * 12 + date.month - dates[i]!.month) / months);
	const whole = times.every((time) => time - Math.floor(time) === times[0]! - Math.floor(times[0]!));
	if (!whole || !counts.every(Number.isInteger) || !dates.every((_, i) => same(i))) {
		// Equal distances drift from the calendar. Excel leaves it when most of them do.
		const equal = distances.every((distance) => distance === step);
		const met = times.slice(1).filter((time, i) => monthsAfter(times[i]!, months) === time).length;
		return equal && met <= 0.6 * (times.length - 1) ? undefined : null;
	}
	const last = times.at(-1)!;
	const stepsTo = (time: number): number | undefined => {
		let count = Math.floor((time - last) / (months * 30.5)) - 1;
		for (let i = 0; i < 1000; i++, count++) {
			const [from, to] = [monthsAfter(last, count * months), monthsAfter(last, (count + 1) * months)];
			if (from === undefined || to === undefined) return undefined;
			if (time < from || time >= to) continue;
			// Between dates before the last one the rule is not known.
			return time === from ? count : count < 0 ? undefined : count + (time - from) / (to - from);
		}
		return undefined;
	};
	// After a February of 29 days the step is only known when most months are equally long.
	const usual = distances.filter((distance) => distance === step).length * 2 > sum(counts);
	return { step: Math.min(...distances) === 29 && !usual ? undefined : step, counts, stepsTo };
}

/** Steps of about equal length; `undefined` when they differ too much. */
function equalSteps(times: readonly number[], distances: readonly number[], step: number): Steps | undefined {
	const counts = distances.map((distance) => parts(distance, step));
	const single = counts.filter((count) => count === 1).length;
	if (!distances.every((distance) => spans(distance, step)) || single * 2 <= counts.length) return undefined;
	const last = times.at(-1)!;
	return { step, counts, stepsTo: (time) => (time - last) / step };
}

/**
 * @param fill whether missing values are taken from their neighbours, else they are 0
 * @param join 1 to 7: average, count, count of all, greatest, median, least, sum
 */
export function orderedSeries(points: readonly (readonly [time: number, value: number])[], fill: boolean, join: number, date1904 = false): Series | undefined {
	if (points.length < 2) throw E.DIV;
	const groups = new Map<number, number[]>();
	for (const [time, value] of points) groups.set(time, [...(groups.get(time) ?? []), value]);
	if (groups.size < 2) throw E.NUM;
	const times = [...groups.keys()].sort((a, b) => a - b);
	const given = times.map((time) => JOINS[join - 1]!(groups.get(time)!));
	const distances = times.slice(1).map((time, i) => time - times[i]!);
	const usual = usualDistance(distances);
	const calendar = calendarSteps(times, distances, usual, date1904);
	const steps = calendar === undefined ? equalSteps(times, distances, usual) : calendar;
	if (!steps) return undefined;
	const total = sum(steps.counts) + 1;
	if (total - times.length > MISSING * total * (1 + 1e-12)) throw E.NUM;

	const values = [given[0]!];
	steps.counts.forEach((count, i) => {
		const [before, after] = [given[i]!, given[i + 1]!];
		for (let k = 1; k < count; k++) values.push(fill ? before + ((after - before) * k) / count : 0);
		values.push(after);
	});
	return { values, first: times[0]!, step: steps.step, stepsTo: steps.stepsTo };
}
