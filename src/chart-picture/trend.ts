/**
 * Trend lines and error bars: the numbers behind them.
 *
 * @module chart-picture/trend
 */

import type { XlsChartErrorBars, XlsChartTrendline } from '../legacy-excel-chart-parts-read.js';

export interface TrendCurve {
	/** Value of the line; undefined where it has none. */
	at: (x: number) => number | undefined;
	from: number;
	to: number;
	/** Missing for a moving average. */
	equation?: string;
	rSquared?: number;
	/** Corners of a moving average, which is not a curve. */
	corners?: readonly (readonly [number, number])[];
}
type Pair = readonly [x: number, y: number];

/** Least-squares weights of the columns `terms(x)`; undefined when they do not determine a line. */
function solve(rows: readonly (readonly number[])[], targets: readonly number[]): number[] | undefined {
	const n = rows[0]?.length ?? 0;
	const matrix = Array.from({ length: n }, (_, i) => [
		...Array.from({ length: n }, (_unused, j) => rows.reduce((sum, row) => sum + row[i]! * row[j]!, 0)),
		rows.reduce((sum, row, k) => sum + row[i]! * targets[k]!, 0),
	]);
	const largest = Math.max(...matrix.map((row, i) => Math.abs(row[i]!)));
	for (let i = 0; i < n; i++) {
		let pivot = i;
		for (let j = i + 1; j < n; j++) if (Math.abs(matrix[j]![i]!) > Math.abs(matrix[pivot]![i]!)) pivot = j;
		[matrix[i], matrix[pivot]] = [matrix[pivot]!, matrix[i]!];
		const top = matrix[i]!;
		if (!(Math.abs(top[i]!) > largest * 1e-13)) return undefined;
		for (let j = 0; j < n; j++) {
			if (j === i) continue;
			const factor = matrix[j]![i]! / top[i]!;
			for (let k = i; k <= n; k++) matrix[j]![k]! -= factor * top[k]!;
		}
	}
	const out = matrix.map((row, i) => row[n]! / row[i]!);
	return out.every(Number.isFinite) ? out : undefined;
}

/** Coefficients of a polynomial, lowest power first. */
function polynomial(pairs: readonly Pair[], order: number, intercept: number | undefined): number[] | undefined {
	const fixed = intercept !== undefined;
	// Powers of values such as years are far too large to be told apart, so they are centred first.
	const middle = fixed ? 0 : pairs.reduce((sum, [x]) => sum + x, 0) / pairs.length;
	const scale = Math.max(...pairs.map(([x]) => Math.abs(x - middle))) || 1;
	const powers = Array.from({ length: order + (fixed ? 0 : 1) }, (_, i) => i + (fixed ? 1 : 0));
	const found = solve(
		pairs.map(([x]) => powers.map((power) => ((x - middle) / scale) ** power)),
		pairs.map(([, y]) => y - (intercept ?? 0)),
	);
	if (!found) return undefined;
	const own = fixed ? [intercept, ...found] : found;
	// Multiply out ((x - middle) / scale) ^ n.
	let out: number[] = [];
	for (const weight of [...own].reverse()) {
		const next = new Array<number>(out.length + 1).fill(0);
		out.forEach((value, i) => {
			next[i + 1]! += value / scale;
			next[i]! -= (value * middle) / scale;
		});
		next[0]! += weight;
		out = next;
	}
	return out;
}

const short = (value: number): string => String(Number(value.toPrecision(5)));
/** A term of a formula, with the sign before it unless it comes first. */
function term(value: number, factor: string, first: boolean): string {
	if (!value) return '';
	const digits = short(Math.abs(value));
	const size = factor && digits === '1' ? factor : `${digits}${factor}`;
	return first ? `${value < 0 ? '-' : ''}${size}` : `${value < 0 ? ' - ' : ' + '}${size}`;
}
const RAISED = ['', '', '\u00b2', '\u00b3', '\u2074', '\u2075', '\u2076'];

function formula(coefficients: readonly number[]): string {
	let out = '';
	for (let power = coefficients.length - 1; power >= 0; power--) out += term(coefficients[power]!, power ? `x${RAISED[power]}` : '', !out);
	return `y = ${out || 0}`;
}

/** Fit a trend line to the points of a series. Points without a value are left out. */
export function fitTrend(
	line: XlsChartTrendline,
	xs: readonly (number | undefined)[],
	ys: readonly (number | undefined)[],
): TrendCurve | undefined {
	const pairs = ys.flatMap((y, i): Pair[] => (y === undefined || xs[i] === undefined ? [] : [[xs[i]!, y]]));
	if (pairs.length < 2) return undefined;
	let [low, high] = [Infinity, -Infinity];
	for (const [x] of pairs) {
		low = Math.min(low, x);
		high = Math.max(high, x);
	}
	const range = { from: low - Math.max(0, line.backward || 0), to: high + Math.max(0, line.forward || 0) };
	const { type, intercept } = line;
	if (type === 'movingAverage') {
		const period = Math.max(2, Math.min(255, line.period ?? 2));
		let sum = 0;
		const corners = pairs.flatMap(([x, y], i): Pair[] => {
			sum += y - (i >= period ? pairs[i - period]![1] : 0);
			return i >= period - 1 ? [[x, sum / period]] : [];
		});
		return corners.length > 1 ? { from: low, to: high, at: () => undefined, corners } : undefined;
	}
	const logX = type === 'logarithmic' || type === 'power';
	const logY = type === 'exponential' || type === 'power';
	// Logarithms exist for positive numbers only; Excel then shows no line either.
	if (pairs.some(([x, y]) => (logX && x <= 0) || (logY && y <= 0))) return undefined;
	const bent = pairs.map(([x, y]): Pair => [logX ? Math.log(x) : x, logY ? Math.log(y) : y]);
	if (logY && intercept !== undefined && intercept <= 0) return undefined;
	const start = logX ? undefined : logY && intercept !== undefined ? Math.log(intercept) : intercept;
	const order = type === 'polynomial' ? Math.max(2, Math.min(6, line.order ?? 2)) : 1;
	const fitted = polynomial(bent, Math.min(order, start === undefined ? pairs.length - 1 : pairs.length), start);
	if (!fitted) return undefined;
	// What rounding left of a coefficient of zero would show in the equation.
	const [farthest, tallest] = [0, 1].map((axis) => Math.max(...bent.map((pair) => Math.abs(pair[axis]!)))) as [number, number];
	const found = fitted.map((weight, power) => (Math.abs(weight) * farthest ** power < tallest * 1e-11 ? 0 : weight));
	const value = (x: number): number => found.reduceRight((sum, weight) => sum * x + weight, 0);
	const mean = bent.reduce((sum, [, y]) => sum + y, 0) / bent.length;
	const total = bent.reduce((sum, [, y]) => sum + (y - mean) ** 2, 0);
	const left = bent.reduce((sum, [x, y]) => sum + (y - value(x)) ** 2, 0);
	const [b, m] = [found[0]!, found[1]!];
	const equation =
		type === 'exponential'
			? `y = ${short(Math.exp(b))}e^${short(m)}x`
			: type === 'power'
				? `y = ${short(Math.exp(b))}x^${short(m)}`
				: type === 'logarithmic'
					? `y = ${term(m, 'ln(x)', true) || '0'}${term(b, '', false)}`
					: formula(found);
	return {
		...range,
		at: (x) => {
			if (logX && x <= 0) return undefined;
			const own = value(logX ? Math.log(x) : x);
			const out = logY ? Math.exp(own) : own;
			return Number.isFinite(out) ? out : undefined;
		},
		equation,
		rSquared: total ? 1 - left / total : 1,
	};
}

/** Name of a trend line in the legend. */
export function trendName(line: XlsChartTrendline, series: string): string {
	if (line.name !== undefined) return line.name;
	const kind = {
		linear: 'Linear',
		polynomial: 'Poly.',
		exponential: 'Expon.',
		logarithmic: 'Log.',
		power: 'Power',
		movingAverage: `${line.period ?? 2} per. Mov. Avg.`,
	}[line.type];
	return `${kind} (${series})`;
}

/** Ends of the error bar of each point, below and above. */
export function errorRanges(
	bars: XlsChartErrorBars,
	numbers: readonly (number | undefined)[],
	lengths: { plus: readonly (number | undefined)[]; minus: readonly (number | undefined)[] },
): ([low: number, high: number] | undefined)[] {
	const known = numbers.filter((value): value is number => value !== undefined);
	const mean = known.reduce((sum, value) => sum + value, 0) / (known.length || 1);
	const spread = Math.sqrt(known.reduce((sum, value) => sum + (value - mean) ** 2, 0) / Math.max(1, known.length - 1));
	const amount = bars.amount ?? 1;
	// One length on its own counts for all points.
	const custom = (list: readonly (number | undefined)[], i: number): number => Math.abs((list.length === 1 ? list[0] : list[i]) ?? 0);
	return numbers.map((value, i) => {
		if (value === undefined) return undefined;
		// Standard deviations are measured from the mean instead of the point.
		const centre = bars.type === 'standardDeviation' ? mean : value;
		const same =
			bars.type === 'fixed'
				? amount
				: bars.type === 'percent'
					? (Math.abs(value) * amount) / 100
					: bars.type === 'standardDeviation'
						? spread * amount
						: spread / Math.sqrt(known.length || 1);
		const up = bars.include === 'minus' ? 0 : bars.type === 'custom' ? custom(lengths.plus, i) : same;
		const down = bars.include === 'plus' ? 0 : bars.type === 'custom' ? custom(lengths.minus, i) : same;
		return [centre - down, centre + up];
	});
}
