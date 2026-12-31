/**
 * Statistical functions of the formula calculator.
 *
 * @module legacy-excel-calc-stats
 */
import { exp, exponentialLessOne, log } from './legacy-excel-calc-rounded.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import {
	betaTails,
	binomialDensity,
	bracket,
	erf,
	erfc,
	fTails,
	gamma,
	gammaTails,
	logGamma,
	normalCdf,
	NORMAL,
	normalDensity,
	normalInverse,
	poissonDensity,
	solve,
	studentDensity,
	studentUpper,
	studentUpperInverse,
} from './legacy-excel-calc-distributions.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { grid } from './legacy-excel-calc-math.js';
import {
	E,
	finite,
	isError,
	LinkedMatrix,
	Matrix,
	Reference,
	round15,
	sum,
	XlsUncalculated,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const STATS: FunctionTable = new Map();
const def = definer(STATS);

const needs = (test: boolean): void => {
	if (!test) throw E.NUM;
};

export function mean(values: readonly number[]): number {
	if (!values.length) throw E.DIV;
	return finite(sum(values) / values.length);
}
/** Sum of squared distances from the mean. */
function squares(values: readonly number[], center = mean(values)): number {
	let total = 0;
	for (const value of values) total += (value - center) ** 2;
	return total;
}
/**
 * From the sums of the values and of their squares; when these are nearly equal, so that digits are
 * lost, from the distances from the mean.
 */
export function variance(values: readonly number[], sample: boolean): number {
	const n = values.length;
	const count = n - (sample ? 1 : 0);
	if (count < 1) throw E.DIV;
	let [total, square] = [0, 0];
	for (const value of values) {
		total += value;
		square += value * value;
	}
	if (1 - (total * total) / (n * square) >= 0.01)
		return finite(sample ? (square - (total * total) / n) / count : (n * square - total * total) / (n * n));
	return finite(squares(values) / count);
}

/** Values as the functions ending in `A` take them: text in cells counts as 0, logical values
 * as 0 or 1. Arrays give their numbers only. */
function valuesA(c: CalcContext, args: readonly Operand[]): number[] {
	const out: number[] = [];
	for (const arg of args) {
		if (!(arg instanceof Matrix || arg instanceof Reference)) {
			out.push(c.number(arg));
			continue;
		}
		c.each(arg, (value) => {
			if (isError(value)) throw value;
			if (typeof value !== 'number' && arg instanceof Matrix) return;
			if (value !== null) out.push(typeof value === 'number' ? value : value === true ? 1 : 0);
		});
	}
	return out;
}
const over = (names: string, run: (values: number[]) => number): void =>
	def(names, 'r*', (c, ...args) => finite(run(c.numbers(args))));
const overA = (names: string, run: (values: number[]) => number): void =>
	def(names, 'r*', (c, ...args) => finite(run(valuesA(c, args))));

const least = (values: readonly number[]): number => values.reduce((a, b) => Math.min(a, b), values[0] ?? 0);
const most = (values: readonly number[]): number => values.reduce((a, b) => Math.max(a, b), values[0] ?? 0);
over('AVERAGE', mean);
over('MIN', least);
over('MAX', most);
over('STDEV STDEV.S', (values) => Math.sqrt(variance(values, true)));
over('STDEVP STDEV.P', (values) => Math.sqrt(variance(values, false)));
over('VAR VAR.S', (values) => variance(values, true));
over('VARP VAR.P', (values) => variance(values, false));
def('AVERAGEA', 'r*', (c, ...args) => {
	// Here, unlike in its siblings, text in an array counts as well.
	const texts = args.flatMap((arg) =>
		arg instanceof Matrix ? arg.data.filter((value) => typeof value === 'string').map(() => 0) : [],
	);
	return mean([...valuesA(c, args), ...texts]);
});
overA('MINA', least);
overA('MAXA', most);
overA('STDEVA', (values) => Math.sqrt(variance(values, true)));
overA('STDEVPA', (values) => Math.sqrt(variance(values, false)));
overA('VARA', (values) => variance(values, true));
overA('VARPA', (values) => variance(values, false));

def('COUNT', 'r*', (c, ...args) => {
	let count = 0;
	for (const arg of args) {
		if (arg instanceof Matrix || arg instanceof Reference)
			c.each(arg, (value) => {
				if (typeof value === 'number') count++;
			});
		else {
			try {
				c.number(arg as Scalar);
				count++;
			} catch (error) {
				if (!isError(error)) throw error;
			}
		}
	}
	return count;
});
def('COUNTA', 'r*', (c, ...args) => {
	let count = 0;
	for (const arg of args) {
		if (arg instanceof LinkedMatrix) count += arg.data.filter((value) => value !== null).length;
		else if (arg instanceof Matrix) count += arg.data.length;
		else if (arg instanceof Reference) c.each(arg, () => count++);
		else count++;
	}
	return count;
});
def('COUNTBLANK', 'L', (c, range: Reference | LinkedMatrix) => {
	if (range instanceof LinkedMatrix) return range.data.filter((value) => value === null || value === '').length;
	const [area] = range.areas;
	if (!area || range.areas.length > 1 || area.first !== area.last) throw E.VALUE;
	let filled = 0;
	c.each(range, (value) => {
		if (value !== '') filled++;
	});
	return (area.r2 - area.r1 + 1) * (area.c2 - area.c1 + 1) - filled;
});

const ascending = (values: readonly number[]): number[] => [...values].sort((a, b) => a - b);
function median(values: readonly number[]): number {
	needs(values.length > 0);
	const list = ascending(values);
	const middle = list.length >> 1;
	return list.length % 2 ? list[middle]! : (list[middle - 1]! + list[middle]!) / 2;
}
over('MEDIAN', median);
over('AVEDEV', (values) => {
	needs(values.length > 0);
	const center = mean(values);
	return values.reduce((total, value) => total + Math.abs(value - center), 0) / values.length;
});
over('DEVSQ', (values) => {
	needs(values.length > 0);
	return squares(values);
});
over('GEOMEAN', (values) => {
	needs(values.length > 0 && values.every((value) => value > 0));
	return Math.exp(values.reduce((total, value) => total + Math.log(value), 0) / values.length);
});
over('HARMEAN', (values) => {
	if (!values.length) throw E.NA;
	needs(values.length > 0 && values.every((value) => value > 0));
	return values.length / values.reduce((total, value) => total + 1 / value, 0);
});
/** Sum of a power of the standardized distances from the mean. */
function moment(values: readonly number[], order: number, sample: boolean): number {
	const deviation = Math.sqrt(variance(values, sample));
	if (deviation === 0) throw E.DIV;
	const center = mean(values);
	return values.reduce((total, value) => total + ((value - center) / deviation) ** order, 0);
}
over('SKEW', (values) => {
	const n = values.length;
	if (n < 3) throw E.DIV;
	return (n / ((n - 1) * (n - 2))) * moment(values, 3, true);
});
over('SKEW.P', (values) => {
	if (values.length < 3) throw E.DIV;
	return moment(values, 3, false) / values.length;
});
over('KURT', (values) => {
	const n = values.length;
	if (n < 4) throw E.DIV;
	const scale = (n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3));
	return scale * moment(values, 4, true) - (3 * (n - 1) ** 2) / ((n - 2) * (n - 3));
});

// Order statistics.
const nth = (names: string, whole: (k: number) => number, pick: (list: number[], k: number) => number): void =>
	def(names, 'rn', (c, data: Operand, k: number) => {
		const list = ascending(c.numbers([data]));
		const at = whole(round15(k));
		needs(k >= 1 && round15(k) <= list.length);
		return pick(list, at);
	});
nth('LARGE', Math.ceil, (list, k) => list[list.length - k]!);
nth('SMALL', Math.trunc, (list, k) => list[k - 1]!);
/** The value at a position that counts from 1; Excel takes the fraction from such a position. */
function between(list: readonly number[], position: number): number {
	const low = Math.floor(round15(position));
	const rest = position - low;
	const a = list[low - 1]!;
	const b = list[low];
	return b === undefined || rest <= 0 ? a : a + rest * (b - a);
}
function percentile(values: readonly number[], p: number): number {
	needs(values.length > 0 && p >= 0 && p <= 1);
	return finite(between(ascending(values), p * (values.length - 1) + 1));
}
function percentileExclusive(values: readonly number[], p: number): number {
	const n = values.length;
	const at = p * (n + 1);
	needs(n > 0 && p > 0 && p < 1 && round15(at) >= 1 && round15(at) <= n);
	return finite(between(ascending(values), at));
}
def('PERCENTILE PERCENTILE.INC', 'rn', (c, data: Operand, p) => percentile(c.numbers([data]), p));
def('PERCENTILE.EXC', 'rn', (c, data: Operand, p) => percentileExclusive(c.numbers([data]), p));
def('QUARTILE QUARTILE.INC', 'rn', (c, data: Operand, part) => {
	const quarter = Math.trunc(part);
	needs(quarter >= 0 && quarter <= 4);
	return percentile(c.numbers([data]), quarter / 4);
});
def('QUARTILE.EXC', 'rn', (c, data: Operand, part) => {
	const quarter = Math.trunc(part);
	needs(quarter > 0 && quarter < 4);
	return percentileExclusive(c.numbers([data]), quarter / 4);
});
function percentRank(values: readonly number[], x: number, digits: number, exclusive: boolean): number {
	const places = Math.trunc(digits);
	const list = ascending(values);
	needs(places >= 1);
	if (!list.length) throw E.NA;
	if (list.length === 1 && x === list[0]) return 1;
	if (x < list[0]! || x > list.at(-1)!) throw E.NA;
	const scale = exclusive ? list.length + 1 : list.length - 1;
	const below = list.filter((value) => value < x).length;
	let rank = below;
	if (list[below] !== x) {
		const [a, b] = [list[below - 1]!, list[below]!];
		rank = below - 1 + (x - a) / (b - a);
	}
	const result = scale === 0 ? 1 : (rank + (exclusive ? 1 : 0)) / scale;
	return Math.floor(round15(result * 10 ** places)) / 10 ** places;
}
def('PERCENTRANK PERCENTRANK.INC', 'rnn?', (c, data: Operand, x, digits = 3) =>
	percentRank(c.numbers([data]), x, digits, false),
);
def('PERCENTRANK.EXC', 'rnn?', (c, data: Operand, x, digits = 3) =>
	percentRank(c.numbers([data]), x, digits, true),
);
const rank = (names: string, average: boolean): void =>
	def(names, 'nLn?', (c, x, data: Reference | LinkedMatrix, order = 0) => {
		const list = c.numbers([data]);
		const ties = list.filter((value) => value === x).length;
		if (!ties) throw E.NA;
		const before = list.filter((value) => (order ? value < x : value > x)).length;
		return before + 1 + (average ? (ties - 1) / 2 : 0);
	});
rank('RANK RANK.EQ', false);
rank('RANK.AVG', true);
def('TRIMMEAN', 'rn', (c, data: Operand, share) => {
	const list = ascending(c.numbers([data]));
	needs(list.length > 0 && share >= 0 && share < 1);
	const cut = Math.floor(round15((list.length * share) / 2));
	return mean(list.slice(cut, list.length - cut));
});
/** Values with their frequency, in order of appearance. */
function tally(values: readonly number[]): Map<number, number> {
	const out = new Map<number, number>();
	for (const value of values) out.set(value, (out.get(value) ?? 0) + 1);
	return out;
}
function blankCell(c: CalcContext, arg: Operand): boolean {
	if (arg instanceof Matrix) return arg.data.length === 1 && arg.data[0] === null;
	const area = arg instanceof Reference ? arg.areas[0] : undefined;
	return !!area && area.r1 === area.r2 && area.c1 === area.c2 && c.calculator.cell(area.first, area.r1, area.c1) === null;
}
def('MODE MODE.SNGL', 'r*', (c, ...args) => {
	if (args.some((arg) => blankCell(c, arg))) throw E.VALUE;
	if (args.some((arg) => typeof arg === 'string')) throw E.NA;
	let best: number | undefined;
	let most = 1;
	for (const [value, count] of tally(c.numbers(args))) {
		if (count <= most) continue;
		best = value;
		most = count;
	}
	if (best === undefined) throw E.NA;
	return best;
});
def('MODE.MULT', 'r*', (c, ...args) => {
	const counts = [...tally(c.numbers(args))];
	const top = counts.reduce((max, [, count]) => Math.max(max, count), 1);
	if (top < 2) throw E.NA;
	const modes = counts.filter(([, count]) => count === top).map(([value]) => value);
	return new Matrix(modes.length, 1, modes);
});
def('FREQUENCY', 'rr', (c, data: Operand, bins: Operand) => {
	const limits = c.numbers([bins]);
	const order = limits.map((_, i) => i).sort((a, b) => limits[a]! - limits[b]!);
	const counts = new Array<number>(limits.length + 1).fill(0);
	for (const value of c.numbers([data])) {
		const at = order.find((i) => value <= limits[i]!);
		counts[at ?? limits.length]!++;
	}
	return new Matrix(counts.length, 1, counts);
});
def('PROB', 'mmnn?', (_, x: Matrix, p: Matrix, low, high = low) => {
	if (x.data.length !== p.data.length) throw E.NA;
	let total = 0;
	let inside = 0;
	x.data.forEach((value, i) => {
		const share = p.data[i]!;
		if (isError(value)) throw value;
		if (isError(share)) throw share;
		if (typeof value !== 'number' || typeof share !== 'number') return;
		needs(share > 0 && share <= 1);
		total += share;
		if (value >= low && value <= high) inside += share;
	});
	needs(Math.abs(total - 1) < 1e-7);
	return finite(inside);
});

// Two samples.
/** Pairs in which both values are numbers. */
function paired(a: Matrix, b: Matrix): { x: number[]; y: number[] } {
	if (a.data.length !== b.data.length) throw E.NA;
	const [x, y]: [number[], number[]] = [[], []];
	a.data.forEach((left, i) => {
		const right = b.data[i]!;
		if (isError(left)) throw left;
		if (isError(right)) throw right;
		if (typeof left !== 'number' || typeof right !== 'number') return;
		x.push(left);
		y.push(right);
	});
	return { x, y };
}
interface Fit {
	n: number;
	mx: number;
	my: number;
	sxx: number;
	syy: number;
	sxy: number;
}
function fit(x: readonly number[], y: readonly number[]): Fit {
	const [mx, my] = [mean(x), mean(y)];
	let sxy = 0;
	x.forEach((value, i) => (sxy += (value - mx) * (y[i]! - my)));
	return { n: x.length, mx, my, sxx: squares(x, mx), syy: squares(y, my), sxy };
}
const ratio = (a: number, b: number): number => {
	if (b === 0) throw E.DIV;
	return finite(a / b);
};
/** Functions of two matched samples; `known y` comes first where Excel has it so. */
const twoSamples = (names: string, minimum: number, run: (f: Fit) => number): void =>
	def(names, 'mm', (_, a: Matrix, b: Matrix) => {
		const { x, y } = paired(a, b);
		if (x.length < minimum) throw E.DIV;
		return finite(run(fit(x, y)));
	});
const correlation = ({ sxx, syy, sxy }: Fit): number => ratio(sxy, Math.sqrt(sxx * syy));
twoSamples('CORREL PEARSON', 1, correlation);
twoSamples('COVAR COVARIANCE.P', 1, ({ sxy, n }) => sxy / n);
twoSamples('COVARIANCE.S', 2, ({ sxy, n }) => sxy / (n - 1));
twoSamples('RSQ', 1, (f) => correlation(f) ** 2);
twoSamples('SLOPE', 1, ({ sxy, syy }) => ratio(sxy, syy));
twoSamples('INTERCEPT', 1, ({ sxy, syy, mx, my }) => mx - ratio(sxy, syy) * my);
twoSamples('STEYX', 3, ({ sxx, syy, sxy, n }) => {
	if (syy === 0) throw E.DIV;
	return Math.sqrt((sxx - sxy ** 2 / syy) / (n - 2));
});
def('FORECAST FORECAST.LINEAR', 'nmm', (_, at, known: Matrix, base: Matrix) => {
	const { x, y } = paired(known, base);
	const { sxy, syy, mx, my } = fit(x, y);
	const slope = ratio(sxy, syy);
	return finite(mx - slope * my + slope * at);
});
const zTest = (c: CalcContext, data: Operand, mu: number, sigma?: number): number => {
	const list = c.numbers([data]);
	if (!list.length) throw E.NA;
	if (list.length < 2) throw E.DIV;
	if (sigma !== undefined) needs(sigma > 0);
	const spread = sigma ?? Math.sqrt(variance(list, true));
	if (spread === 0) throw E.DIV;
	return finite(normalCdf(-(mean(list) - mu) / (spread / Math.sqrt(list.length))));
};
def('ZTEST Z.TEST', 'rnn?', (c, data: Operand, mu, sigma) => zTest(c, data, mu, sigma));
def('FTEST F.TEST', 'rr', (c, a: Operand, b: Operand) => {
	const [x, y] = [c.numbers([a]), c.numbers([b])];
	const [vx, vy] = [variance(x, true), variance(y, true)];
	if (vx === 0 || vy === 0) throw E.DIV;
	const { lower, upper } = fTails(vx / vy, x.length - 1, y.length - 1);
	return Math.min(1, 2 * Math.min(lower, upper));
});
def('TTEST T.TEST', 'mmnn', (_, a: Matrix, b: Matrix, tailsArg, kindArg) => {
	const [tails, kind] = [Math.trunc(tailsArg), Math.trunc(kindArg)];
	needs((tails === 1 || tails === 2) && kind >= 1 && kind <= 3);
	let t: number;
	let df: number;
	if (kind === 1) {
		const { x, y } = paired(a, b);
		const gaps = x.map((value, i) => value - y[i]!);
		t = ratio(mean(gaps), Math.sqrt(variance(gaps, true) / gaps.length));
		df = gaps.length - 1;
	} else {
		const list = (matrix: Matrix): number[] =>
			matrix.data.filter((value): value is number => {
				if (isError(value)) throw value;
				return typeof value === 'number';
			});
		const [x, y] = [list(a), list(b)];
		const [vx, vy] = [variance(x, true), variance(y, true)];
		const [n, m] = [x.length, y.length];
		if (kind === 2) {
			df = n + m - 2;
			const pooled = ((n - 1) * vx + (m - 1) * vy) / df;
			t = ratio(mean(x) - mean(y), Math.sqrt(pooled * (1 / n + 1 / m)));
		} else {
			const [p, q] = [vx / n, vy / m];
			t = ratio(mean(x) - mean(y), Math.sqrt(p + q));
			df = (p + q) ** 2 / (p ** 2 / (n - 1) + q ** 2 / (m - 1));
		}
	}
	return finite(tails * studentUpper(Math.abs(t), df));
});
def('CHITEST CHISQ.TEST', 'mm', (_, actual: Matrix, expected: Matrix) => {
	const { rows, cols } = actual;
	if (rows !== expected.rows || cols !== expected.cols || rows * cols < 2) throw E.NA;
	const { x, y } = paired(actual, expected);
	if (![actual, expected].every(({ data }) => data.some((value) => typeof value === 'number'))) throw E.DIV;
	let total = 0;
	x.forEach((value, i) => {
		if (y[i] === 0) throw E.DIV;
		total += (value - y[i]!) ** 2 / y[i]!;
	});
	needs(total >= 0);
	const df = rows > 1 && cols > 1 ? (rows - 1) * (cols - 1) : rows * cols - 1;
	return gammaTails(df / 2, total / 2).upper;
});

// Regression.
interface Regression {
	/** Intercept first, then one coefficient per variable. */
	beta: number[];
	errors: number[];
	r2: number;
	seY: number;
	f: number;
	df: number;
	regression: number;
	residual: number;
}
/** Least squares by orthogonal columns, centred when there is an intercept. */
function regress(y: readonly number[], x: readonly (readonly number[])[], constant: boolean): Regression {
	const n = y.length;
	const k = x.length;
	if (k > 64 || n * k > 1e6) throw new XlsUncalculated('array-too-large');
	const centers = x.map((column) => (constant ? mean(column) : 0));
	const middle = constant ? mean(y) : 0;
	const a = x.map((column, j) => column.map((value) => value - centers[j]!));
	const b = y.map((value) => value - middle);
	const norms = a.map((column) => Math.sqrt(column.reduce((t, value) => t + value * value, 0)));
	const r = a.map(() => new Array<number>(k).fill(0));
	const used: boolean[] = [];
	for (let j = 0; j < k; j++) {
		// Modified Gram-Schmidt; the second pass removes what rounding left behind.
		const column = a[j]!;
		for (let pass = 0; pass < 2; pass++) {
			for (let i = 0; i < j; i++) {
				if (!used[i]) continue;
				const dot = column.reduce((t, value, row) => t + value * a[i]![row]!, 0);
				r[i]![j]! += dot;
				for (let row = 0; row < n; row++) column[row]! -= dot * a[i]![row]!;
			}
		}
		const norm = Math.sqrt(column.reduce((t, value) => t + value * value, 0));
		used[j] = norm > 1e-13 * Math.max(norms[j]!, Number.MIN_VALUE);
		r[j]![j] = norm;
		if (used[j]) for (let row = 0; row < n; row++) column[row]! /= norm;
	}
	const rest = [...b];
	const q = a.map((column, j) => {
		if (!used[j]) return 0;
		const dot = column.reduce((t, value, row) => t + value * rest[row]!, 0);
		for (let row = 0; row < n; row++) rest[row]! -= dot * column[row]!;
		return dot;
	});
	const beta = new Array<number>(k).fill(0);
	const inverse = a.map(() => new Array<number>(k).fill(0));
	for (let j = k - 1; j >= 0; j--) {
		if (!used[j]) continue;
		let value = q[j]!;
		for (let i = j + 1; i < k; i++) value -= r[j]![i]! * beta[i]!;
		beta[j] = value / r[j]![j]!;
		inverse[j]![j] = 1 / r[j]![j]!;
		for (let c = j + 1; c < k; c++) {
			let total = 0;
			for (let i = j + 1; i <= c; i++) total += r[j]![i]! * inverse[i]![c]!;
			inverse[j]![c] = -total / r[j]![j]!;
		}
	}
	const total = b.reduce((t, value) => t + value * value, 0);
	const left = rest.reduce((t, value) => t + value * value, 0);
	const residual = left < total * 1e-29 ? 0 : left;
	const rank = used.filter(Boolean).length;
	const df = n - rank - (constant ? 1 : 0);
	const noise = df > 0 ? residual / df : 0;
	const covariance = (i: number, j: number): number =>
		inverse[i]!.reduce((t, value, c) => t + value * inverse[j]![c]!, 0);
	const errors = beta.map((_, i) => Math.sqrt(noise * covariance(i, i)));
	let lead = constant ? 1 / n : 0;
	if (constant)
		for (let i = 0; i < k; i++) for (let j = 0; j < k; j++) lead += centers[i]! * centers[j]! * covariance(i, j);
	const intercept = constant ? middle - beta.reduce((t, value, i) => t + value * centers[i]!, 0) : 0;
	return {
		beta: [intercept, ...beta],
		errors: [Math.sqrt(noise * lead), ...errors],
		r2: total === 0 ? 1 : (total - residual) / total,
		seY: Math.sqrt(noise),
		f: (total - residual) / rank / noise,
		df,
		regression: total - residual,
		residual,
	};
}
/** Known values as a list of samples and columns of variables. */
function samples(known: Matrix, base: Matrix | undefined): { y: number[]; x: number[][]; across: boolean } {
	const rows = grid(known);
	const y = rows.flat();
	const count = y.length;
	if (!base) return { y, x: [y.map((_, i) => i + 1)], across: known.rows === 1 && known.cols > 1 };
	const values = grid(base);
	if (known.cols === 1 && base.rows === count && (known.rows > 1 || base.cols > 1 || base.rows === 1))
		return { y, x: values[0]!.map((_, c) => values.map((row) => row[c]!)), across: false };
	if (known.rows === 1 && base.cols === count) return { y, x: values, across: true };
	if (known.rows === base.rows && known.cols === base.cols) return { y, x: [values.flat()], across: false };
	throw E.REF;
}
const optional = (c: CalcContext, operand: Operand | undefined): Matrix | undefined =>
	operand === undefined || operand === null ? undefined : c.matrix(operand);
const linest = (name: string, logs: boolean): void =>
	def(name, 'mr?x?x?', (c, known: Matrix, base?: Operand, constant: Scalar = true, detail: Scalar = false) => {
		const { y, x } = samples(known, optional(c, base));
		if (logs) needs(y.every((value) => value > 0));
		const target = logs ? y.map(Math.log) : y;
		const through = constant === null ? false : c.number(constant) !== 0;
		const { beta, errors, r2, seY, f, df, regression, residual } = regress(target, x, through);
		const shown = (value: number): number => finite(logs ? Math.exp(value) : value);
		const k = x.length;
		const at = (col: number): number => (col === k ? 0 : k - col);
		if (!c.number(detail)) return Matrix.of(1, k + 1, (_, col) => shown(beta[at(col)]!));
		const extra = [
			[r2, seY],
			[f, df],
			[regression, residual],
		];
		return Matrix.of(5, k + 1, (row, col) => {
			if (row === 0) return shown(beta[at(col)]!);
			if (row === 1) return at(col) === 0 && !through ? E.NA : finite(errors[at(col)]!);
			const value = extra[row - 2]![col];
			if (value === undefined) return E.NA;
			return Number.isFinite(value) ? value : E.NUM;
		});
	});
linest('LINEST', false);
linest('LOGEST', true);
const trend = (name: string, logs: boolean): void =>
	def(name, 'mr?r?x?', (c, known: Matrix, base?: Operand, fresh?: Operand, constant: Scalar = true) => {
		const bases = optional(c, base);
		const { y, x, across } = samples(known, bases);
		if (logs) needs(y.every((value) => value > 0));
		const { beta } = regress(logs ? y.map(Math.log) : y, x, constant === null ? false : c.number(constant) !== 0);
		const predict = (at: readonly number[]): number => {
			const value = at.reduce((total, item, i) => total + item * beta[i + 1]!, beta[0]!);
			return finite(logs ? Math.exp(value) : value);
		};
		const next = optional(c, fresh) ?? bases;
		if (!next) return new Matrix(known.rows, known.cols, y.map((_, i) => predict([i + 1])));
		const values = grid(next);
		if (x.length === 1) return Matrix.of(next.rows, next.cols, (row, col) => predict([values[row]![col]!]));
		if (across) {
			if (next.rows !== x.length) throw E.REF;
			return Matrix.of(1, next.cols, (_, col) => predict(values.map((row) => row[col]!)));
		}
		if (next.cols !== x.length) throw E.REF;
		return Matrix.of(next.rows, 1, (row) => predict(values[row]!));
	});
trend('TREND', false);
trend('GROWTH', true);

// Distributions.
def('GAMMALN GAMMALN.PRECISE', 'n', (_, x) => {
	needs(x > 0);
	return x === 1 || x === 2 ? 0 : finite(logGamma(x));
});
def('GAMMA', 'n', (_, x) => {
	needs(!(x <= 0 && Number.isInteger(x)));
	return finite(gamma(x));
});
def('NORMSDIST', 'n', (_, z) => normalCdf(z));
def('NORM.S.DIST', 'nb', (_, z, cumulative) => (cumulative ? normalCdf(z) : normalDensity(z)));
def('NORMSINV NORM.S.INV', 'n', (_, p) => normalInverse(p));
def('NORMDIST NORM.DIST', 'nnnb', (_, x, mu, sigma, cumulative) => {
	needs(sigma > 0);
	const z = (x - mu) / sigma;
	return finite(cumulative ? normalCdf(z) : (Math.exp((-z * z) / 2) / sigma) * NORMAL);
});
def('NORMINV NORM.INV', 'nnn', (_, p, mu, sigma) => {
	needs(sigma > 0);
	return finite(mu + sigma * normalInverse(p));
});
def('LOGNORMDIST', 'nnn', (_, x, mu, sigma) => {
	needs(x > 0 && sigma > 0);
	return normalCdf((Math.log(x) - mu) / sigma);
});
def('LOGNORM.DIST', 'nnnb', (_, x, mu, sigma, cumulative) => {
	needs(x > 0 && sigma > 0);
	const z = (Math.log(x) - mu) / sigma;
	return finite(cumulative ? normalCdf(z) : normalDensity(z) / (x * sigma));
});
def('LOGINV LOGNORM.INV', 'nnn', (_, p, mu, sigma) => {
	needs(sigma > 0);
	return finite(Math.exp(mu + sigma * normalInverse(p)));
});
def('PHI', 'n', (_, x) => normalDensity(x));
def('GAUSS', 'n', (_, z) => (Math.sign(z) * gammaTails(0.5, (z * z) / 2).lower) / 2);
def('STANDARDIZE', 'nnn', (_, x, mu, sigma) => {
	needs(sigma > 0);
	return finite((x - mu) / sigma);
});
def('CONFIDENCE CONFIDENCE.NORM', 'nnn', (_, alpha, sigma, size) => {
	const n = Math.trunc(size);
	needs(alpha > 0 && alpha < 1 && sigma > 0 && n >= 1);
	return finite((-normalInverse(alpha / 2) * sigma) / Math.sqrt(n));
});
def('CONFIDENCE.T', 'nnn', (_, alpha, sigma, size) => {
	const n = Math.trunc(size);
	needs(alpha > 0 && alpha < 1 && sigma > 0 && n >= 1);
	if (n === 1) throw E.DIV;
	return finite((studentUpperInverse(alpha / 2, n - 1) * sigma) / Math.sqrt(n));
});
def('FISHER', 'n', (_, x) => {
	needs(Math.abs(x) < 1);
	return Math.log((1 + x) / (1 - x)) / 2;
});
def('FISHERINV', 'n', (_, x) => {
	const power = exp(2 * x);
	return power === Infinity ? 1 : (power - 1) / (power + 1);
});
def('EXPONDIST EXPON.DIST', 'nnb', (_, x, lambda, cumulative) => {
	needs(x >= 0 && lambda > 0);
	return finite(cumulative ? -Math.expm1(-lambda * x) : lambda * Math.exp(-lambda * x));
});
def('WEIBULL WEIBULL.DIST', 'nnnb', (_, x, alpha, beta, cumulative) => {
	needs(x >= 0 && alpha > 0 && beta > 0);
	const power = x === 0 ? 0 : finite(exp(alpha * log(x / beta)));
	if (cumulative) return -exponentialLessOne(-power);
	const scale = finite(exp(alpha * log(beta)));
	if (scale === 0) throw E.DIV;
	if (x === 0) return 0;
	return finite((alpha / scale) * exp((alpha - 1) * log(x)) * exp(-power));
});
def('POISSON POISSON.DIST', 'nnb', (_, count, mu, cumulative) => {
	const x = Math.trunc(count);
	// Excel does not check the mean where nothing is counted.
	if (x === 0 && mu < 0) return finite(Math.exp(-mu));
	needs(x >= 0 && mu >= 0);
	return cumulative ? (mu === 0 ? 1 : gammaTails(x + 1, mu).upper) : poissonDensity(x, mu);
});
def('GAMMADIST GAMMA.DIST', 'nnnb', (_, x, alpha, beta, cumulative) => {
	needs(x >= 0 && alpha > 0 && beta > 0);
	if (cumulative) return gammaTails(alpha, x / beta).lower;
	if (x === 0) {
		needs(alpha > 1);
		return 0;
	}
	return finite((poissonDensity(alpha, x / beta) * alpha) / x);
});
const gammaInverse = (p: number, alpha: number): number => {
	const cdf = (x: number): number => gammaTails(alpha, x).lower;
	return p === 0 ? 0 : solve(cdf, p, 0, bracket(cdf, p, 1));
};
def('GAMMAINV GAMMA.INV', 'nnn', (_, p, alpha, beta) => {
	needs(p >= 0 && p < 1 && alpha > 0 && beta > 0);
	return finite(gammaInverse(p, alpha) * beta);
});
const freedom = (df: number): number => {
	const n = Math.trunc(df);
	needs(n >= 1 && n <= 1e10);
	return n;
};
def('CHIDIST CHISQ.DIST.RT', 'nn', (_, x, df) => {
	const n = freedom(df);
	needs(x >= 0);
	return gammaTails(n / 2, x / 2).upper;
});
def('CHISQ.DIST', 'nnb', (_, x, df, cumulative) => {
	const n = freedom(df);
	needs(x >= 0);
	if (cumulative) return gammaTails(n / 2, x / 2).lower;
	if (x === 0) {
		needs(n >= 2);
		return n === 2 ? 0.5 : 0;
	}
	return finite((poissonDensity(n / 2, x / 2) * n) / 2 / x);
});
def('CHISQ.INV', 'nn', (_, p, df) => {
	const n = freedom(df);
	needs(p >= 0 && p < 1);
	return finite(2 * gammaInverse(p, n / 2));
});
def('CHIINV CHISQ.INV.RT', 'nn', (_, p, df) => {
	const n = freedom(df);
	needs(p > 0 && p <= 1);
	if (p === 1) return 0;
	const tail = (x: number): number => gammaTails(n / 2, x).upper;
	return finite(2 * solve(tail, p, 0, bracket(tail, p, 1)));
});
def('TDIST', 'nnn', (_, x, df, tailsArg) => {
	const n = freedom(df);
	const tails = Math.trunc(tailsArg);
	needs(x >= 0 && (tails === 1 || tails === 2));
	// Excel starts from the share n / (n + x * x), where a very small x is lost.
	return tails * (n / (n + x * x) === 1 ? 0.5 : studentUpper(x, n));
});
def('T.DIST', 'nnb', (_, x, df, cumulative) => {
	if (df < 1 && !cumulative) throw E.DIV;
	const n = freedom(df);
	return finite(cumulative ? studentUpper(-x, n) : studentDensity(x, n));
});
def('T.DIST.RT', 'nn', (_, x, df) => studentUpper(x, freedom(df)));
def('T.DIST.2T', 'nn', (_, x, df) => {
	needs(x >= 0);
	return 2 * studentUpper(x, freedom(df));
});
def('TINV T.INV.2T', 'nn', (_, p, df) => {
	const n = freedom(df);
	if (p === 0 && n === 1) throw E.DIV;
	// Excel takes the share of both tails up to 2, where the value is negative.
	needs(p > 0 && p < 2);
	return finite(p > 1 ? -studentUpperInverse(1 - p / 2, n) : studentUpperInverse(p / 2, n));
});
def('T.INV', 'nn', (_, p, df) => {
	const n = freedom(df);
	if (p === 0 && n === 1) throw E.DIV;
	needs(p > 0 && p < 1);
	return finite(p < 0.5 ? -studentUpperInverse(p, n) : studentUpperInverse(1 - p, n));
});
def('FDIST F.DIST.RT', 'nnn', (_, x, d1, d2) => {
	const [n, m] = [freedom(d1), freedom(d2)];
	needs(x >= 0);
	return fTails(x, n, m).upper;
});
def('F.DIST', 'nnnb', (_, x, d1, d2, cumulative) => {
	const [n, m] = [freedom(d1), freedom(d2)];
	needs(x >= 0);
	if (cumulative) return fTails(x, n, m).lower;
	if (x === 0) {
		needs(n >= 2);
		return n === 2 ? 1 : 0;
	}
	// Beta density of n x / (n x + m), scaled.
	const total = n * x + m;
	const p = (n * x) / total;
	const density = binomialDensity(n / 2, (n + m) / 2, p, m / total) * ((n / 2) * (m / 2)) / ((n + m) / 2);
	return finite(density / x);
});
def('FINV F.INV.RT', 'nnn', (_, p, d1, d2) => {
	const [n, m] = [freedom(d1), freedom(d2)];
	needs(p > 0 && p <= 1);
	if (p === 1) return 0;
	const tail = (x: number): number => fTails(x, n, m).upper;
	return finite(solve(tail, p, 0, bracket(tail, p, 1)));
});
def('F.INV', 'nnn', (_, p, d1, d2) => {
	const [n, m] = [freedom(d1), freedom(d2)];
	needs(p >= 0 && p < 1);
	if (p === 0) return 0;
	const tail = (x: number): number => fTails(x, n, m).lower;
	return finite(solve(tail, p, 0, bracket(tail, p, 1)));
});
function betaPosition(x: number, alpha: number, beta: number, a: number, b: number): number {
	needs(alpha > 0 && beta > 0 && a < b && x >= a && x <= b);
	return (x - a) / (b - a);
}
def('BETADIST', 'nnnn?n?', (_, x, alpha, beta, a = 0, b = 1) =>
	betaTails(alpha, beta, betaPosition(x, alpha, beta, a, b)).lower,
);
def('BETA.DIST', 'nnnbn?n?', (_, x, alpha, beta, cumulative, a = 0, b = 1) => {
	const p = betaPosition(x, alpha, beta, a, b);
	if (cumulative) return betaTails(alpha, beta, p).lower;
	needs(!(p === 0 && alpha <= 1) && !(p === 1 && beta <= 1));
	if (p === 0 || p === 1) return 0;
	const density = (binomialDensity(alpha, alpha + beta, p) * alpha * beta) / (alpha + beta);
	return finite(density / (p * (1 - p)) / (b - a));
});
def('BETAINV BETA.INV', 'nnnn?n?', (_, p, alpha, beta, a = 0, b = 1) => {
	needs(p > 0 && p < 1 && alpha > 0 && beta > 0 && a < b);
	return finite(a + (b - a) * solve((x) => betaTails(alpha, beta, x).lower, p, 0, 1));
});
/** `P(X <= x)` of a binomial distribution. */
const binomialCdf = (x: number, n: number, p: number): number =>
	x >= n ? 1 : x < 0 ? 0 : betaTails(x + 1, n - x, p).upper;
def('BINOMDIST BINOM.DIST', 'nnnb', (_, count, trials, p, cumulative) => {
	const [x, n] = [Math.trunc(count), Math.trunc(trials)];
	needs(x >= 0 && x <= n && p >= 0 && p <= 1);
	needs(cumulative || !(x === 0 && n > 0 && p === 1));
	return cumulative ? binomialCdf(x, n, p) : binomialDensity(x, n, p);
});
def('BINOM.DIST.RANGE', 'nnnn?', (_, trials, p, from, to = from) => {
	const [n, a, b] = [Math.trunc(trials), Math.trunc(from), Math.trunc(to)];
	needs(n >= 0 && p >= 0 && p <= 1 && a >= 0 && a <= n && b >= a && b <= n);
	if (b - a > 1000) return binomialCdf(b, n, p) - binomialCdf(a - 1, n, p);
	let total = 0;
	for (let x = a; x <= b; x++) total += binomialDensity(x, n, p);
	return total;
});
def('CRITBINOM BINOM.INV', 'nnn', (_, trials, p, alpha) => {
	const n = Math.trunc(trials);
	needs(n >= 0 && p > 0 && p < 1 && alpha > 0 && alpha < 1);
	let [low, high] = [0, n];
	while (low < high) {
		const middle = Math.floor((low + high) / 2);
		if (binomialCdf(middle, n, p) * (1 + 1e-14) >= alpha) high = middle;
		else low = middle + 1;
	}
	// Rounding decides whether Excel takes a share that no success at all just reaches, or one of a few digits such as half of an even chance.
	const tie = Math.abs(binomialCdf(low, n, p) - alpha) <= alpha * 1e-13;
	if (tie && low < n && (low === 0 || Number(alpha.toPrecision(13)) === alpha)) throw new XlsUncalculated('undocumented-algorithm');
	return low;
});
const negativeBinomial = (f: number, s: number, p: number): number =>
	(binomialDensity(s, f + s, p) * s) / (f + s);
def('NEGBINOMDIST', 'nnn', (_, failures, successes, p) => {
	needs(p < 1);
	const [f, s] = [Math.trunc(failures), Math.trunc(successes)];
	needs(p > 0 && f >= 0 && s >= 1);
	return negativeBinomial(f, s, p);
});
def('NEGBINOM.DIST', 'nnnb', (_, failures, successes, p, cumulative) => {
	needs(p < 1);
	const [f, s] = [Math.trunc(failures), Math.trunc(successes)];
	needs(p > 0 && f >= 0 && s >= 1);
	return cumulative ? betaTails(s, f + 1, p).lower : negativeBinomial(f, s, p);
});
function hypergeometric(x: number, n: number, good: number, all: number): number {
	if (x < 0 || x > n || x > good || n - x > all - good) return 0;
	if (all === 0) return 1;
	const p = n / all;
	return (
		(binomialDensity(x, good, p) * binomialDensity(n - x, all - good, p)) / binomialDensity(n, all, p)
	);
}
const hypergeometricArgs = (args: readonly number[]): [number, number, number, number] => {
	const [x, n, good, all] = args.map(Math.trunc) as [number, number, number, number];
	needs(x >= 0 && n >= 0 && good >= 0 && all >= 0 && n <= all && good <= all);
	return [x, n, good, all];
};
def('HYPGEOMDIST', 'nnnn', (_, ...args) => {
	const [x, n, good, all] = hypergeometricArgs(args);
	return hypergeometric(x, n, good, all);
});
def('HYPGEOM.DIST', 'nnnnb', (_, a, b, cc, d, cumulative) => {
	const [x, n, good, all] = hypergeometricArgs([a, b, cc, d]);
	if (!cumulative) return hypergeometric(x, n, good, all);
	if (x > 1e6) throw new XlsUncalculated('calculation-too-large');
	let total = 0;
	for (let i = 0; i <= x; i++) total += hypergeometric(i, n, good, all);
	return Math.min(1, total);
});
def('ERF', 'aa?', (_, low, high?: number) => (high === undefined ? erf(low) : erf(high) - erf(low)));
def('ERF.PRECISE', 'n', (_, x) => erf(x));
def('ERFC', 'a', (_, x) => erfc(x));
def('ERFC.PRECISE', 'n', (_, x) => erfc(x));

// Subtotals.
const TOTALS: readonly ((values: number[]) => number)[] = [
	mean,
	(values) => values.length,
	(values) => values.length,
	most,
	least,
	(values) => (values.length ? values.reduce((a, b) => a * b, 1) : 0),
	(values) => Math.sqrt(variance(values, true)),
	(values) => Math.sqrt(variance(values, false)),
	sum,
	(values) => variance(values, true),
	(values) => variance(values, false),
];
/** Values of ranges without the results of other subtotals and, if asked, hidden rows. */
function visible(
	c: CalcContext,
	ranges: readonly Operand[],
	options: { hidden: boolean; errors: boolean; nested: boolean },
): Scalar[] {
	const out: Scalar[] = [];
	for (const range of ranges) {
		if (!(range instanceof Reference)) {
			if (range instanceof Matrix) {
				const linked = range instanceof LinkedMatrix;
				for (const value of range.data) if (!(linked && value === null) && !(options.errors && isError(value))) out.push(value);
				continue;
			}
			throw isError(range) ? range : E.VALUE;
		}
		c.each(range, (value, entry, row, tab) => {
			const sheet = c.calculator.workbook.sheets[tab!]!;
			if (sheet.hiddenRows.has(row!)) {
				if (options.hidden) return;
				// Excel leaves out filtered rows only; the file does not tell them apart.
				if (sheet.filtered) throw new XlsUncalculated('filtered-rows');
			}
			if (options.nested && entry?.unit && c.calculator.isSubtotal(entry.unit)) return;
			if (isError(value) && options.errors) return;
			out.push(value);
		});
	}
	return out;
}
def('SUBTOTAL', 'nL*', (c, code, ...ranges: (Reference | LinkedMatrix)[]) => {
	const id = Math.trunc(code);
	const kind = id > 100 ? id - 100 : id;
	if (kind < 1 || kind > 11) throw E.VALUE;
	const values = visible(c, ranges, { hidden: id > 100, errors: false, nested: true });
	if (kind === 3) return values.length;
	return aggregate(kind, values);
});
function aggregate(kind: number, values: readonly Scalar[]): number {
	const numbers: number[] = [];
	for (const value of values) {
		if (typeof value === 'number') numbers.push(value);
		else if (isError(value) && kind !== 2) throw value;
	}
	return finite(TOTALS[kind - 1]!(numbers));
}
def('AGGREGATE', 'nnr*', (c, code, mode, ...rest: Operand[]) => {
	const [kind, option] = [Math.trunc(code), Math.trunc(mode)];
	if (kind < 1 || kind > 19 || option < 0 || option > 7 || !rest.length) throw E.VALUE;
	const options = {
		hidden: [1, 3, 5, 7].includes(option),
		errors: [2, 3, 6, 7].includes(option),
		nested: option < 4,
	};
	if (kind <= 13) {
		if (rest.some((item) => !(item instanceof Reference))) throw E.VALUE;
		const values = visible(c, rest, options);
		if (kind === 3) return values.length;
		if (kind <= 11) return aggregate(kind, values);
		const numbers = values.flatMap((value) => {
			if (isError(value)) throw value;
			return typeof value === 'number' ? [value] : [];
		});
		if (kind === 12) return median(numbers);
		if (!numbers.length) throw E.NA;
		return STATS.get('MODE')!.run(c, new Matrix(1, numbers.length, numbers));
	}
	const [data, k] = rest;
	if (k === undefined) throw E.VALUE;
	const values = visible(c, [data!], options).filter((value) => value !== null);
	const list = new Matrix(1, Math.max(1, values.length), values.length ? values : [null]);
	const name = ['LARGE', 'SMALL', 'PERCENTILE', 'QUARTILE', 'PERCENTILE.EXC', 'QUARTILE.EXC'][kind - 14]!;
	const pick = STATS.get(name)!;
	const places = c.values(k);
	if (!(places instanceof Matrix)) return pick.run(c, list, c.number(places));
	return Matrix.of(places.rows, places.cols, (row, col) => {
		try {
			return pick.run(c, list, c.number(places.at(row, col))) as Scalar;
		} catch (error) {
			if (isError(error)) return error;
			throw error;
		}
	});
});
