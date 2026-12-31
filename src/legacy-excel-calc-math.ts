/**
 * Arithmetic, trigonometric, matrix and conditional-sum functions of the
 * formula calculator.
 *
 * @module legacy-excel-calc-math
 */
import { criterion } from './legacy-excel-calc-criteria.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { combinations, factorial } from './legacy-excel-calc-distributions.js';
import { power, type CalcContext } from './legacy-excel-calc-engine.js';
import {
	E,
	finite,
	isError,
	Matrix,
	Reference,
	round15,
	roundTo,
	shift,
	sum,
	XlsUncalculated,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const MATH: FunctionTable = new Map();
const def = definer(MATH);

const simple: Readonly<Record<string, (x: number) => number>> = {
	ABS: Math.abs,
	SIGN: Math.sign,
	INT: (x) => Math.floor(round15(x)),
	SIN: sin,
	COS: cos,
	TAN: (x) => sin(x) / cos(x),
	ATAN: Math.atan,
	EXP: Math.exp,
	SINH: Math.sinh,
	COSH: Math.cosh,
	TANH: Math.tanh,
	ASINH: (x) => Math.sign(x) * Math.log(Math.abs(x) + Math.sqrt(x * x + 1)),
	RADIANS: (x) => (x / 180) * Math.PI,
	DEGREES: (x) => (x / Math.PI) * 180,
	SEC: (x) => 1 / cos(x),
	SECH: (x) => 1 / Math.cosh(x),
	ACOT: (x) => (x === 0 ? Math.PI / 2 : Math.atan(1 / x) + (x < 0 ? Math.PI : 0)),
};
for (const [name, run] of Object.entries(simple)) def(name, 'n', (_, x) => finite(run(x)));

/** Functions with a limited domain. */
const bounded = (name: string, inside: (x: number) => boolean, run: (x: number) => number): void =>
	def(name, 'n', (_, x) => {
		if (!inside(x)) throw E.NUM;
		return finite(run(x));
	});
bounded('SQRT', (x) => x >= 0, Math.sqrt);
bounded('LN', (x) => x > 0, Math.log);
bounded('LOG10', (x) => x > 0, log10);
bounded('ASIN', (x) => Math.abs(x) <= 1, Math.asin);
bounded('ACOS', (x) => Math.abs(x) <= 1, Math.acos);
bounded('ACOSH', (x) => x >= 1, Math.acosh);
bounded('ATANH', (x) => Math.abs(x) < 1, Math.atanh);
bounded('ACOTH', (x) => Math.abs(x) > 1, (x) => Math.atanh(1 / x));
def('SQRTPI', 'a', (_, x) => {
	if (x < 0) throw E.NUM;
	return finite(Math.sqrt(x * Math.PI));
});
const inverse = (name: string, run: (x: number) => number): void =>
	def(name, 'n', (_, x) => {
		if (x === 0) throw E.DIV;
		return finite(1 / run(x));
	});
inverse('COT', (x) => sin(x) / cos(x));
inverse('COTH', Math.tanh);
inverse('CSC', sin);
inverse('CSCH', Math.sinh);

/**
 * Excel reduces angles with a slightly longer pi than a double holds, which
 * shows where the result is close to zero. The parts multiply without rounding.
 */
const QUARTER = [1.5707963109016418, 1.5893254712295857e-8, 6.1257422745431e-17] as const;
function reduce(x: number): { rest: number; quadrant: number } {
	if (Math.abs(x) >= 2 ** 27) throw E.NUM;
	const count = Math.abs(x) <= Math.PI / 4 ? 0 : Math.round(x / (Math.PI / 2));
	const rest = x - count * QUARTER[0] - count * QUARTER[1] - count * QUARTER[2];
	return { rest, quadrant: ((count % 4) + 4) % 4 };
}
function sin(x: number): number {
	const { rest, quadrant } = reduce(x);
	const value = quadrant % 2 ? Math.cos(rest) : Math.sin(rest);
	return quadrant > 1 ? -value : value;
}
function cos(x: number): number {
	const { rest, quadrant } = reduce(x);
	const value = quadrant % 2 ? Math.sin(rest) : Math.cos(rest);
	return quadrant === 1 || quadrant === 2 ? -value : value;
}

/** Exact for powers of ten, which `Math.log10` already is. */
function log10(x: number): number {
	return Math.log10(x);
}

def('PI', '', () => Math.PI);
def('ATAN2', 'nn', (_, x, y) => {
	if (x === 0 && y === 0) throw E.DIV;
	return finite(Math.atan2(y, x));
});
def('LOG', 'nn?', (_, x, base = 10) => {
	if (x <= 0 || base <= 0) throw E.NUM;
	if (base === 1) throw E.DIV;
	return finite(base === 10 ? log10(x) : base === 2 ? Math.log2(x) : Math.log(x) / Math.log(base));
});
def('POWER', 'nn', (_, x, y) => power(x, y));
def('MOD', 'nn', (_, x, y) => {
	if (y === 0) throw E.DIV;
	if (Math.abs(x / y) >= 1125900000000) throw E.NUM;
	const rest = x % y;
	return finite(rest && rest < 0 !== y < 0 ? rest + y : rest);
});
def('QUOTIENT', 'aa', (_, x, y) => {
	if (y === 0) throw E.DIV;
	return finite(Math.trunc(x / y));
});

// Rounding.
def('ROUND', 'nn', (_, x, digits) => finite(roundTo(x, digits)));
const directed = (x: number, digits: number, up: boolean): number => {
	const places = Math.trunc(digits);
	if (places > 20 || x === 0) return x;
	const scaled = round15(shift(Math.abs(x), places));
	return finite(shift(Math.sign(x) * (up ? Math.ceil(scaled) : Math.floor(scaled)), -places));
};
def('ROUNDUP', 'nn', (_, x, digits) => directed(x, digits, true));
def('ROUNDDOWN', 'nn', (_, x, digits) => directed(x, digits, false));
def('TRUNC', 'nn?', (_, x, digits = 0) => directed(x, digits, false));
const away = (x: number): number => Math.sign(x) * Math.ceil(round15(Math.abs(x)));
def('EVEN', 'n', (_, x) => away(x / 2) * 2);
def('ODD', 'n', (_, x) => {
	if (x === 0) return 1;
	const whole = Math.abs(away(x));
	return Math.sign(x) * (whole % 2 ? whole : whole + 1);
});
const multiple = (x: number, step: number, up: boolean): number => {
	const count = round15(x / step);
	return finite((up ? Math.ceil(count) : Math.floor(count)) * step);
};
def('CEILING', 'nn', (_, x, step) => {
	if (x > 0 && step < 0) throw E.NUM;
	return step === 0 || x === 0 ? 0 : multiple(x, step, true);
});
def('FLOOR', 'nn', (_, x, step) => {
	if (x > 0 && step < 0) throw E.NUM;
	if (x === 0) return 0;
	if (step === 0) throw E.DIV;
	return multiple(x, step, false);
});
def('CEILING.PRECISE ISO.CEILING', 'nn?', (_, x, step = 1) =>
	step === 0 ? 0 : multiple(x, Math.abs(step), true),
);
def('FLOOR.PRECISE', 'nn?', (_, x, step = 1) => (step === 0 ? 0 : multiple(x, Math.abs(step), false)));
def('CEILING.MATH', 'nn?n?', (_, x, step = 1, mode = 0) =>
	step === 0 ? 0 : multiple(x, Math.abs(step), !(x < 0 && mode !== 0)),
);
def('FLOOR.MATH', 'nn?n?', (_, x, step = 1, mode = 0) =>
	step === 0 ? 0 : multiple(x, Math.abs(step), x < 0 && mode !== 0),
);
def('MROUND', 'aa', (_, x, step) => {
	if (x === 0 || step === 0) return 0;
	if (x * step < 0) throw E.NUM;
	const parts = x / step;
	const whole = Math.floor(parts);
	// Excel forgives a half its last digits, but only as far as this.
	return finite(step * (parts - whole >= 0.5 - 5e-15 ? whole + 1 : whole));
});

// Whole numbers.
const WHOLE = 2 ** 31;
def('FACT', 'n', (_, x) => {
	if (x < 0) throw E.NUM;
	return finite(factorial(Math.floor(x)));
});
def('FACTDOUBLE', 'a', (_, x) => {
	const n = Math.floor(x);
	if (n < -1) throw E.NUM;
	let product = 1;
	for (let i = n; i > 1 && Number.isFinite(product); i -= 2) product *= i;
	return finite(product);
});
def('COMBIN', 'nn', (_, n, k) => {
	const [a, b] = [Math.trunc(n), Math.trunc(k)];
	if (a < 0 || b < 0 || a < b || a >= WHOLE) throw E.NUM;
	return finite(combinations(a, b));
});
def('COMBINA', 'nn', (_, n, k) => {
	const [a, b] = [Math.trunc(n), Math.trunc(k)];
	if (a < 0 || b < 0 || (a === 0 && b > 0) || a >= WHOLE) throw E.NUM;
	return b === 0 ? 1 : finite(combinations(a + b - 1, b));
});
def('PERMUT', 'nn', (_, n, k) => {
	const [a, b] = [Math.trunc(n), Math.trunc(k)];
	if (a < 0 || b < 0 || a < b || a >= WHOLE) throw E.NUM;
	let product = 1;
	for (let i = 0; i < b && Number.isFinite(product); i++) product *= a - i;
	return finite(product);
});
def('PERMUTATIONA', 'nn', (_, n, k) => {
	const [a, b] = [Math.trunc(n), Math.trunc(k)];
	if (a < 0 || b < 0 || a >= WHOLE) throw E.NUM;
	return finite(a ** b);
});
const wholes = (c: CalcContext, args: readonly Operand[]): number[] =>
	c.numbers(args).map((value) => {
		const n = Math.trunc(value);
		if (n < 0 || n >= 2 ** 53) throw E.NUM;
		return n;
	});
const divisor = (a: number, b: number): number => {
	let [x, y] = [a, b];
	while (y) [x, y] = [y, x % y];
	return x;
};
def('GCD', 'r*', (c, ...args) => wholes(c, args).reduce(divisor, 0));
def('LCM', 'r*', (c, ...args) => {
	const list = wholes(c, args);
	if (list.includes(0)) return 0;
	const result = list.reduce((a, b) => (a / divisor(a, b)) * b, 1);
	if (result >= 2 ** 53) throw E.NUM;
	return result;
});
def('MULTINOMIAL', 'r*', (c, ...args) => {
	let total = 0;
	let result = 1;
	for (const n of wholes(c, args)) {
		total += n;
		result *= combinations(total, n);
	}
	if (total > 170) throw E.NUM;
	return finite(Math.round(result) === result || result > 1e15 ? result : Math.round(result));
});
const parity = (x: number): number => Math.abs(Math.trunc(x)) % 2;
def('ISEVEN', 'a', (_, x) => parity(x) === 0);
def('ISODD', 'a', (_, x) => parity(x) === 1);
def('RAND', '', (c) => c.calculator.workbook.random());
def('RANDBETWEEN', 'aa', (c, low, high) => {
	const [a, b] = [Math.ceil(low), Math.floor(high)];
	if (a > b) throw E.NUM;
	return a + Math.floor(c.calculator.workbook.random() * (b - a + 1));
});

const NUMERALS: readonly (readonly [number, string])[] = [
	[1000, 'M'],
	[900, 'CM'],
	[500, 'D'],
	[400, 'CD'],
	[100, 'C'],
	[90, 'XC'],
	[50, 'L'],
	[40, 'XL'],
	[10, 'X'],
	[9, 'IX'],
	[5, 'V'],
	[4, 'IV'],
	[1, 'I'],
];
/** Shorter forms allow subtracting from ever larger numerals. */
const CONCISE: readonly (readonly (readonly [number, string])[])[] = [
	[],
	[
		[950, 'LM'],
		[450, 'LD'],
		[95, 'VC'],
		[45, 'VL'],
	],
	[
		[990, 'XM'],
		[490, 'XD'],
		[99, 'IC'],
		[49, 'IL'],
	],
	[
		[995, 'VM'],
		[495, 'VD'],
	],
	[
		[999, 'IM'],
		[499, 'ID'],
	],
];
def('ROMAN', 'nx?', (c, x, form: Scalar = 0) => {
	let rest = Math.trunc(x);
	const level = form === true ? 0 : form === false ? 4 : Math.trunc(c.number(form));
	if (rest < 0 || rest > 3999 || level < 0 || level > 4) throw E.VALUE;
	const table = [...NUMERALS, ...CONCISE.slice(0, level + 1).flat()].sort((a, b) => b[0] - a[0]);
	let text = '';
	for (const [value, numeral] of table) {
		while (rest >= value) {
			text += numeral;
			rest -= value;
		}
	}
	return text;
});
def('ARABIC', 't', (_, source: string) => {
	const text = source.trim().toUpperCase();
	const negative = text.startsWith('-');
	const digits = negative ? text.slice(1) : text;
	if (!/^[MDCLXVI]*$/.test(digits) || text.length > 255) throw E.VALUE;
	const values = [...digits].map((char) => NUMERALS.find(([, numeral]) => numeral === char)![0]);
	let largest = 0;
	const total = values.reduceRight((acc, value) => {
		if (value < largest) return acc - value;
		largest = value;
		return acc + value;
	}, 0);
	return negative ? 0 - total : total;
});
def('BASE', 'nnn?', (_, value, radix, length = 0) => {
	const [n, r, size] = [Math.trunc(value), Math.trunc(radix), Math.trunc(length)];
	if (n < 0 || n >= 2 ** 53 || r < 2 || r > 36 || size < 0 || size > 255) throw E.NUM;
	return n.toString(r).toUpperCase().padStart(size, '0');
});
def('DECIMAL', 'tn', (_, source: string, radix) => {
	const r = Math.trunc(radix);
	if (r < 2 || r > 36) throw E.NUM;
	let text = source.trim().toUpperCase();
	if (r === 16) text = text.replace(/^0?X/, '').replace(/H$/, '');
	if (r === 2) text = text.replace(/^0?B/, '').replace(/B$/, '');
	if (text.length > 255) throw E.VALUE;
	let total = 0;
	for (const char of text) {
		const digit = parseInt(char, 36);
		if (!(digit < r)) throw E.NUM;
		total = total * r + digit;
	}
	return finite(total);
});

// Sums.
def('SUM', 'r*', (c, ...args) => sum(c.numbers(args)));
def('SUMSQ', 'r*', (c, ...args) => sum(c.numbers(args).map((x) => x * x)));
def('PRODUCT', 'r*', (c, ...args) => {
	const list = c.numbers(args);
	return list.length ? finite(list.reduce((a, b) => a * b, 1)) : 0;
});
def('SUMPRODUCT', 'm*', (_, ...args: Matrix[]) => {
	const [first] = args as [Matrix];
	if (args.some((item) => item.rows !== first.rows || item.cols !== first.cols)) throw E.VALUE;
	let total = 0;
	for (let i = 0; i < first.data.length; i++) {
		let product = 1;
		for (const { data } of args) {
			const value = data[i]!;
			if (isError(value)) throw value;
			product *= typeof value === 'number' ? value : 0;
		}
		total += product;
	}
	return finite(total);
});
const pairs = (names: string, term: (x: number, y: number) => number): void =>
	def(names, 'mm', (_, a: Matrix, b: Matrix) => {
		if (a.data.length !== b.data.length) throw E.NA;
		let total = 0;
		a.data.forEach((x, i) => {
			const y = b.data[i]!;
			if (isError(x)) throw x;
			if (isError(y)) throw y;
			if (typeof x === 'number' && typeof y === 'number') total += term(x, y);
		});
		if (![a, b].every(({ data }) => data.some((value) => typeof value === 'number'))) throw E.DIV;
		return finite(total);
	});
pairs('SUMXMY2', (x, y) => (x - y) ** 2);
pairs('SUMX2MY2', (x, y) => x * x - y * y);
pairs('SUMX2PY2', (x, y) => x * x + y * y);
def('SERIESSUM', 'aaar', (c, x, n, m, coefficients: Operand) =>
	finite(c.numbers([coefficients]).reduce((total, a, i) => total + a * power(x, n + i * m), 0)),
);

/** Cells of the sum range that belong to matching cells of the tested ranges. */
function selected(
	c: CalcContext,
	target: Reference,
	tests: readonly (readonly [Reference, Scalar])[],
	stretch: boolean,
): { values: Scalar[]; matched: number } {
	const matchers = tests.map(([, test]) => criterion(test, c.rules));
	const areas = tests.map(([range]) => single(range));
	const [first] = areas as [ReturnType<typeof single>];
	const rows = first.r2 - first.r1 + 1;
	const cols = first.c2 - first.c1 + 1;
	const goal = single(target);
	const sizes = stretch ? areas : [...areas, goal];
	if (sizes.some((area) => area.r2 - area.r1 + 1 !== rows || area.c2 - area.c1 + 1 !== cols)) throw E.VALUE;
	const blank = matchers.every((matches) => matches(null));
	const values: Scalar[] = [];
	const { calculator } = c;
	if (!blank) {
		// Only stored cells can match; walk those of a test that blanks fail.
		const lead = matchers.findIndex((matches) => !matches(null));
		const area = areas[lead]!;
		calculator.visitAll(area, (value, row, col) => {
			if (!matchers[lead]!(value)) return;
			const [dr, dc] = [row - area.r1, col - area.c1];
			const all = areas.every(
				(other, i) => i === lead || matchers[i]!(calculator.cell(other.first, other.r1 + dr, other.c1 + dc)),
			);
			if (all) values.push(at(dr, dc));
		});
		return { values, matched: values.length };
	}
	if (tests.length === 1) {
		// Blank cells match: count them without visiting each one.
		let stored = 0;
		let hits = 0;
		const skipped = new Set<number>();
		calculator.visitAll(first, (value, row, col) => {
			stored++;
			if (matchers[0]!(value)) hits++;
			else skipped.add((row - first.r1) * cols + col - first.c1);
		});
		const sums = { first: goal.first, last: goal.first, r1: goal.r1, c1: goal.c1, r2: Math.min(65535, goal.r1 + rows - 1), c2: Math.min(255, goal.c1 + cols - 1) };
		calculator.visitAll(sums, (value, row, col) => {
			if (!skipped.has((row - goal.r1) * cols + col - goal.c1)) values.push(value);
		});
		return { values, matched: rows * cols - stored + hits };
	}
	let matched = 0;
	for (let dr = 0; dr < rows; dr++) {
		for (let dc = 0; dc < cols; dc++) {
			if (!areas.every((area, i) => matchers[i]!(calculator.cell(area.first, area.r1 + dr, area.c1 + dc))))
				continue;
			matched++;
			values.push(at(dr, dc));
		}
	}
	return { values, matched };

	function at(dr: number, dc: number): Scalar {
		const [row, col] = [goal.r1 + dr, goal.c1 + dc];
		return row > 65535 || col > 255 ? null : calculator.cell(goal.first, row, col);
	}
}
function single(reference: Reference) {
	const [area] = reference.areas;
	if (!area || reference.areas.length !== 1 || area.first !== area.last) throw E.VALUE;
	return area;
}
function numeric(values: readonly Scalar[]): number[] {
	const out: number[] = [];
	for (const value of values) {
		if (isError(value)) throw value;
		if (typeof value === 'number') out.push(value);
	}
	return out;
}
const mean = (values: readonly number[]): number => {
	if (!values.length) throw E.DIV;
	return finite(sum(values) / values.length);
};
def('COUNTIF', 'Rx', (c, range: Reference, test: Scalar) => selected(c, range, [[range, test]], true).matched);
def('SUMIF', 'RxR?', (c, range: Reference, test: Scalar, target: Reference = range) =>
	sum(numeric(selected(c, target, [[range, test]], true).values)),
);
def('AVERAGEIF', 'RxR?', (c, range: Reference, test: Scalar, target: Reference = range) =>
	mean(numeric(selected(c, target, [[range, test]], true).values)),
);
/** `range, criterion` pairs. */
function tests(c: CalcContext, args: readonly Operand[]): (readonly [Reference, Scalar])[] {
	if (args.length % 2 || !args.length) throw new XlsUncalculated('damaged-formula');
	const out: (readonly [Reference, Scalar])[] = [];
	for (let i = 0; i < args.length; i += 2) {
		const range = args[i]!;
		if (!(range instanceof Reference)) throw isError(range) ? range : E.VALUE;
		out.push([range, c.scalar(args[i + 1]!)]);
	}
	return out;
}
/** Criteria given as arrays yield one result each. */
function perCriterion(c: CalcContext, args: readonly Operand[], run: (list: readonly Operand[]) => Scalar): Operand {
	const at = args.findIndex((arg, i) => i % 2 === 1 && arg instanceof Matrix);
	const spread = at < 0 ? args.findIndex((arg, i) => i % 2 === 1 && arg instanceof Reference && c.place.array) : at;
	if (spread < 0) return run(args);
	const list = c.matrix(args[spread]!);
	return Matrix.of(list.rows, list.cols, (row, col) => {
		const next = args.map((arg, i) => {
			if (i % 2 === 0) return arg;
			return arg instanceof Matrix ? arg.get(row, col) : i === spread ? list.get(row, col) : arg;
		});
		try {
			return run(next);
		} catch (error) {
			if (isError(error)) return error;
			throw error;
		}
	});
}
def('COUNTIFS', 'r*', (c, ...args) =>
	perCriterion(c, args, (list) => {
		const all = tests(c, list);
		return selected(c, all[0]![0], all, false).matched;
	}),
);
const conditional = (name: string, finish: (values: number[]) => number): void =>
	def(name, 'Rr*', (c, target: Reference, ...args) =>
		perCriterion(c, args, (list) => finish(numeric(selected(c, target, tests(c, list), false).values))),
	);
conditional('SUMIFS', sum);
conditional('AVERAGEIFS', mean);
conditional('MAXIFS', (values) => values.reduce((a, b) => Math.max(a, b), values[0] ?? 0));
conditional('MINIFS', (values) => values.reduce((a, b) => Math.min(a, b), values[0] ?? 0));

// Matrices.
function square(matrix: Matrix): number[][] {
	if (matrix.rows !== matrix.cols) throw E.VALUE;
	return grid(matrix);
}
export function grid(matrix: Matrix): number[][] {
	return Array.from({ length: matrix.rows }, (_, r) =>
		Array.from({ length: matrix.cols }, (__, c) => {
			const value = matrix.at(r, c);
			if (isError(value)) throw value;
			if (typeof value !== 'number') throw E.VALUE;
			return value;
		}),
	);
}
const MAX_ORDER = 400;
/** Gauss-Jordan elimination with row pivots. Returns the determinant and, if asked, the inverse. */
function eliminate(source: number[][], identity: boolean): { determinant: number; inverse: number[][] } {
	const n = source.length;
	if (n > MAX_ORDER) throw new XlsUncalculated('array-too-large');
	const a = source.map((row) => [...row]);
	const inverse = a.map((_, r) => a.map((__, c) => (r === c ? 1 : 0)));
	let determinant = 1;
	for (let col = 0; col < n; col++) {
		let pivot = col;
		for (let r = col + 1; r < n; r++) if (Math.abs(a[r]![col]!) > Math.abs(a[pivot]![col]!)) pivot = r;
		if (a[pivot]![col] === 0) return { determinant: 0, inverse };
		if (pivot !== col) {
			[a[pivot], a[col]] = [a[col]!, a[pivot]!];
			[inverse[pivot], inverse[col]] = [inverse[col]!, inverse[pivot]!];
			determinant = -determinant;
		}
		const lead = a[col]![col]!;
		determinant *= lead;
		for (let r = identity ? 0 : col + 1; r < n; r++) {
			if (r === col) continue;
			const factor = a[r]![col]! / lead;
			if (factor === 0) continue;
			for (let c = col; c < n; c++) a[r]![c]! -= factor * a[col]![c]!;
			if (identity) for (let c = 0; c < n; c++) inverse[r]![c]! -= factor * inverse[col]![c]!;
		}
		if (identity) {
			for (let c = 0; c < n; c++) {
				a[col]![c]! /= lead;
				inverse[col]![c]! /= lead;
			}
		}
	}
	return { determinant, inverse };
}
def('MDETERM', 'm', (_, matrix: Matrix) => finite(eliminate(square(matrix), false).determinant));
def('MINVERSE', 'm', (_, matrix: Matrix) => {
	const { determinant, inverse: out } = eliminate(square(matrix), true);
	if (determinant === 0) throw E.NUM;
	return Matrix.of(matrix.rows, matrix.cols, (r, c) => finite(out[r]![c]!));
});
def('MMULT', 'mm', (_, a: Matrix, b: Matrix) => {
	if (a.cols !== b.rows) throw E.VALUE;
	if (a.rows * a.cols * b.cols > 5e7) throw new XlsUncalculated('array-too-large');
	const [x, y] = [grid(a), grid(b)];
	return Matrix.of(a.rows, b.cols, (r, c) => finite(x[r]!.reduce((total, value, i) => total + value * y[i]![c]!, 0)));
});
def('MUNIT', 'n', (_, size) => {
	const n = Math.trunc(size);
	if (n < 1) throw E.VALUE;
	return Matrix.of(n, n, (r, c) => (r === c ? 1 : 0));
});
