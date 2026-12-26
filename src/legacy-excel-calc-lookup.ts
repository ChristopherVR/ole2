/**
 * Logical, information, lookup and reference functions of the formula
 * calculator.
 *
 * @module legacy-excel-calc-lookup
 */
import { Pattern } from './legacy-excel-calc-criteria.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import type { CalcNode } from './legacy-excel-calc-tokens.js';
import {
	compare,
	E,
	EMPTY_ARRAY,
	isError,
	LinkedMatrix,
	Matrix,
	MAX_ELEMENTS,
	Reference,
	round15,
	toBoolean,
	XlsUncalculated,
	type Area,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';
import { columnName, quoteSheetName } from './legacy-excel-workbook-ptg-text.js';

export const LOOKUP: FunctionTable = new Map();
const def = definer(LOOKUP);

// Logic.
/** Choose between branches; an array condition calculates every branch and picks per element. */
function branch(
	c: CalcContext,
	condition: Operand,
	pick: (value: Scalar) => number,
	branches: readonly (CalcNode | undefined)[],
): Operand {
	const value = c.values(condition);
	const run = (at: number): Operand => {
		const node = branches[at];
		return node ? c.evaluate(node) : false;
	};
	if (!(value instanceof Matrix)) {
		const at = pick(value);
		const node = branches[at];
		return node ? (node.type === 'missing' ? 0 : run(at)) : false;
	}
	const results = new Map<number, Scalar | Matrix>();
	const result = (at: number): Scalar | Matrix => {
		let found = results.get(at);
		if (found === undefined) {
			try {
				const operand = run(at);
				found = operand instanceof Reference ? c.matrix(operand) : operand;
			} catch (error) {
				if (!isError(error)) throw error;
				found = error;
			}
			results.set(at, found);
		}
		return found;
	};
	const picks = value.data.map((item) => {
		try {
			return pick(item);
		} catch (error) {
			if (isError(error)) return error;
			throw error;
		}
	});
	for (const at of picks) if (typeof at === 'number') result(at);
	let [rows, cols] = [value.rows, value.cols];
	for (const item of results.values()) {
		if (!(item instanceof Matrix)) continue;
		rows = Math.max(rows, item.rows);
		cols = Math.max(cols, item.cols);
	}
	const chosen = new Matrix(value.rows, value.cols, picks as Scalar[]);
	return Matrix.of(rows, cols, (row, col) => {
		const at = chosen.get(row, col);
		if (typeof at !== 'number') return at;
		const item = result(at);
		return item instanceof Matrix ? item.get(row, col) : item;
	});
}
const missing = (node: CalcNode | undefined): CalcNode | undefined =>
	node?.type === 'missing' ? { type: 'value', value: 0 } : node;
def('IF', 'll?l?', (c, test: CalcNode, yes?: CalcNode, no?: CalcNode) => {
	const branches = [yes ? missing(yes) : { type: 'value' as const, value: true }, missing(no)];
	return branch(c, c.evaluate(test), (value) => (toBoolean(value, c.rules) ? 0 : 1), branches);
});
def('CHOOSE', 'll*', (c, index: CalcNode, ...choices: CalcNode[]) =>
	branch(
		c,
		c.evaluate(index),
		(value) => {
			const at = Math.trunc(c.number(value));
			if (at < 1 || at > choices.length) throw E.VALUE;
			return at - 1;
		},
		choices.map(missing),
	),
);
const caught = (names: string, catches: (value: Scalar) => boolean): void =>
	def(names, 'rr', (c, operand: Operand, instead: Operand) => {
		// Excel hands on what a reference holds; files by Excel store a value here.
		if (operand instanceof Reference) return c.values(operand) ?? 0;
		const fallback = c.values(instead);
		if (!(operand instanceof Matrix)) return (catches(operand) ? fallback : operand) ?? 0;
		const [rows, cols] =
			fallback instanceof Matrix
				? [Math.max(operand.rows, fallback.rows), Math.max(operand.cols, fallback.cols)]
				: [operand.rows, operand.cols];
		return Matrix.of(rows, cols, (row, col) => {
			const value = operand.get(row, col);
			if (!catches(value)) return value ?? 0;
			return (fallback instanceof Matrix ? fallback.get(row, col) : fallback) ?? 0;
		});
	});
caught('IFERROR', isError);
caught('IFNA', (value) => value === E.NA);
/** Logical values of a list; text in ranges is skipped. */
function logicals(c: CalcContext, args: readonly Operand[]): boolean[] {
	const out: boolean[] = [];
	for (const arg of args) {
		if (arg instanceof Matrix || arg instanceof Reference)
			c.each(arg, (value) => {
				if (isError(value)) throw value;
				if (typeof value === 'number') out.push(value !== 0);
				else if (typeof value === 'boolean') out.push(value);
			});
		else {
			try {
				out.push(toBoolean(arg, c.rules));
			} catch (error) {
				// Other text does not count, as in a range.
				if (error !== E.VALUE || isError(arg)) throw error;
			}
		}
	}
	if (!out.length) throw E.VALUE;
	return out;
}
def('AND', 'r*', (c, ...args) => logicals(c, args).every(Boolean));
def('OR', 'r*', (c, ...args) => logicals(c, args).some(Boolean));
def('XOR', 'r*', (c, ...args) => logicals(c, args).filter(Boolean).length % 2 === 1);
def('NOT', 'b', (_, value: boolean) => !value);
def('TRUE', '', () => true);
def('FALSE', '', () => false);
/** Single value of a condition: the first of an array outside array formulas. */
function head(c: CalcContext, node: CalcNode, reason: string): Scalar {
	const value = c.values(c.evaluate(node));
	if (!(value instanceof Matrix)) return value;
	if (c.place.array) throw new XlsUncalculated(reason);
	return value.at(0, 0);
}
def('IFS', 'll*', (c, ...args: CalcNode[]) => {
	if (args.length % 2) throw new XlsUncalculated('damaged-formula');
	for (let i = 0; i < args.length; i += 2) {
		const test = head(c, args[i]!, 'array-condition-in-IFS');
		if (toBoolean(test, c.rules)) return c.evaluate(missing(args[i + 1])!);
	}
	throw E.NA;
});
def('SWITCH', 'll*', (c, subject: CalcNode, ...args: CalcNode[]) => {
	const value = head(c, subject, 'array-condition-in-SWITCH');
	if (isError(value)) throw value;
	for (let i = 0; i + 1 < args.length; i += 2) {
		const other = c.scalar(c.evaluate(args[i]!));
		if (isError(other)) throw other;
		if (typeof (other ?? 0) === typeof (value ?? 0) && compare(value, other) === 0)
			return c.evaluate(missing(args[i + 1])!);
	}
	if (args.length % 2) return c.evaluate(missing(args.at(-1))!);
	throw E.NA;
});

// Information.
const check = (name: string, test: (value: Scalar) => boolean): void =>
	def(name, 'x', (_, value: Scalar) => test(value));
check('ISERROR', isError);
check('ISERR', (value) => isError(value) && value !== E.NA);
check('ISNA', (value) => value === E.NA);
check('ISBLANK', (value) => value === null);
check('ISNUMBER', (value) => typeof value === 'number');
check('ISTEXT', (value) => typeof value === 'string');
check('ISNONTEXT', (value) => typeof value !== 'string');
check('ISLOGICAL', (value) => typeof value === 'boolean');
def('ISREF', 'r', (_, operand: Operand) => operand instanceof Reference || operand instanceof LinkedMatrix);
def('NA', '', () => E.NA);
const ERROR_TYPES = [E.NULL, E.DIV, E.VALUE, E.REF, E.NAME, E.NUM, E.NA, E.DATA];
def('ERROR.TYPE', 'x', (_, value: Scalar) => {
	if (value === EMPTY_ARRAY) return 14;
	const at = isError(value) ? ERROR_TYPES.indexOf(value) : -1;
	if (at < 0) throw E.NA;
	return at + 1;
});
/** `N` and `T` look at the first cell of a range, but at every value of an array. */
const each = (c: CalcContext, operand: Operand, run: (value: Scalar) => Scalar): Operand => {
	if (operand instanceof Matrix)
		return Matrix.of(operand.rows, operand.cols, (row, col) => {
			const value = operand.at(row, col);
			return isError(value) ? value : run(value);
		});
	const value = first(c, operand);
	if (isError(value)) throw value;
	return run(value);
};
const first = (c: CalcContext, operand: Operand): Scalar => {
	if (!(operand instanceof Reference)) return c.scalar(operand);
	const area = operand.areas[0]!;
	return c.calculator.cell(area.first, area.r1, area.c1);
};
def('N', 'r', (c, operand: Operand) =>
	each(c, operand, (value) => (typeof value === 'number' ? value : value === true ? 1 : 0)),
);
def('T', 'r', (c, operand: Operand) => each(c, operand, (value) => (typeof value === 'string' ? value : '')));
def('TYPE', 'r', (c, operand: Operand) => {
	const single = operand instanceof LinkedMatrix && operand.data.length === 1;
	const value = operand instanceof Reference ? c.values(operand) : single ? operand.at(0, 0) : operand;
	if (value instanceof Matrix) return 64;
	if (isError(value)) return 16;
	return typeof value === 'string' ? 2 : typeof value === 'boolean' ? 4 : 1;
});
/** The one stored cell a reference starts with. */
const entryOf = (c: CalcContext, { areas }: Reference) => {
	const area = areas[0]!;
	return c.calculator.entry(area.first, area.r1, area.c1);
};
def('ISFORMULA', 'R', (c, reference: Reference) => entryOf(c, reference)?.unit !== undefined);
def('FORMULATEXT', 'R', (c, reference: Reference) => {
	const unit = entryOf(c, reference)?.unit;
	if (!unit) throw E.NA;
	if (unit.text === undefined) throw new XlsUncalculated('undecoded-formula');
	return unit.range ? `{=${unit.text}}` : `=${unit.text}`;
});
def('CELL', 'tR?', (c, kind: string, reference?: Reference) => {
	// Without a reference Excel reports on the last changed cell.
	if (!reference) throw new XlsUncalculated('last-changed-cell');
	const { first: tab, r1, c1 } = reference.areas[0]!;
	const look = () => {
		const found = c.calculator.workbook.appearance?.(tab, r1, c1);
		if (!found) throw new XlsUncalculated('cell-information');
		return found;
	};
	switch (kind.toLowerCase()) {
		case 'address': {
			const cell = `$${columnName(c1)}$${r1 + 1}`;
			if (tab === c.place.tab) return cell;
			// The text includes the file name.
			return c.outside('CELL', ['address', `${quoteSheetName(c.calculator.workbook.sheets[tab]!.name)}!${cell}`], 'file-name');
		}
		case 'col':
			return c1 + 1;
		case 'row':
			return r1 + 1;
		case 'contents':
			return c.calculator.cell(tab, r1, c1) ?? 0;
		case 'type': {
			const value = c.calculator.cell(tab, r1, c1);
			return value === null ? 'b' : typeof value === 'string' ? 'l' : 'v';
		}
		case 'filename':
			return c.outside('CELL', ['filename', c.calculator.workbook.sheets[tab]!.name], 'file-name');
		case 'format':
			return formatCode(look().format);
		case 'color':
			return coloured(look().format) ? 1 : 0;
		case 'parentheses':
			return bracketed(look().format) ? 1 : 0;
		case 'protect':
			return look().locked ? 1 : 0;
		case 'prefix':
			return typeof c.calculator.cell(tab, r1, c1) === 'string' ? (PREFIXES[look().align] ?? "'") : '';
		case 'width': {
			const { width, customWidth } = look();
			return c.place.array ? new Matrix(1, 2, [width, !customWidth]) : width;
		}
		default:
			throw E.VALUE;
	}
});
const PREFIXES: Record<string, string> = { right: '"', center: '^', centerContinuous: '^', fill: '\\' };
/** A number format without its quoted and escaped text. */
const bare = (format: string): string => format.replace(/"[^"]*"|\\.|[_*]./g, '');
const coloured = (format: string): boolean => {
	const [first = '', second] = bare(format).split(';');
	const colour = /\[(black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)\]/i;
	return second !== undefined && colour.test(/\[<0\]/.test(first) ? first : second);
};
const bracketed = (format: string): boolean => format.replace(/[_*]./g, '').split(';')[0]!.includes('(');
/** The code `CELL("format")` has for a number format. */
function formatCode(format: string): string {
	const first = bare(format).split(';')[0]!;
	const text = first.replace(/\[[^\]]*\]/g, '');
	const suffix = (coloured(format) ? '-' : '') + (bracketed(format) ? '()' : '');
	const date = [...text.toLowerCase().replace(/am\/pm|a\/p/g, 'p').replace(/[^ymdhsp]/g, '')].filter((char, i, all) => char !== all[i - 1]).join('');
	if (date) {
		if (/\[[hms]+\]/i.test(first)) return `G${suffix}`;
		const code = [[/^dmy/, 1], [/^dm$/, 2], [/^my$/, 3], [/^mdy/, 4], [/^md$/, 5], [/^hmsp$/, 6], [/^hmp$/, 7], [/^hms$/, 8], [/^hm$/, 9]] as const;
		const found = code.find(([pattern]) => pattern.test(date));
		return `${found ? `D${found[1]}` : 'G'}${suffix}`;
	}
	if (/general|@|\//i.test(text) || !/[0#?]/.test(text)) return `G${suffix}`;
	const places = /\.([0#?]*)/.exec(text)?.[1]!.length ?? 0;
	const kind = /e[+-]/i.test(text) ? 'S' : text.includes('%') ? 'P' : /\$/.test(format.replace(/\[[^\]]*\]/g, '').split(';')[0]!) ? 'C' : /[0#?],[0#?]/.test(text) ? ',' : 'F';
	return `${kind}${places}${suffix}`;
}
def('SHEET', 'r?', (c, target?: Operand) => {
	if (target === undefined) return c.place.tab + 1;
	if (target instanceof Reference) return target.areas[0]!.first + 1;
	const name = c.text(c.scalar(target));
	const at = c.calculator.workbook.sheets.findIndex((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
	if (at < 0) throw E.NA;
	return at + 1;
});
def('SHEETS', 'R?', (c, target?: Reference) => {
	if (!target) return c.calculator.workbook.sheets.length;
	const { first: a, last: b } = target.areas[0]!;
	return b - a + 1;
});

// Lookup.
const rank = (value: Scalar): number => (typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2);
/** Vector of a lookup, by position. */
interface Vector {
	length: number;
	at(index: number): Scalar;
}
const column = (matrix: Matrix, col: number): Vector => ({
	length: matrix.rows,
	at: (row) => matrix.at(row, col),
});
const line = (matrix: Matrix, row: number): Vector => ({ length: matrix.cols, at: (col) => matrix.at(row, col) });

/** Exact match from the start; text may hold wildcards. */
function exact(goal: Scalar, vector: Vector, wild = true, backwards = false): number {
	const pattern = typeof goal === 'string' && wild ? new Pattern(goal) : undefined;
	const wanted = goal ?? 0;
	for (let i = 0; i < vector.length; i++) {
		const at = backwards ? vector.length - 1 - i : i;
		const value = vector.at(at);
		if (value === null || isError(value) || typeof value !== typeof wanted) continue;
		if (pattern ? pattern.matches(value as string) : compare(value, wanted) === 0) return at;
	}
	return -1;
}
/**
 * Excel's binary search for the last value not above the goal (or not below,
 * for falling order). Values of another type are stepped over.
 */
function ordered(goal: Scalar, vector: Vector, falling = false): number {
	const wanted = goal ?? 0;
	let low = 0;
	let high = vector.length - 1;
	let found = -1;
	while (low <= high) {
		const middle = (low + high) >> 1;
		let probe = middle;
		const comparable = (at: number): boolean => {
			const value = vector.at(at);
			return value !== null && !isError(value) && rank(value) === rank(wanted);
		};
		while (probe <= high && !comparable(probe)) probe++;
		if (probe > high) {
			high = middle - 1;
			continue;
		}
		const order = compare(vector.at(probe), wanted) * (falling ? -1 : 1);
		if (order === 0) {
			// The last of equal values next to each other.
			while (probe < high && comparable(probe + 1) && compare(vector.at(probe + 1), wanted) === 0) probe++;
			return probe;
		}
		if (order < 0) {
			found = probe;
			low = probe + 1;
		} else high = middle - 1;
	}
	return found;
}
/** Only the part of a range that holds cells is read. */
function table(c: CalcContext, operand: Operand): Matrix {
	if (!(operand instanceof Reference)) return c.matrix(operand);
	const area = one(operand);
	const last = c.calculator.lastRow(area.first);
	return c.matrix(new Reference([{ ...area, r2: Math.max(area.r1, Math.min(area.r2, last)) }]));
}
function one({ areas }: Reference): Area {
	const [area] = areas;
	if (!area || areas.length !== 1 || area.first !== area.last) throw E.VALUE;
	return area;
}
const lookup = (name: string, upright: boolean): void =>
	def(name, 'xrnx?', (c, goal: Scalar, range: Operand, index: number, near: Scalar = true) => {
		if (isError(goal)) throw goal;
		if (isError(range)) throw range;
		const width =
			range instanceof Reference
				? ((area) => (upright ? area.c2 - area.c1 : area.r2 - area.r1) + 1)(one(range))
				: ((matrix) => (upright ? matrix.cols : matrix.rows))(c.matrix(range));
		const at = Math.trunc(index);
		if (at < 1) throw E.VALUE;
		if (at > width) throw E.REF;
		const approximate = toBoolean(near, c.rules);
		const values = upright ? table(c, range) : c.matrix(range);
		const vector = upright ? column(values, 0) : line(values, 0);
		const found = approximate ? ordered(goal, vector) : exact(goal, vector);
		if (found < 0) throw E.NA;
		return (upright ? values.at(found, at - 1) : values.at(at - 1, found)) ?? 0;
	});
lookup('VLOOKUP', true);
lookup('HLOOKUP', false);
def('LOOKUP', 'xrr?', (c, goal: Scalar, base: Operand, results?: Operand) => {
	if (isError(goal)) throw goal;
	const values = c.matrix(base);
	const wide = values.cols > values.rows;
	const vector = wide ? line(values, 0) : column(values, 0);
	const found = ordered(goal, vector);
	if (found < 0) throw E.NA;
	if (results === undefined) return (wide ? values.at(values.rows - 1, found) : values.at(found, values.cols - 1)) ?? 0;
	const target = c.matrix(results);
	if (target.rows > 1 && target.cols > 1) throw E.NA;
	const item = target.data[found];
	if (item === undefined) throw E.NA;
	return item ?? 0;
});
def('MATCH', 'xrn?', (c, goal: Scalar, range: Operand, kind = 1) => {
	if (isError(goal)) throw goal;
	if (isError(range)) throw range;
	const values =
		range instanceof Reference && one(range).c1 === one(range).c2 ? table(c, range) : c.matrix(range);
	if (values.rows > 1 && values.cols > 1) throw E.NA;
	const vector: Vector = { length: values.data.length, at: (i) => values.data[i]! };
	const mode = Math.sign(kind);
	const found = mode === 0 ? exact(goal, vector) : ordered(goal, vector, mode < 0);
	if (found < 0) throw E.NA;
	return found + 1;
});
/** Binary search as `XMATCH` does it in a list the caller says is sorted. */
function halving(goal: Scalar, vector: Vector, kind: number, down: boolean): number {
	if (kind === 2) throw E.VALUE;
	let hit = -1;
	let [low, high] = [0, vector.length - 1];
	while (low <= high) {
		const middle = (low + high) >> 1;
		const value = vector.at(middle);
		if (value === null || isError(value)) throw new XlsUncalculated('binary-search-mode');
		const order = compare(value, goal) * (down ? -1 : 1);
		if (order === 0) hit = middle;
		// Of equal values it finds the first, or the last when descending.
		if (order < 0 || (order === 0 && down)) low = middle + 1;
		else high = middle - 1;
	}
	if (hit >= 0 || kind === 0) return hit;
	const at = kind < 0 === down ? low : high;
	return at < vector.length ? at : -1;
}
/** Position of an `XMATCH`/`XLOOKUP` goal, or -1. */
function modern(sought: Scalar, vector: Vector, kindArg: number, orderArg: number): number {
	const [kind, order] = [Math.trunc(kindArg), Math.trunc(orderArg)];
	if (![-1, 0, 1, 2].includes(kind) || ![1, -1, 2, -2].includes(order)) throw E.VALUE;
	const backwards = order < 0;
	if (sought === null)
		for (let i = 0; i < vector.length; i++) {
			const at = backwards ? vector.length - 1 - i : i;
			if (vector.at(at) === null) return at;
		}
	const goal = sought ?? '';
	if (Math.abs(order) === 2) return halving(goal, vector, kind, backwards);
	const found = exact(goal, vector, kind === 2, backwards);
	if (found >= 0 || kind === 0 || kind === 2) return found;
	let best = -1;
	for (let i = 0; i < vector.length; i++) {
		const at = backwards ? vector.length - 1 - i : i;
		const value = vector.at(at);
		if (value === null || isError(value)) continue;
		const order = compare(value, goal) * kind;
		if (order > 0 && (best < 0 || compare(value, vector.at(best)) * kind < 0)) best = at;
	}
	return best;
}
const strip = (matrix: Matrix): Vector => {
	if (matrix.rows > 1 && matrix.cols > 1) throw E.VALUE;
	return { length: matrix.data.length, at: (i) => matrix.data[i]! };
};
def('XMATCH', 'xrn?n?', (c, goal: Scalar, range: Operand, kind = 0, order = 1) => {
	if (isError(goal)) throw goal;
	const found = modern(goal, strip(c.matrix(range)), kind, order);
	if (found < 0) throw E.NA;
	return found + 1;
});
def('XLOOKUP', 'xrrr?n?n?', (c, goal: Scalar, range: Operand, results: Operand, absent?: Operand, kind = 0, order = 1) => {
	if (isError(goal)) throw goal;
	const base = c.matrix(range);
	const values = c.matrix(results);
	const down = base.cols === 1 && (base.rows > 1 || values.rows === 1);
	if (down ? values.rows !== base.rows : values.cols !== base.cols) throw E.VALUE;
	const found = modern(goal, strip(base), kind, order);
	if (found < 0) {
		if (absent === undefined || absent === null) throw E.NA;
		return absent;
	}
	if (results instanceof Reference) {
		const area = one(results);
		return new Reference([
			down
				? { ...area, r1: area.r1 + found, r2: area.r1 + found }
				: { ...area, c1: area.c1 + found, c2: area.c1 + found },
		]);
	}
	return down
		? Matrix.of(1, values.cols, (_, col) => values.at(found, col))
		: Matrix.of(values.rows, 1, (row) => values.at(row, found));
});
def('INDEX', 'rn?n?n?', (c, source: Operand, rowArg = 0, colArg?: number, areaArg = 1) => {
	let [row, col] = [Math.trunc(rowArg), colArg === undefined ? undefined : Math.trunc(colArg)];
	if (row < 0 || (col ?? 0) < 0 || areaArg < 1) throw E.VALUE;
	if (isError(source)) throw source;
	if (source instanceof Reference) {
		const area = source.areas[Math.trunc(areaArg) - 1];
		if (!area) throw E.REF;
		const [rows, cols] = [area.r2 - area.r1 + 1, area.c2 - area.c1 + 1];
		if (col === undefined) {
			if (rows === 1 && cols > 1) [row, col] = [0, row];
			else if (rows > 1 && cols > 1) throw E.REF;
			else col = 0;
		}
		if (row > rows || col > cols) throw E.REF;
		const { first: tab, last } = area;
		return new Reference([
			{
				first: tab,
				last,
				r1: row ? area.r1 + row - 1 : area.r1,
				r2: row ? area.r1 + row - 1 : area.r2,
				c1: col ? area.c1 + col - 1 : area.c1,
				c2: col ? area.c1 + col - 1 : area.c2,
			},
		]);
	}
	const matrix = c.matrix(source);
	if (Math.trunc(areaArg) !== 1) throw E.REF;
	if (col === undefined) {
		if (matrix.rows === 1) [row, col] = [0, row];
		else col = 1;
	}
	if (row > matrix.rows || col > matrix.cols) throw E.REF;
	const [r, k] = [row, col];
	if (r && k) return matrix.at(r - 1, k - 1);
	return Matrix.of(r ? 1 : matrix.rows, k ? 1 : matrix.cols, (i, j) => matrix.at(r ? r - 1 : i, k ? k - 1 : j));
});
const bounded = (area: Area): Reference => {
	if (area.r1 < 0 || area.c1 < 0 || area.r2 > 65535 || area.c2 > 255) throw E.REF;
	return new Reference([area]);
};
def('OFFSET', 'rnnr?r?', (c, base: Operand, rows, cols, height?: Operand, width?: Operand) => {
	if (!(base instanceof Reference)) throw isError(base) ? base : E.VALUE;
	const { first: tab, last, r1, r2, c1, c2 } = one(base);
	const tall = height === undefined || height === null ? r2 - r1 + 1 : Math.trunc(c.number(c.scalar(height)));
	const wide = width === undefined || width === null ? c2 - c1 + 1 : Math.trunc(c.number(c.scalar(width)));
	if (tall === 0 || wide === 0) throw E.REF;
	const row = r1 + Math.trunc(rows);
	const col = c1 + Math.trunc(cols);
	return bounded({
		first: tab,
		last,
		r1: tall < 0 ? row + tall + 1 : row,
		r2: tall < 0 ? row : row + tall - 1,
		c1: wide < 0 ? col + wide + 1 : col,
		c2: wide < 0 ? col : col + wide - 1,
	});
});
def('INDIRECT', 'tb?', (c, text: string, a1 = true) => {
	const { tab, row, col } = c.place;
	if (text.includes('[') && a1) throw new XlsUncalculated('external-workbook');
	const node = c.calculator.workbook.reference(text, a1, tab, row, col);
	if (!node) throw E.REF;
	const value = c.evaluate(node);
	if (!(value instanceof Reference)) throw E.REF;
	return value;
});
def('GETPIVOTDATA', 'rrx?*', (c, value: Operand, table: Operand, ...pairs: Scalar[]) => {
	// The syntax of Excel 97 has the table first and one text with all names.
	if (value instanceof Reference && c.calculator.workbook.pivot && !(table instanceof Reference))
		throw new XlsUncalculated('old-pivot-syntax');
	const name = c.scalar(value);
	if (isError(name)) throw name;
	if (!(table instanceof Reference)) throw isError(table) ? table : E.VALUE;
	const { first, r1, c1 } = one(table);
	if (pairs.length % 2) throw E.REF;
	const items: [string, Scalar][] = [];
	for (let i = 0; i < pairs.length; i += 2) {
		const item = pairs[i + 1] ?? null;
		if (isError(item)) throw item;
		items.push([c.text(pairs[i] ?? null), item]);
	}
	const cell = c.calculator.workbook.pivot?.(first, r1, c1, c.text(name), items);
	if (!cell) throw E.REF;
	const area = { first, last: first, r1: cell.row, r2: cell.row, c1: cell.col, c2: cell.col };
	return c.scalar(new Reference([area])) ?? 0;
});
const own = (c: CalcContext, operand: Operand | undefined): Area => {
	const { tab, row, col } = c.place;
	if (operand === undefined) return { first: tab, last: tab, r1: row, r2: row, c1: col, c2: col };
	if (operand instanceof LinkedMatrix) {
		const { firstRow: r1, lastRow: r2, firstCol: c1, lastCol: c2 } = operand.range;
		return { first: tab, last: tab, r1, r2, c1, c2 };
	}
	if (!(operand instanceof Reference)) throw isError(operand) ? operand : E.VALUE;
	return one(operand);
};
def('ROW', 'r?', (c, operand?: Operand) => {
	const { r1, r2 } = own(c, operand);
	return r1 === r2 ? r1 + 1 : Matrix.of(r2 - r1 + 1, 1, (row) => r1 + row + 1);
});
def('COLUMN', 'r?', (c, operand?: Operand) => {
	const { c1, c2 } = own(c, operand);
	return c1 === c2 ? c1 + 1 : Matrix.of(1, c2 - c1 + 1, (_, col) => c1 + col + 1);
});
const size = (name: string, rows: boolean): void =>
	def(name, 'r', (_, operand: Operand) => {
		if (isError(operand)) throw operand;
		if (operand instanceof Matrix) return rows ? operand.rows : operand.cols;
		if (!(operand instanceof Reference)) return 1;
		if (operand.areas.length > 1) throw E.REF;
		const { r1, r2, c1, c2 } = operand.areas[0]!;
		return rows ? r2 - r1 + 1 : c2 - c1 + 1;
	});
size('ROWS', true);
size('COLUMNS', false);
def('AREAS', 'L', (_, reference: Reference | LinkedMatrix) => (reference instanceof Reference ? reference.areas.length : 1));
def('ADDRESS', 'nnx?x?t?', (c, rowArg, colArg, kindArg?: Scalar, style?: Scalar, sheet?: string) => {
	const [row, col] = [Math.trunc(rowArg), Math.trunc(colArg)];
	const kind = Math.trunc(c.number(kindArg ?? 1));
	const a1 = toBoolean(style ?? true, c.rules);
	if (row < 1 || row > 65536 || col < 1 || col > 256 || kind < 1 || kind > 4) throw E.VALUE;
	const [fixedRow, fixedCol] = [kind === 1 || kind === 2, kind === 1 || kind === 3];
	const cell = a1
		? `${fixedCol ? '$' : ''}${columnName(col - 1)}${fixedRow ? '$' : ''}${row}`
		: `R${fixedRow ? row : `[${row}]`}C${fixedCol ? col : `[${col}]`}`;
	if (sheet === undefined) return cell;
	const [, book = '', tab = ''] = /^(\[[^\]]{0,255}\])?(.*)$/su.exec(sheet)!;
	const plain = tab === '' || quoteSheetName(tab) === tab;
	return `${plain ? `${book}${tab}` : `'${sheet.replaceAll("'", "''")}'`}!${cell}`;
});
def('TRANSPOSE', 'm', (_, matrix: Matrix) => Matrix.of(matrix.cols, matrix.rows, (r, c) => matrix.at(c, r) ?? 0));
def('HYPERLINK', 'xx?', (_, link: Scalar, label?: Scalar) => {
	if (isError(link)) throw link;
	return (label === undefined ? link : label) ?? 0;
});
def('SEQUENCE', 'xx?x?x?', (c, ...args: Scalar[]) => {
	const [rowsArg, colsArg, start, step] = Array.from({ length: 4 }, (_, i) => c.number(args[i] ?? 1)) as [number, number, number, number];
	const [rows, cols] = [Math.trunc(rowsArg), Math.trunc(colsArg)];
	if (rows < 0 || cols < 0) throw E.VALUE;
	if (rows === 0 || cols === 0) throw EMPTY_ARRAY;
	if (rows * cols > MAX_ELEMENTS) throw new XlsUncalculated('array-too-large');
	return Matrix.of(rows, cols, (r, c) => start + (r * cols + c) * step);
});
def('UNIQUE', 'mb?b?', (_, matrix: Matrix, byColumn = false, once = false) => {
	const count = byColumn ? matrix.cols : matrix.rows;
	const across = byColumn ? matrix.rows : matrix.cols;
	const value = (item: number, at: number): Scalar => (byColumn ? matrix.at(at, item) : matrix.at(item, at));
	const seen = new Map<string, { item: number; count: number }>();
	for (let item = 0; item < count; item++) {
		const key = JSON.stringify(
			Array.from({ length: across }, (__, at) => {
				const v = value(item, at);
				return isError(v) ? [v.code] : typeof v === 'string' ? v.toLowerCase() : typeof v === 'number' ? round15(v) : v;
			}),
		);
		const known = seen.get(key);
		if (known) known.count++;
		else seen.set(key, { item, count: 1 });
	}
	const kept = [...seen.values()].filter((entry) => !once || entry.count === 1).map((entry) => entry.item);
	if (!kept.length) throw EMPTY_ARRAY;
	return byColumn
		? Matrix.of(matrix.rows, kept.length, (r, c) => matrix.at(r, kept[c]!) ?? 0)
		: Matrix.of(kept.length, matrix.cols, (r, c) => matrix.at(kept[r]!, c) ?? 0);
});
