/**
 * Array functions of Excel 2021 and later in the formula calculator. A `.xls`
 * file stores them in array formulas of a fixed size.
 *
 * @module legacy-excel-calc-dynamic
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import {
	compare,
	E,
	EMPTY_ARRAY,
	generalText,
	isError,
	Matrix,
	MAX_ELEMENTS,
	Reference,
	XlsUncalculated,
	type Operand,
	type Scalar,
	type TextRules,
} from './legacy-excel-calc-values.js';

export const DYNAMIC: FunctionTable = new Map();
const def = definer(DYNAMIC);

const whole = (value: number): number => Math.trunc(value);
const empty = (): never => {
	throw EMPTY_ARRAY;
};
const build = (rows: number, cols: number, value: (row: number, col: number) => Scalar): Matrix =>
	rows < 1 || cols < 1 ? empty() : Matrix.of(rows, cols, (r, c) => value(r, c) ?? 0);

/** Position in a sort: numbers, text, logical values, errors, blanks. Only blanks stay last when descending. */
function sorted(count: number, keys: readonly { at: (index: number) => Scalar; down: boolean }[]): number[] {
	const order = (a: Scalar, b: Scalar, down: boolean): number => {
		if (a === null || b === null) return Number(a === null) - Number(b === null);
		const result =
			isError(a) || isError(b) ? Number(isError(a)) - Number(isError(b)) : compare(a, b);
		return down ? -result : result;
	};
	return Array.from({ length: count }, (_, i) => i).sort((a, b) => {
		for (const { at, down } of keys) {
			const result = order(at(a), at(b), down);
			if (result) return result;
		}
		return a - b;
	});
}
const direction = (value: Scalar, c: CalcContext): boolean => {
	const order = whole(c.number(value));
	if (order !== 1 && order !== -1) throw E.VALUE;
	return order < 0;
};

def('SORT', 'mr?r?b?', (c, source: Matrix, index: Operand = 1, order: Operand = 1, across = false) => {
	const [count, width] = across ? [source.cols, source.rows] : [source.rows, source.cols];
	const at = (item: number, key: number): Scalar => (across ? source.at(key, item) : source.at(item, key));
	const orders = c.matrix(order).data;
	const indexes = c.matrix(index).data;
	if (orders.length > 1 && orders.length !== indexes.length) throw E.VALUE;
	const keys = indexes.map((value, i) => {
		const key = whole(c.number(value ?? 1)) - 1;
		if (key < 0 || key >= width) throw E.VALUE;
		return { at: (item: number) => at(item, key), down: direction(orders[orders.length > 1 ? i : 0] ?? 1, c) };
	});
	const list = sorted(count, keys);
	return build(source.rows, source.cols, (r, col) => (across ? source.at(r, list[col]!) : source.at(list[r]!, col)));
});
def('SORTBY', 'mr*', (c, source: Matrix, ...rest: Operand[]) => {
	let across: boolean | undefined;
	const keys: { at: (index: number) => Scalar; down: boolean }[] = [];
	for (let i = 0; i < rest.length; i += 2) {
		const by = c.matrix(rest[i]!);
		if (by.rows > 1 && by.cols > 1) throw E.VALUE;
		const side = by.cols > 1 || (by.rows === 1 && source.rows !== 1);
		if (across !== undefined && across !== side) throw E.VALUE;
		across = side;
		if (by.data.length !== (side ? source.cols : source.rows)) throw E.VALUE;
		keys.push({ at: (item) => by.data[item]!, down: direction(c.scalar(rest[i + 1] ?? 1) ?? 1, c) });
	}
	const list = sorted(across ? source.cols : source.rows, keys);
	return build(source.rows, source.cols, (r, col) => (across ? source.at(r, list[col]!) : source.at(list[r]!, col)));
});
def('FILTER', 'mmr?', (c, source: Matrix, include: Matrix, instead?: Operand) => {
	if (include.rows > 1 && include.cols > 1) throw E.VALUE;
	const across = include.rows === 1 && include.cols === source.cols && !(include.cols === 1 && source.rows === 1);
	if (!across && (include.cols !== 1 || include.rows !== source.rows)) throw E.VALUE;
	const kept = include.data.flatMap((value, i) => {
		if (isError(value)) throw value;
		if (typeof value === 'string') throw E.VALUE;
		return value ? [i] : [];
	});
	if (!kept.length) return instead === undefined || instead === null ? empty() : c.values(instead);
	return across
		? build(source.rows, kept.length, (r, col) => source.at(r, kept[col]!))
		: build(kept.length, source.cols, (r, col) => source.at(kept[r]!, col));
});
def('RANDARRAY', 'x?x?x?x?x?', (c, rowsArg?: Scalar, colsArg?: Scalar, lowArg?: Scalar, highArg?: Scalar, integer?: Scalar) => {
	const number = (value: Scalar | undefined, instead: number): number =>
		value === undefined || value === null ? instead : c.number(value);
	const [rows, cols] = [whole(number(rowsArg, 1)), whole(number(colsArg, 1))];
	const [low, high] = [number(lowArg, 0), number(highArg, 1)];
	if (rows < 0 || cols < 0 || low > high) throw E.VALUE;
	if (!number(integer, 0)) return build(rows, cols, () => low + (high - low) * c.calculator.workbook.random());
	if (low % 1 || high % 1) throw E.VALUE;
	return build(rows, cols, () => low + Math.floor((high - low + 1) * c.calculator.workbook.random()));
});

// Joining and cutting arrays.
def('VSTACK', 'r*', (c, ...args: Operand[]) => {
	const parts = args.map((arg) => c.matrix(arg));
	const cols = Math.max(...parts.map((part) => part.cols));
	const lines = parts.flatMap((part) => Array.from({ length: part.rows }, (_, row) => ({ part, row })));
	return build(lines.length, cols, (r, col) => {
		const { part, row } = lines[r]!;
		return col < part.cols ? part.at(row, col) : E.NA;
	});
});
def('HSTACK', 'r*', (c, ...args: Operand[]) => {
	const parts = args.map((arg) => c.matrix(arg));
	const rows = Math.max(...parts.map((part) => part.rows));
	const lines = parts.flatMap((part) => Array.from({ length: part.cols }, (_, col) => ({ part, col })));
	return build(rows, lines.length, (row, at) => {
		const { part, col } = lines[at]!;
		return row < part.rows ? part.at(row, col) : E.NA;
	});
});
const flat = (name: string, down: boolean): void =>
	def(name, 'mn?b?', (_, source: Matrix, ignoreArg = 0, byColumn = false) => {
		const ignore = whole(ignoreArg);
		if (ignore < 0 || ignore > 3) throw E.VALUE;
		const list: Scalar[] = [];
		const [outer, inner] = byColumn ? [source.cols, source.rows] : [source.rows, source.cols];
		for (let i = 0; i < outer; i++)
			for (let k = 0; k < inner; k++) {
				const value = byColumn ? source.at(k, i) : source.at(i, k);
				if ((ignore & 1 && value === null) || (ignore & 2 && isError(value))) continue;
				list.push(value);
			}
		return down ? build(list.length, 1, (r) => list[r]!) : build(1, list.length, (_r, col) => list[col]!);
	});
flat('TOCOL', true);
flat('TOROW', false);
const wrap = (name: string, down: boolean): void =>
	def(name, 'mnx?', (_, source: Matrix, sizeArg: number, pad: Scalar = E.NA) => {
		const size = whole(sizeArg);
		if (source.rows > 1 && source.cols > 1) throw E.VALUE;
		if (size < 1) throw E.NUM;
		const list = source.data;
		const lines = Math.ceil(list.length / size);
		const width = Math.min(size, list.length);
		const value = (line: number, at: number): Scalar => (line * size + at < list.length ? list[line * size + at]! : pad);
		return down ? build(width, lines, (r, col) => value(col, r)) : build(lines, width, value);
	});
wrap('WRAPROWS', false);
wrap('WRAPCOLS', true);

/** First and last kept index. A blank count keeps all. */
function kept(count: number | null, size: number, drop: boolean): [number, number] {
	if (count === null) return [0, size - 1];
	const n = whole(count);
	if (drop) return n >= 0 ? [Math.min(n, size), size - 1] : [0, size - 1 + n];
	if (n === 0) return [0, -1];
	return n > 0 ? [0, Math.min(n, size) - 1] : [Math.max(0, size + n), size - 1];
}
const slice = (name: string, drop: boolean): void =>
	def(name, 'rxx?', (c, source: Operand, rowsArg: Scalar, colsArg: Scalar = null) => {
		const count = (value: Scalar): number | null => (value === null ? null : c.number(value));
		const area = source instanceof Reference && source.areas.length === 1 ? source.areas[0]! : undefined;
		if (area) {
			const [r1, r2] = kept(count(rowsArg), area.r2 - area.r1 + 1, drop);
			const [c1, c2] = kept(count(colsArg), area.c2 - area.c1 + 1, drop);
			if (r2 < r1 || c2 < c1) return empty();
			return new Reference([{ ...area, r1: area.r1 + r1, r2: area.r1 + r2, c1: area.c1 + c1, c2: area.c1 + c2 }]);
		}
		const matrix = c.matrix(source);
		const [r1, r2] = kept(count(rowsArg), matrix.rows, drop);
		const [c1, c2] = kept(count(colsArg), matrix.cols, drop);
		return build(r2 - r1 + 1, c2 - c1 + 1, (r, col) => matrix.at(r1 + r, c1 + col));
	});
slice('TAKE', false);
slice('DROP', true);
const choose = (name: string, rows: boolean): void =>
	def(name, 'mr*', (c, source: Matrix, ...picks: Operand[]) => {
		const size = rows ? source.rows : source.cols;
		const list = picks.flatMap((pick) =>
			c.matrix(pick).data.map((value) => {
				const at = whole(c.number(value));
				if (at === 0 || Math.abs(at) > size) throw E.VALUE;
				return at > 0 ? at - 1 : size + at;
			}),
		);
		return rows
			? build(list.length, source.cols, (r, col) => source.at(list[r]!, col))
			: build(source.rows, list.length, (r, col) => source.at(r, list[col]!));
	});
choose('CHOOSEROWS', true);
choose('CHOOSECOLS', false);
def('EXPAND', 'mx?x?x?', (c, source: Matrix, rowsArg: Scalar = null, colsArg: Scalar = null, pad: Scalar = E.NA) => {
	const rows = rowsArg === null ? source.rows : whole(c.number(rowsArg));
	const cols = colsArg === null ? source.cols : whole(c.number(colsArg));
	if (rows < source.rows || cols < source.cols) throw E.VALUE;
	if (rows * cols > MAX_ELEMENTS) throw E.NUM;
	return build(rows, cols, (r, col) => (r < source.rows && col < source.cols ? source.at(r, col) : pad));
});
def('ANCHORARRAY', 'R', (c, reference: Reference) => {
	const { first, r1, c1, r2, c2, last } = reference.areas[0]!;
	if (reference.areas.length > 1 || r1 !== r2 || c1 !== c2 || first !== last) throw E.VALUE;
	const range = c.calculator.arrayAt(first, r1, c1);
	if (!range || range.firstRow !== r1 || range.firstCol !== c1) throw E.REF;
	return new Reference([{ first, last, r1, c1, r2: range.lastRow, c2: range.lastCol }]);
});
def('SINGLE', 'r', (c, operand: Operand) => {
	if (operand instanceof Matrix) return operand.at(0, 0);
	return operand instanceof Reference ? c.calculator.intersect(operand, c.place) : operand;
});

// Text.
const quoted = (value: string): string => `"${value.replaceAll('"', '""')}"`;
function plain(value: Scalar, strict: boolean, rules: TextRules): string {
	if (value === null) return '';
	if (typeof value === 'number') return generalText(value, rules.locale.decimalSeparator);
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	if (isError(value)) return value.code;
	return strict ? quoted(value) : value;
}
const style = (value: number): boolean => {
	const kind = whole(value);
	if (kind !== 0 && kind !== 1) throw E.VALUE;
	return kind === 1;
};
def('VALUETOTEXT', 'xn?', (c, value: Scalar, format = 0) => plain(value, style(format), c.rules));
def('ARRAYTOTEXT', 'mn?', (c, source: Matrix, format = 0) => {
	const strict = style(format);
	const rows = Array.from({ length: source.rows }, (__, r) =>
		Array.from({ length: source.cols }, (___, col) => plain(source.at(r, col), strict, c.rules)),
	);
	const separator = c.rules.locale.listSeparator;
	// The signs between the columns and rows of an array in other regions were not compared.
	if (strict && separator !== ',') throw new XlsUncalculated('number-text-depends-on-region');
	const text = strict ? `{${rows.map((row) => row.join(',')).join(';')}}` : rows.flat().join(`${separator} `);
	if (text.length > 32767) throw E.VALUE;
	return text;
});

interface Hit {
	at: number;
	length: number;
	/** Which list the delimiter comes from. */
	list: number;
}
/** Finds the next delimiter of some lists; of those at one place the first list and then the longest wins. */
function finder(c: CalcContext, lists: readonly (Operand | undefined)[], ignoreCase: boolean): (text: string, from: number) => Hit | undefined {
	const fold = (value: string): string => (ignoreCase ? value.toLowerCase() : value);
	const items = lists.flatMap((list, index) =>
		list === undefined || list === null ? [] : c.matrix(list).data.map((value) => ({ text: fold(c.text(value)), list: index })),
	);
	return (text, from) => {
		const source = fold(text);
		let best: Hit | undefined;
		for (const { text: item, list } of items) {
			const at = source.indexOf(item, from);
			if (at < 0) continue;
			if (!best || at < best.at || (at === best.at && list === best.list && item.length > best.length))
				best = { at, length: item.length, list };
		}
		return best;
	};
}
const side = (name: string, after: boolean): void =>
	def(name, 'trn?n?n?r?', (c, text: string, delimiters: Operand, given?: number, mode = 0, end = 0, absent?: Operand) => {
		const instance = whole(given ?? 1);
		if (instance === 0 || ![0, 1].includes(whole(mode)) || ![0, 1].includes(whole(end))) throw E.VALUE;
		const shortest = Math.min(...c.matrix(delimiters).data.map((item) => c.text(item).length));
		// An empty delimiter matches at once, at the end that the search starts from.
		if (shortest === 0) return after === (instance > 0 && text.length !== 1) ? text : '';
		if (Math.abs(instance) - 1 + shortest > text.length) throw given === undefined ? E.NA : E.VALUE;
		const find = finder(c, [delimiters], whole(mode) === 1);
		const found: { at: number; length: number }[] = [];
		for (let hit = find(text, 0); hit; hit = find(text, hit.at + hit.length)) found.push(hit);
		if (whole(end) === 1) {
			if (instance > 0) found.push({ at: text.length, length: 0 });
			else found.unshift({ at: 0, length: 0 });
		}
		const hit = found.at(instance > 0 ? instance - 1 : instance);
		if (!hit) {
			if (absent === undefined || absent === null) throw E.NA;
			return c.scalar(absent);
		}
		return after ? text.slice(hit.at + hit.length) : text.slice(0, hit.at);
	});
side('TEXTBEFORE', false);
side('TEXTAFTER', true);
def('TEXTSPLIT', 'trr?b?n?x?', (c, text: string, columns: Operand, rows?: Operand, skip = false, mode = 0, pad: Scalar = E.NA) => {
	if (![0, 1].includes(whole(mode)) || text === '') throw E.VALUE;
	for (const list of [columns, rows])
		if (list !== undefined && list !== null && c.matrix(list).data.some((item) => c.text(item) === '')) throw E.VALUE;
	const find = finder(c, [columns, rows], whole(mode) === 1);
	const table: string[][] = [[]];
	let from = 0;
	for (let hit = find(text, 0); hit; hit = find(text, from)) {
		table.at(-1)!.push(text.slice(from, hit.at));
		if (hit.list === 1) table.push([]);
		from = hit.at + hit.length;
	}
	table.at(-1)!.push(text.slice(from));
	const lines = skip ? table.map((line) => line.filter((part) => part !== '')).filter((line) => line.length) : table;
	const width = Math.max(0, ...lines.map((line) => line.length));
	return build(lines.length, width, (r, col) => lines[r]![col] ?? pad);
});
