/**
 * Database functions of the formula calculator: a list with field names in its
 * first row, and a range of criteria.
 *
 * @module legacy-excel-calc-database
 */
import { criterion, Pattern } from './legacy-excel-calc-criteria.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import { CalcContext } from './legacy-excel-calc-engine.js';
import { mean, variance } from './legacy-excel-calc-stats.js';
import type { CalcNode, Corner } from './legacy-excel-calc-tokens.js';
import {
	E,
	finite,
	isError,
	parseNumber,
	Reference,
	sum,
	type Matrix,
	type Operand,
	type Scalar,
} from './legacy-excel-calc-values.js';

export const DATABASE: FunctionTable = new Map();
const def = definer(DATABASE);

/** Column of a field by name, or -1. */
function columnOf(table: Matrix, name: Scalar): number {
	if (typeof name !== 'string') return -1;
	const wanted = name.toLowerCase();
	for (let c = 0; c < table.cols; c++) {
		const title = table.at(0, c);
		if (typeof title === 'string' && title.toLowerCase() === wanted) return c;
	}
	return -1;
}
/** As in a filter, plain text stands for everything that starts with it. */
function test(c: CalcContext, value: Scalar): (cell: Scalar) => boolean {
	if (typeof value !== 'string' || /^[=<>]/.test(value) || parseNumber(value, c.rules) !== undefined)
		return criterion(value, c.rules);
	// A tilde at the end takes no character, so it must not take the star either.
	const start = !/[*?]/.test(value) ? value.replaceAll('~', '~~') : /~*$/.exec(value)![0].length % 2 ? value.slice(0, -1) : value;
	const pattern = new Pattern(`${start}*`);
	return (cell) => typeof cell === 'string' && pattern.matches(cell);
}
/** A copy of an expression for a record some rows below the first one. */
function lowered(node: CalcNode, rows: number, label: (index: number) => CalcNode | undefined, outside: (node: CalcNode) => boolean): CalcNode {
	const next = (item: CalcNode): CalcNode => lowered(item, rows, label, outside);
	const move = (corner: Corner): Corner =>
		corner.rowRel ? { ...corner, row: (corner.row + rows) & 0xffff } : corner;
	switch (node.type) {
		case 'ref': {
			const moved = { ...node, first: move(node.first), last: move(node.last) };
			return (node.first.rowRel || node.last.rowRel) && outside(moved) ? { type: 'refError' } : moved;
		}
		case 'name':
			return (node.ixti === undefined && label(node.index)) || node;
		case 'call':
			return { ...node, args: node.args.map(next) };
		case 'group':
			return { ...node, inner: next(node.inner) };
		case 'unary':
			return { ...node, arg: next(node.arg) };
		case 'binary':
			return { ...node, left: next(node.left), right: next(node.right) };
		default:
			return node;
	}
}
/** A criterion under a title that is no field: a formula about the first record, calculated for each one. */
function computed(c: CalcContext, base: Reference, criteria: Reference, r: number, k: number, value: Scalar): (record: number) => boolean {
	const holds = (result: Scalar): boolean => {
		if (isError(result)) return false;
		return typeof result === 'string' ? /^true$/i.test(result) : Boolean(result);
	};
	const { first: tab, r1, c1 } = criteria.areas[0]!;
	const [row, col] = [r1 + r, c1 + k];
	const unit = c.calculator.entry(tab, row, col)?.unit;
	if (!unit) return () => holds(value);
	const tree = unit.tree();
	const list = base.areas[0]!;
	const titles = c.matrix(base);
	const place = { tab, row, col, array: unit.range !== undefined, many: false, depth: c.place.depth };
	/** Relative references work only within the records. */
	const outside = (node: CalcNode): boolean => {
		const area = c.calculator.area(node, place);
		if (!area || area.first !== list.first || area.last !== list.first) return false;
		return area.r2 <= list.r1 || area.r1 > list.r2 || area.c2 < list.c1 || area.c1 > list.c2;
	};
	return (record) => {
		// A field's title works as a name, though its formula shows #NAME?.
		const label = (index: number): CalcNode | undefined => {
			const at = columnOf(titles, c.calculator.undefinedName(index) ?? null);
			if (at < 0) return undefined;
			const cell = { row: list.r1 + record, col: list.c1 + at, rowRel: false, colRel: false, offset: false };
			return { type: 'ref', first: cell, last: cell, tab: list.first, cls: 'V' };
		};
		try {
			const result = c.calculator.evaluate(lowered(tree, record - 1, label, outside), place, true);
			return holds(new CalcContext(c.calculator, place).scalar(result));
		} catch (error) {
			if (isError(error)) return false;
			throw error;
		}
	};
}
/** Values of a field in the records that meet the criteria; all fields without one. */
function records(c: CalcContext, base: Reference, field: Operand, criteria: Reference, counts: boolean): Scalar[] {
	const table = c.matrix(base);
	const rules = c.matrix(criteria);
	const id = c.scalar(field);
	if (rules.rows < 2 || (id === null && !counts)) throw E.VALUE;
	if (isError(id)) throw id;
	let column: number | undefined;
	if (typeof id === 'string') column = columnOf(table, id);
	else if (id !== null) {
		column = Math.trunc(c.number(id)) - 1;
		if (column >= table.cols) column = -1;
	}
	if (column !== undefined && column < 0) throw E.VALUE;
	const either: ((record: number) => boolean)[][] = [];
	for (let r = 1; r < rules.rows; r++) {
		const row: ((record: number) => boolean)[] = [];
		for (let k = 0; k < rules.cols; k++) {
			const value = rules.at(r, k);
			if (value === null) continue;
			const at = columnOf(table, rules.at(0, k));
			if (at >= 0) {
				const matches = test(c, value);
				row.push((record) => matches(table.at(record, at)));
			} else row.push(computed(c, base, criteria, r, k, value));
		}
		either.push(row);
	}
	const out: Scalar[] = [];
	for (let r = 1; r < table.rows; r++)
		if (either.some((row) => row.every((matches) => matches(r))))
			out.push(column === undefined ? 1 : table.at(r, column));
	return out;
}
const over = (name: string, run: (values: Scalar[]) => Scalar): void =>
	def(name, 'RrR', (c, base: Reference, field: Operand, criteria: Reference) => run(records(c, base, field, criteria, name.startsWith('DCOUNT'))));
const numbers = (name: string, run: (values: number[]) => number): void =>
	over(name, (values) => {
		const list: number[] = [];
		for (const value of values) {
			if (isError(value)) throw value;
			if (typeof value === 'number') list.push(value);
		}
		return finite(run(list));
	});
over('DCOUNT', (values) => values.filter((value) => typeof value === 'number').length);
over('DCOUNTA', (values) => values.filter((value) => value !== null).length);
over('DGET', (values) => {
	const found = values.filter((value) => value !== null);
	if (!found.length) throw E.VALUE;
	if (found.length > 1) throw E.NUM;
	return found[0]!;
});
numbers('DSUM', sum);
numbers('DAVERAGE', mean);
numbers('DMIN', (values) => values.reduce((a, b) => Math.min(a, b), values[0] ?? 0));
numbers('DMAX', (values) => values.reduce((a, b) => Math.max(a, b), values[0] ?? 0));
numbers('DPRODUCT', (values) => (values.length ? values.reduce((a, b) => a * b, 1) : 0));
numbers('DSTDEV', (values) => Math.sqrt(variance(values, true)));
numbers('DSTDEVP', (values) => Math.sqrt(variance(values, false)));
numbers('DVAR', (values) => variance(values, true));
numbers('DVARP', (values) => variance(values, false));
