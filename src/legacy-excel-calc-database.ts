/**
 * Database functions of the formula calculator: a list with field names in its
 * first row, and a range of criteria.
 *
 * @module legacy-excel-calc-database
 */
import { criterion, Pattern } from './legacy-excel-calc-criteria.js';
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext } from './legacy-excel-calc-engine.js';
import { mean, variance } from './legacy-excel-calc-stats.js';
import {
	E,
	finite,
	isError,
	parseNumber,
	Reference,
	sum,
	XlsUncalculated,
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
	const pattern = new Pattern(`${/[*?]/.test(value) ? value : value.replaceAll('~', '~~')}*`);
	return (cell) => typeof cell === 'string' && pattern.matches(cell);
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
	const either: { column: number; test: (cell: Scalar) => boolean }[][] = [];
	for (let r = 1; r < rules.rows; r++) {
		const row: { column: number; test: (cell: Scalar) => boolean }[] = [];
		for (let k = 0; k < rules.cols; k++) {
			const value = rules.at(r, k);
			if (value === null) continue;
			const at = columnOf(table, rules.at(0, k));
			// A formula as a criterion is calculated anew for every record.
			if (at < 0) throw new XlsUncalculated('computed-criteria');
			row.push({ column: at, test: test(c, value) });
		}
		either.push(row);
	}
	const out: Scalar[] = [];
	for (let r = 1; r < table.rows; r++)
		if (either.some((row) => row.every((item) => item.test(table.at(r, item.column)))))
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
