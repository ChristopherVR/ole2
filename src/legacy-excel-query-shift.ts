/**
 * How Excel makes room when a query returns more rows or columns than before, and closes the gap
 * when it returns fewer. That depends on the `RefreshStyle` of the query table; each rule here was
 * measured with Excel 16.
 *
 * @module legacy-excel-query-shift
 */
import type { ShiftStep } from './legacy-excel-shift.js';
import type { XlsCell, XlsRange } from './legacy-excel-workbook-types.js';

export interface QueryGrowth {
	/** The old range, without a total row or columns that the user added. */
	range: XlsRange;
	/** Rows of the new result, with the header; at least 1. */
	lines: number;
	columns: number;
	/** Columns that the user added to a list. */
	added: number;
	/** `cells` moves the cells in the columns of the query, `rows` also the ones to their right. */
	style: 'cells' | 'rows' | 'overwrite';
	/** For a query in a list: whether it has a header and a total row. */
	list?: { header: boolean; total: boolean };
}

const MAX_ROW = 65535;
const MAX_COL = 255;

/** The moves before the new rows are written. */
export function querySteps(growth: QueryGrowth, cells: readonly XlsCell[]): ShiftStep[] {
	const steps = growth.style === 'overwrite' ? [] : moves(growth, cells);
	const { range, list, added } = growth;
	const count = growth.lines - (range.lastRow - range.firstRow + 1);
	if (!list || !count) return steps;
	const columns = [range.firstCol, range.lastCol + added] as const;
	const last = steps.at(-1);
	const none = { at: range.lastRow + 1, count: 0 };
	const step: ShiftStep = last?.axis === 'row' ? last : { axis: 'row', lane: columns, cells: none, references: none };
	step.whole = { first: range.firstRow + (list.header ? 1 : 0), last: range.lastRow, columns, ...list, count };
	return step === last ? steps : [...steps, step];
}

function moves({ range, lines, columns, added, style, list }: QueryGrowth, cells: readonly XlsCell[]): ShiftStep[] {
	const { firstRow, lastRow, firstCol, lastCol } = range;
	const steps: ShiftStep[] = [];
	const width = lastCol - firstCol + 1;
	if (columns > width && !added) {
		const cut = { at: lastCol + 1, count: columns - width };
		if (cut.at <= MAX_COL) steps.push({ axis: 'col', lane: [0, MAX_ROW], cells: cut, references: cut });
	}
	const count = lines - (lastRow - firstRow + 1);
	const last = firstCol + Math.min(width, columns) - 1 + added;
	if (style === 'rows') {
		// Rows below without content are used up first, and rows are never deleted.
		let free = 0;
		const used = new Set(cells.flatMap(({ row, col, value, formula }) => (col >= firstCol && col <= last && (value !== null || formula !== undefined) ? [row] : [])));
		const total = list?.total ? 1 : 0;
		while (free < count && !used.has(lastRow + total + free + 1)) free++;
		// Below a total row this is not known well enough; the cells in the way are then reported.
		if (count <= free || total) return steps;
		const more = count - free;
		const edge = { at: lastRow + free, count: more };
		steps.push({ axis: 'row', lane: [firstCol, MAX_COL], cells: { at: edge.at + 1, count: more }, references: edge });
		return steps;
	}
	const lane = [firstCol, last] as const;
	if (count > 0) {
		// References to the last row follow it, so that a sum over all rows still covers them.
		const edge = { at: lastRow, count };
		steps.push({ axis: 'row', lane, cells: { at: lastRow + 1, count }, references: edge, refilled: { row: lastRow, next: lastRow + count } });
	} else if (count < 0) {
		const cut = { at: lastRow + count + 1, count };
		steps.push({ axis: 'row', lane, cells: cut, references: { at: Math.max(firstRow + 1, lastRow + count), count }, refilled: { row: lastRow, next: lastRow + count } });
	}
	return steps;
}
