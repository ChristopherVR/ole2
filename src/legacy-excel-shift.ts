/**
 * What inserting or deleting cells does to positions. A step moves the cells of a lane, some
 * columns when rows are inserted or some rows when columns are, and references to them follow.
 *
 * @module legacy-excel-shift
 */
import type { XlsRange } from './legacy-excel-workbook-types.js';

/** Cells inserted before `at`, or with a negative count deleted from `at` on. */
export interface Cut {
	at: number;
	count: number;
}

export interface ShiftStep {
	axis: 'row' | 'col';
	/** First and last column of the lane when rows move, and row when columns do. */
	lane: readonly [number, number];
	/** For the cells themselves. */
	cells: Cut;
	/** For formulas, names, validations and conditional formats, which Excel lets grow with the last row. */
	references: Cut;
	/** The last row of a query, which stays with its rules although the cells below it move, and where it is after them. */
	refilled?: { row: number; next: number };
	/** Rows of a list whose size changes: what refers to all of them still does afterwards. */
	whole?: WholeRows;
}

export interface WholeRows {
	first: number;
	last: number;
	columns: readonly [number, number];
	header: boolean;
	total: boolean;
	count: number;
}

type Span = readonly [number, number];

export const MAX_INDEX = { row: 65535, col: 255 } as const;
export const alongOf = (axis: ShiftStep['axis'], range: XlsRange): Span =>
	axis === 'row' ? [range.firstRow, range.lastRow] : [range.firstCol, range.lastCol];
export const acrossOf = (axis: ShiftStep['axis'], range: XlsRange): Span => alongOf(axis === 'row' ? 'col' : 'row', range);
export const rangeOf = (axis: ShiftStep['axis'], along: Span, across: Span): XlsRange => {
	const [rows, cols] = axis === 'row' ? [along, across] : [across, along];
	return { firstRow: rows[0], lastRow: rows[1], firstCol: cols[0], lastCol: cols[1] };
};

/** Where a span of rows or columns goes; undefined when nothing is left of it. */
export function slide([first, last]: Span, { at, count }: Cut, max: number): Span | undefined {
	if (count >= 0) {
		const start = first >= at ? first + count : first;
		return start > max ? undefined : [start, Math.min(max, last >= at ? last + count : last)];
	}
	const end = at - count - 1;
	if (first >= at && last <= end) return undefined;
	const start = first < at ? first : first <= end ? at : first + count;
	// A range down to the last row still ends there.
	if (last === max && first !== last) return [start, max];
	return [start, last < at ? last : last <= end ? at - 1 : last + count];
}

export const inLane = ({ axis, lane }: ShiftStep, range: XlsRange): boolean => {
	const [first, last] = acrossOf(axis, range);
	return first >= lane[0] && last <= lane[1];
};

/** Where a reference goes, to an area or to one cell. Excel leaves one alone that is wider than the cells that move. */
export function moveReference(step: ShiftStep, range: XlsRange, area = true): XlsRange | undefined {
	const { whole } = step;
	if (whole && area && range.firstCol >= whole.columns[0] && range.lastCol <= whole.columns[1]) {
		const starts = range.firstRow === whole.first || (whole.header && range.firstRow === whole.first - 1);
		if (starts && (range.lastRow === whole.last || (whole.total && range.lastRow === whole.last + 1))) return { ...range, lastRow: range.lastRow + whole.count };
	}
	if (!inLane(step, range)) {
		const { axis, lane, references: cut } = step;
		const [first, last] = acrossOf(axis, range);
		const [from, to] = alongOf(axis, range);
		if (cut.count >= 0 || from < cut.at || to >= cut.at - cut.count || first > lane[1] || last < lane[0]) return range;
		// All its cells in the lane are deleted: what is left is the part on one side.
		if (first >= lane[0]) return rangeOf(axis, [from, to], [lane[1] + 1, last]);
		return last <= lane[1] ? rangeOf(axis, [from, to], [first, lane[0] - 1]) : range;
	}
	const along = slide(alongOf(step.axis, range), step.references, MAX_INDEX[step.axis]);
	return along && rangeOf(step.axis, along, acrossOf(step.axis, range));
}

/** Where the cell at a coordinate goes. */
export function moveCell(step: ShiftStep, row: number, col: number): { row: number; col: number } | undefined {
	const range = moveWith(step, { firstRow: row, lastRow: row, firstCol: col, lastCol: col }, step.cells);
	return range && { row: range.firstRow, col: range.firstCol };
}

/** A range that moves with its cells, by one of the cuts of the step. */
export function moveWith(step: ShiftStep, range: XlsRange, cut: Cut): XlsRange | undefined {
	if (!inLane(step, range)) return range;
	const along = slide(alongOf(step.axis, range), cut, MAX_INDEX[step.axis]);
	return along && rangeOf(step.axis, along, acrossOf(step.axis, range));
}

/** Whether the range has cells inside the lane and outside it, and the ones inside move. */
export function isCut(step: ShiftStep, range: XlsRange): boolean {
	const [first, last] = acrossOf(step.axis, range);
	const [from, to] = step.lane;
	return last >= from && first <= to && !inLane(step, range) && alongOf(step.axis, range)[1] >= step.cells.at;
}

/** The part of a range that moves, where it goes, and the parts that stay. */
export function movePieces(step: ShiftStep, range: XlsRange, cut: Cut): XlsRange[] {
	const along = alongOf(step.axis, range);
	const [first, last] = acrossOf(step.axis, range);
	const [from, to] = step.lane;
	const moved = slide(along, cut, MAX_INDEX[step.axis]);
	if (moved?.[0] === along[0] && moved[1] === along[1]) return [range];
	const inside: Span = [Math.max(first, from), Math.min(last, to)];
	if (inside[0] > inside[1]) return [range];
	return [
		...(moved ? [rangeOf(step.axis, moved, inside)] : []),
		...(first < from ? [rangeOf(step.axis, along, [first, from - 1])] : []),
		...(last > to ? [rangeOf(step.axis, along, [to + 1, last])] : []),
	];
}

/** Put ranges together that form one rectangle. */
export function joinRanges(ranges: readonly XlsRange[]): XlsRange[] {
	const out = [...ranges];
	for (let i = 0; i < out.length; i++)
		for (let j = i + 1; j < out.length; j++) {
			const [a, b] = [out[i]!, out[j]!];
			const rows = a.firstCol === b.firstCol && a.lastCol === b.lastCol && a.firstRow <= b.lastRow + 1 && b.firstRow <= a.lastRow + 1;
			const cols = a.firstRow === b.firstRow && a.lastRow === b.lastRow && a.firstCol <= b.lastCol + 1 && b.firstCol <= a.lastCol + 1;
			if (!rows && !cols) continue;
			out[i] = {
				firstRow: Math.min(a.firstRow, b.firstRow), lastRow: Math.max(a.lastRow, b.lastRow),
				firstCol: Math.min(a.firstCol, b.firstCol), lastCol: Math.max(a.lastCol, b.lastCol),
			};
			out.splice(j, 1);
			// The larger one can reach a range that was passed.
			i = -1;
			break;
		}
	return out;
}
