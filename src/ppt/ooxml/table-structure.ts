/**
 * Rows, columns and merged cells of a DrawingML table (ECMA-376 part 1, 21.1.3).
 * A row has one element for every column; the squares that a merged cell covers
 * are marked, and only the first says how far the cell reaches.
 *
 * @module ppt/ooxml/table-structure
 */

import type { TableGrid, TableStep } from '../edit/tables.js';
import { refuse } from '../edit/text-body.js';
import { writeTextXml } from './text-xml.js';
import { attribute, child, childrenNamed, cloneElement, removeChildren, setAttribute, type XmlElement } from './xml.js';

const EMU_PER_UNIT = 1587.5;
const rowsOf = (table: XmlElement): XmlElement[] => childrenNamed(table, 'a:tr');
const cellsOf = (row: XmlElement): XmlElement[] => childrenNamed(row, 'a:tc');
const span = (cell: XmlElement, name: string): number => Number(attribute(cell, name) ?? 1);
const on = (cell: XmlElement, name: string): boolean => ['1', 'true'].includes(attribute(cell, name) ?? '');
const setSpan = (cell: XmlElement, name: string, value: number): void => setAttribute(cell, name, value > 1 ? value : undefined);
const MARKS = ['rowSpan', 'gridSpan', 'hMerge', 'vMerge'];

/** The same cell without text and without its part in a merged one. */
function blank(cell: XmlElement): XmlElement {
	const next = cloneElement(cell);
	const body = child(next, 'a:txBody');
	if (body) writeTextXml(body, '');
	for (const name of MARKS) setAttribute(next, name, undefined);
	return next;
}
/** Names along and across the direction in which lines are added or removed. */
interface Axis {
	along: 'rowSpan' | 'gridSpan';
	across: 'rowSpan' | 'gridSpan';
	alongMark: 'vMerge' | 'hMerge';
	acrossMark: 'vMerge' | 'hMerge';
}
const ROWS: Axis = { along: 'rowSpan', across: 'gridSpan', alongMark: 'vMerge', acrossMark: 'hMerge' };
const COLUMNS: Axis = { along: 'gridSpan', across: 'rowSpan', alongMark: 'hMerge', acrossMark: 'vMerge' };
/** Cells as [line][position], whichever way the lines run. */
type Lines = XmlElement[][];
const turned = (lines: Lines): Lines => lines[0]!.map((_, i) => lines.map((line) => line[i]!));

/** First square of the merged cell that covers a square. */
function originOf(lines: Lines, axis: Axis, line: number, at: number): { line: number; at: number } {
	while (at > 0 && on(lines[line]![at]!, axis.acrossMark)) at--;
	while (line > 0 && on(lines[line]![at]!, axis.alongMark)) line--;
	return { line, at };
}
function insert(lines: Lines, axis: Axis, at: number): void {
	const model = at > 0 ? at - 1 : 0;
	const grown = new Set<XmlElement>();
	const added = lines[model]!.map((_, position): XmlElement => {
		const origin = originOf(lines, axis, model, position);
		const source = lines[origin.line]![origin.at]!;
		const next = blank(source);
		if (origin.line < at && origin.line + span(source, axis.along) > at) {
			grown.add(source);
			setAttribute(next, axis.alongMark, 1);
			if (position > origin.at) setAttribute(next, axis.acrossMark, 1);
			else setSpan(next, axis.across, span(source, axis.across));
		} else if (position > origin.at) setAttribute(next, axis.acrossMark, 1);
		else setSpan(next, axis.across, span(source, axis.across));
		return next;
	});
	for (const cell of grown) setSpan(cell, axis.along, span(cell, axis.along) + 1);
	lines.splice(at, 0, added);
}
function remove(lines: Lines, axis: Axis, at: number): void {
	const seen = new Set<XmlElement>();
	lines[at]!.forEach((_, position) => {
		const origin = originOf(lines, axis, at, position);
		const cell = lines[origin.line]![origin.at]!;
		if (seen.has(cell)) return;
		seen.add(cell);
		const length = span(cell, axis.along);
		if (length < 2) return;
		setSpan(cell, axis.along, length - 1);
		// The rest of a cell that starts here goes on in the next line.
		if (origin.line === at) lines[at + 1]![origin.at] = cell;
	});
	for (const [position, cell] of (lines[at + 1] ?? []).entries()) if (on(cell, axis.alongMark) && originOf(lines, axis, at + 1, position).line === at) setAttribute(cell, axis.alongMark, undefined);
	lines.splice(at, 1);
}
function merge(lines: Lines, step: Extract<TableStep, { kind: 'merge' | 'unmerge' }>): void {
	const first = lines[step.row]![step.column]!;
	for (let r = 0; r < step.rowSpan; r++)
		for (let c = 0; c < step.columnSpan; c++) {
			const square = step.kind === 'merge' ? lines[step.row + r]![step.column + c]! : r || c ? blank(first) : first;
			if (square !== first && step.kind === 'merge') {
				const body = child(square, 'a:txBody');
				if (body) writeTextXml(body, '');
			}
			for (const name of MARKS) setAttribute(square, name, undefined);
			if (step.kind === 'merge') {
				if (!c) setSpan(square, 'gridSpan', step.columnSpan);
				else setAttribute(square, 'hMerge', 1);
				if (!r) setSpan(square, 'rowSpan', step.rowSpan);
				else setAttribute(square, 'vMerge', 1);
			}
			lines[step.row + r]![step.column + c] = square;
		}
}

/**
 * Join rows and columns that no cell separates any more. The binary format knows a
 * line of the grid only by the edges of its cells, so there it is gone as well.
 */
export function collapse(table: XmlElement): void {
	const grid = child(table, 'a:tblGrid') ?? refuse('OOXML copy has no table grid');
	for (const byRow of [true, false]) {
		const axis = byRow ? ROWS : COLUMNS;
		for (let at = 1; ; at++) {
			const rows = rowsOf(table);
			let lines = rows.map(cellsOf);
			if (!lines.length || lines.some((line) => line.length !== lines[0]!.length)) refuse('The OOXML copy of the table has other cells');
			const items = byRow ? rows : childrenNamed(grid, 'a:gridCol');
			if (at >= items.length) break;
			if (!byRow) lines = turned(lines);
			if (!lines[at]?.every((cell) => on(cell, axis.alongMark))) continue;
			remove(lines, axis, at);
			if (!byRow) lines = turned(lines);
			const [name, kept, gone] = [byRow ? 'h' : 'w', items[at - 1]!, items[at]!];
			setAttribute(kept, name, Number(attribute(kept, name) ?? 0) + Number(attribute(gone, name) ?? 0));
			const owner = byRow ? table : grid;
			owner.children.splice(owner.children.indexOf(gone), 1);
			placeCells(table, lines);
			at--;
		}
	}
}
function placeCells(table: XmlElement, lines: Lines): void {
	rowsOf(table).forEach((row, i) => {
		const rest = row.children.filter((item) => typeof item === 'string' || item.name !== 'a:tc');
		row.children = [...lines[i]!, ...rest];
		row.empty = false;
	});
}
/** Repeat changes of the grid in a:tbl. The sizes are those of the rows and columns afterwards. */
export function restructure(table: XmlElement, steps: readonly TableStep[], heights: readonly number[], widths: readonly number[]): void {
	const grid = child(table, 'a:tblGrid') ?? refuse('OOXML copy has no table grid');
	for (const step of steps) {
		const rows = rowsOf(table);
		let lines = rows.map(cellsOf);
		if (!lines.length || lines.some((line) => line.length !== childrenNamed(grid, 'a:gridCol').length)) refuse('The OOXML copy of the table has other cells');
		if ('row' in step) merge(lines, step);
		else {
			const byRow = step.axis === 'row';
			if (!byRow) lines = turned(lines);
			(step.kind === 'insert' ? insert : remove)(lines, byRow ? ROWS : COLUMNS, step.at);
			if (!byRow) lines = turned(lines);
			const [owner, items] = byRow ? [table, rows] : [grid, childrenNamed(grid, 'a:gridCol')];
			if (step.kind === 'insert') {
				const next = cloneElement(items[step.at > 0 ? step.at - 1 : 0]!);
				// It holds the identifier of the row or column.
				removeChildren(next, ['a:extLst']);
				const at = step.at > 0 ? owner.children.indexOf(items[step.at - 1]!) + 1 : owner.children.indexOf(items[0]!);
				owner.children.splice(at, 0, next);
			} else owner.children.splice(owner.children.indexOf(items[step.at]!), 1);
			(byRow ? heights : widths).forEach((size, i) => {
				const item = childrenNamed(owner, byRow ? 'a:tr' : 'a:gridCol')[i];
				if (step.kind === 'insert' && i === step.at && item) setAttribute(item, byRow ? 'h' : 'w', Math.round(size * EMU_PER_UNIT));
			});
		}
		placeCells(table, lines);
	}
	collapse(table);
}
/** Refuse a copy whose cells are not those of the binary table. */
export function checkCells(table: XmlElement, grid: TableGrid): void {
	const cells = rowsOf(table).flatMap((row, r) => cellsOf(row).flatMap((cell, c) => (on(cell, 'hMerge') || on(cell, 'vMerge') ? [] : [[r, c, span(cell, 'rowSpan'), span(cell, 'gridSpan')]])));
	if (JSON.stringify(cells) !== JSON.stringify(grid.cells.map((cell) => [cell.row, cell.column, cell.rowSpan, cell.columnSpan]))) refuse('The OOXML copy of the table has other merged cells');
}
