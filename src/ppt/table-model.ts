/**
 * Handles for a table and its cells. Rows and columns count from zero.
 *
 * @module ppt/table-model
 */

import type { PptShape, PptText } from '../ppt-document.js';
import type { PptLineChange, PptLineFormat } from './edit/shape-format.js';
import type { GridEditor, PptTableSide, TableCell, TableGrid } from './edit/tables.js';

export type { PptTableSide } from './edit/tables.js';

/** Access of a table handle to its document. */
export interface TableHost {
	read: <T>(view: (grid: TableGrid) => T) => T;
	edit: (change: (grid: TableGrid, edit: GridEditor) => void) => void;
	/** Shape of a cell, looked up by its record. */
	shapeOf: (cell: TableCell) => PptShape;
	border: (grid: TableGrid, cell: TableCell, side: PptTableSide) => PptLineFormat | undefined;
}

/** One cell; a merged cell covers several rows or columns. */
export class PptTableCell {
	readonly row: number;
	readonly column: number;
	readonly rowSpan: number;
	readonly columnSpan: number;
	/** The cell's own shape: use it for the text, its formatting and the fill. */
	readonly shape: PptShape;
	readonly #table: PptTable;
	constructor(table: PptTable, cell: TableCell, shape: PptShape) {
		this.#table = table;
		({ row: this.row, column: this.column, rowSpan: this.rowSpan, columnSpan: this.columnSpan } = cell);
		this.shape = shape;
		Object.freeze(this);
	}
	get text(): string {
		return this.shape.text ?? '';
	}
	set text(value: string) {
		this.shape.text = value;
	}
	get texts(): readonly PptText[] {
		return this.shape.texts;
	}
	/** Line on one side; undefined where none is drawn. */
	border(side: PptTableSide): PptLineFormat | undefined {
		return this.#table.border(this.row, this.column, side);
	}
	/** Change the line on one or more sides, or remove it with `null`. Neighbouring cells share it. */
	setBorder(sides: PptTableSide | readonly PptTableSide[], change: PptLineChange | null): void {
		this.#table.setBorder(this.row, this.column, sides, change);
	}
}

export class PptTable {
	readonly #host: TableHost;
	constructor(host: TableHost) {
		this.#host = host;
		Object.freeze(this);
	}
	get rowCount(): number {
		return this.#host.read((grid) => grid.rows.length);
	}
	get columnCount(): number {
		return this.#host.read((grid) => grid.columns.length);
	}
	/** Row heights in master units (1/8 point). PowerPoint grows a row that its text does not fit. */
	get rowHeights(): readonly number[] {
		return this.#host.read((grid) => Object.freeze([...grid.rows]));
	}
	get columnWidths(): readonly number[] {
		return this.#host.read((grid) => Object.freeze([...grid.columns]));
	}
	/** Every cell once, row by row. */
	get cells(): readonly PptTableCell[] {
		const cells = this.#host.read((grid) => grid.cells.map((cell) => ({ ...cell })));
		return Object.freeze(cells.map((cell) => new PptTableCell(this, cell, this.#host.shapeOf(cell))));
	}
	/** The cell that covers a grid square; undefined outside the table, and where the file leaves out a cell.
	 * Any edit of the table adds the missing ones. */
	cell(row: number, column: number): PptTableCell | undefined {
		return this.cells.find(
			(cell) => cell.row <= row && row < cell.row + cell.rowSpan && cell.column <= column && column < cell.column + cell.columnSpan,
		);
	}
	/** Add a row that looks like the one above it. `index` is its new position; the end by default. */
	insertRow(index?: number, height?: number): void {
		this.#host.edit((grid, edit) => edit.insertRow(index ?? grid.rows.length, height));
	}
	insertColumn(index?: number, width?: number): void {
		this.#host.edit((grid, edit) => edit.insertColumn(index ?? grid.columns.length, width));
	}
	deleteRow(index: number): void {
		this.#host.edit((_grid, edit) => edit.deleteRow(index));
	}
	deleteColumn(index: number): void {
		this.#host.edit((_grid, edit) => edit.deleteColumn(index));
	}
	setRowHeight(index: number, height: number): void {
		this.#host.edit((_grid, edit) => edit.resize('rows', index, height));
	}
	setColumnWidth(index: number, width: number): void {
		this.#host.edit((_grid, edit) => edit.resize('columns', index, width));
	}
	/** Merge the cells between two corners. Their texts become paragraphs formatted like the first cell. */
	mergeCells(fromRow: number, fromColumn: number, toRow: number, toColumn: number): void {
		this.#host.edit((_grid, edit) => edit.merge([fromRow, fromColumn], [toRow, toColumn]));
	}
	/** Split a merged cell again; its text stays in the first cell. */
	unmergeCell(row: number, column: number): void {
		this.#host.edit((_grid, edit) => edit.unmerge(row, column));
	}
	border(row: number, column: number, side: PptTableSide): PptLineFormat | undefined {
		return this.#host.read((grid) => {
			const cell = grid.cells.find(
				(item) => item.row <= row && row < item.row + item.rowSpan && item.column <= column && column < item.column + item.columnSpan,
			);
			return cell && this.#host.border(grid, cell, side);
		});
	}
	setBorder(row: number, column: number, sides: PptTableSide | readonly PptTableSide[], change: PptLineChange | null): void {
		const list = typeof sides === 'string' ? [sides] : [...sides];
		this.#host.edit((_grid, edit) => edit.setBorder(edit.cellAt(row, column), list, change && { ...change }));
	}
	/** Set or remove every border of the table. */
	setBorders(change: PptLineChange | null): void {
		this.#host.edit((grid, edit) => {
			for (const cell of grid.cells) edit.setBorder(cell, ['top', 'left', 'bottom', 'right'], change && { ...change });
		});
	}
}
