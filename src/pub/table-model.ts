/** Tables: a grid of cells whose texts are parts of one story. */

import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { readFill, type PptFillChange, type PptFillFormat } from '../ppt/edit/shape-format.js';
import type { ArtNode } from './escher.js';
import { decorationFields, decorations, setFields, tableOf } from './edit-shapes.js';
import {
	borderAt, CELL, cellNumber, decoration, deleteLine, diagonalLine, diagonalOf, divideCell, FILLED, gridOf, insertLine, mergeCells, replaced, setBorderPiece, setDiagonalLine, splitCell, writeGrid,
	type Axis, type BorderPiece, type CellPlace, type Grid, type PubCellDiagonal, type PubCellRange,
} from './edit-table.js';
import { childrenOf, fieldOf, FT, longField, numberOf, PubFormatError, withField, wordField, type PubField } from './fields.js';
import { setFill } from './fill.js';
import { refusePub } from './refusal.js';
import { schemeOf, type PubSession } from './session.js';
import { decodeColor, encodeColor, type PubColor } from './text-format.js';
import { shownRows } from './shown-size.js';
import type { PubMeasureOptions, PubTextMeasure, TextSource } from './text-measure.js';
import { PubText, type PubHost } from './text-model.js';
import { readCellEnds } from './tokens.js';

const EMU = 12700;
const toPoints = (value: number): number => Math.round((value / EMU) * 1000) / 1000;
const VERTICAL = ['top', 'middle', 'bottom'] as const;

export interface PubBorder {
	readonly color?: PubColor;
	readonly widthPoints: number;
}
/** `diagonal` is the line through a divided cell. */
export type PubCellSide = 'left' | 'top' | 'right' | 'bottom' | 'diagonal';
export class PubTableCell {
	readonly #host: PubHost;
	readonly #table: number;
	readonly row: number;
	readonly column: number;
	/** @internal */
	constructor(host: PubHost, table: number, row: number, column: number) {
		this.#host = host;
		this.#table = table;
		this.row = row;
		this.column = column;
		Object.freeze(this);
	}
	#locate(session: PubSession): { grid: Grid; index: number; cell: CellPlace } {
		const grid = gridOf(session, this.#table);
		const index = grid.cells.findIndex((cell) => cell.row === this.row && cell.column === this.column);
		return index < 0 ? refusePub('The table cell no longer exists') : { grid, index, cell: grid.cells[index]! };
	}
	get rowSpan(): number {
		const { cell } = this.#locate(this.#host.view());
		return cell.rowEnd - cell.row + 1;
	}
	get columnSpan(): number {
		const { cell } = this.#locate(this.#host.view());
		return cell.columnEnd - cell.column + 1;
	}
	get text(): PubText {
		return this.#half((session) => this.#locate(session).index)!;
	}
	/** Text of the other half of a cell that a diagonal line divides. */
	get secondText(): PubText | undefined {
		return this.#half((session) =>
			this.#locate(session).grid.cells.findIndex((cell) => cell.second && cell.row === this.row && cell.column === this.column),
		);
	}
	#half(find: (session: PubSession) => number): PubText | undefined {
		const { grid } = this.#locate(this.#host.view());
		if (find(this.#host.view()) < 0) return undefined;
		return new PubText(this.#host, grid.story, (session, story) => {
			const index = find(session);
			const ends = readCellEnds(session.quill, story);
			if (!ends) {
				const { start, end } = session.quill.stories[story]!;
				return { start: 0, end: end - start - 1 };
			}
			if (ends[index] === undefined) throw new PubFormatError('Invalid Publisher table');
			return { start: index ? ends[index - 1]! + 1 : 0, end: ends[index]! };
		});
	}
	get verticalAlignment(): (typeof VERTICAL)[number] {
		return VERTICAL[numberOf(this.#locate(this.#host.view()).cell.fields, CELL.vertical) ?? 0] ?? 'top';
	}
	set verticalAlignment(value: (typeof VERTICAL)[number]) {
		const index = VERTICAL.indexOf(value);
		if (index < 0) refusePub('Unknown vertical alignment');
		this.#setField(CELL.vertical, index ? wordField(CELL.vertical, index, FT.short) : undefined);
	}
	#setField(id: number, field: PubField | undefined): void {
		this.#host.edit((session) => {
			const { grid, index } = this.#locate(session);
			setFields(session, grid.cellsObject, (fields) =>
				withField(fields, 2, {
					...fieldOf(fields, 2)!,
					fields: childrenOf(fields, 2).map((cell, i) => (i === index ? { ...cell, fields: withField(cell.fields!, id, field) } : cell)),
				}),
			);
		});
	}
	/** @internal The drawing that fills the cell. */
	get fillShape(): ArtNode | undefined {
		return this.#fillShape(this.#host.view());
	}
	#fillShape(session: PubSession): ArtNode | undefined {
		const { index } = this.#locate(session);
		return decorations(session).list.find((node) => {
			const fields = decorationFields(node);
			return tableOf(node) === this.#table && !fieldOf(fields, 1) && (numberOf(fields, 3) ?? 0) === index;
		});
	}
	/** The fill with its pattern, gradient or picture; undefined when the cell is not filled. */
	get fill(): PptFillFormat | undefined {
		const session = this.#host.view();
		const shape = this.#fillShape(session);
		return shape && readFill([shape], schemeOf(session), { document: session.store.document, pictures: session.pictures });
	}
	/** Change the fill; `null` removes it. */
	setFill(change: PptFillChange | null): void {
		if (change === null) {
			this.fillColor = undefined;
			return;
		}
		this.#host.edit((session) => {
			let shape = this.#fillShape(session);
			if (!shape) {
				shape = decoration([longField(2, this.#table, FT.link), ...cellNumber(this.#locate(session).index)]);
				setProps(shape, new Map([[PROP.fillFlags, FILLED]]));
				decorations(session).add(shape);
			}
			setFill(session, shape, change);
		});
	}
	/** Fill colour; undefined when the cell is not filled. */
	get fillColor(): PubColor | undefined {
		const session = this.#host.view();
		const shape = this.#fillShape(session);
		const value = shape && getProp(shape, PROP.fillColor);
		return value === undefined ? undefined : decodeColor(value, session.scheme);
	}
	set fillColor(color: PubColor | undefined) {
		this.#host.edit((session) => {
			const { index } = this.#locate(session);
			const old = this.#fillShape(session);
			if (color === undefined) {
				if (old) decorations(session).remove(old);
				return;
			}
			const props = new Map([[PROP.fillColor, encodeColor(color)], [PROP.fillFlags, FILLED]]);
			if (old) return void setProps(old, props);
			const shape = decoration([longField(2, this.#table, FT.link), ...cellNumber(index)]);
			setProps(shape, props);
			decorations(session).add(shape);
		});
	}
	/** Grid points and direction of the border pieces along one side. */
	#pieces(cell: CellPlace, side: Exclude<PubCellSide, 'diagonal'>): BorderPiece[] {
		const flat = side === 'top' || side === 'bottom';
		const count = flat ? cell.columnEnd - cell.column + 1 : cell.rowEnd - cell.row + 1;
		return Array.from({ length: count }, (_, i) => {
			const row = side === 'bottom' ? cell.rowEnd + 1 : cell.row + (flat ? 0 : i);
			const column = side === 'right' ? cell.columnEnd + 1 : cell.column + (flat ? i : 0);
			return { direction: flat ? 1 : 2, from: [row, column], to: flat ? [row, column + 1] : [row + 1, column] };
		});
	}
	/** Border on one side; undefined when there is none. */
	border(side: PubCellSide): PubBorder | undefined {
		const session = this.#host.view();
		const { cell } = this.#locate(session);
		const slanted = side === 'diagonal';
		const shape = slanted ? diagonalLine(session, this.#table, cell) : borderAt(session, this.#table, this.#pieces(cell, side)[0]!);
		if (!shape) return undefined;
		const color = decodeColor(getProp(shape, slanted ? PROP.lineColor : PROP.fillColor) ?? 0, session.scheme);
		return Object.freeze({ widthPoints: toPoints(getProp(shape, PROP.lineWidth) ?? 9525), ...(color ? { color } : {}) });
	}
	/** Set the border of one side, which a neighbouring cell shares; null removes it. */
	setBorder(side: PubCellSide, border: PubBorder | null): void {
		if (!['left', 'top', 'right', 'bottom', 'diagonal'].includes(side)) refusePub('Unknown cell side');
		if (border && !(border.widthPoints > 0 && border.widthPoints <= 1584)) refusePub('Border width must be more than 0 and at most 1584 points');
		this.#host.edit((session) => {
			const { cell } = this.#locate(session);
			const look = border ? { color: encodeColor(border.color ?? { rgb: '000000' }), width: Math.round(border.widthPoints * EMU) } : undefined;
			if (side === 'diagonal') return setDiagonalLine(session, this.#table, cell, look);
			for (const piece of this.#pieces(cell, side)) setBorderPiece(session, this.#table, piece, look);
		});
	}
	/** Take a merged cell apart; the first of its cells keeps the text. */
	unmerge(): void {
		this.#host.edit((session) => splitCell(session, this.#table, this.#locate(session).index));
	}
	/** Diagonal line that divides the cell; `secondText` is the text behind it. */
	get diagonal(): PubCellDiagonal | undefined {
		return diagonalOf(this.#locate(this.#host.view()).cell);
	}
	/** Without the line, the second text goes behind the first one. */
	set diagonal(value: PubCellDiagonal | undefined) {
		if (value !== undefined && value !== 'up' && value !== 'down') refusePub('Unknown diagonal');
		this.#host.edit((session) => divideCell(session, this.#table, this.#locate(session).index, value));
	}
}

export class PubTable {
	readonly #host: PubHost;
	readonly #id: number;
	/** @internal */
	constructor(host: PubHost, id: number) {
		this.#host = host;
		this.#id = id;
		Object.freeze(this);
	}
	#grid(): Grid {
		return gridOf(this.#host.view(), this.#id);
	}
	get rowCount(): number {
		return this.#grid().rows;
	}
	get columnCount(): number {
		return this.#grid().columns;
	}
	get columnWidths(): readonly number[] {
		return Object.freeze(this.#grid().widths.map(toPoints));
	}
	get rowHeights(): readonly number[] {
		return Object.freeze(this.#grid().heights.map(toPoints));
	}
	/** Every cell once, by row and column of its top left corner. */
	get cells(): readonly PubTableCell[] {
		const { cells } = this.#grid();
		const sorted = cells.filter((cell) => !cell.second).sort((a, b) => a.row - b.row || a.column - b.column);
		return Object.freeze(sorted.map((cell) => new PubTableCell(this.#host, this.#id, cell.row, cell.column)));
	}
	/** Cell that covers a position; the same for all positions of a merged cell. */
	cell(row: number, column: number): PubTableCell {
		const found = this.#grid().cells.find((cell) => cell.row <= row && cell.rowEnd >= row && cell.column <= column && cell.columnEnd >= column);
		return found ? new PubTableCell(this.#host, this.#id, found.row, found.column) : refusePub('The table has no such cell');
	}
	setColumnWidth(column: number, points: number): void {
		this.#resize((widths) => replaced(widths, column, points), (heights) => heights);
	}
	/** Smallest height of a row; Publisher makes it higher when the text needs it. */
	setRowHeight(row: number, points: number): void {
		this.#resize((widths) => widths, (heights) => replaced(heights, row, points));
	}
	/**
	 * Heights of the rows with their text, as Publisher shows them. The stored
	 * heights stay as they were; `setRowHeight()` takes these. See
	 * `PubShape.measureText()` for `measure`.
	 */
	measureRows(measure: PubTextMeasure, options: PubMeasureOptions = {}): readonly number[] {
		const session = this.#host.view();
		const { cells } = this.#grid();
		const source = (index: number): TextSource => {
			const { row, column, second } = cells[index]!;
			const cell = this.cell(row, column);
			return (second ? cell.secondText! : cell.text).source;
		};
		return Object.freeze(shownRows(session, this.#id, source, measure, options).map((height) => Math.round(height * 1000) / 1000));
	}
	#resize(widths: (old: readonly number[]) => readonly number[], heights: (old: readonly number[]) => readonly number[]): void {
		this.#host.edit((session) => {
			const grid = gridOf(session, this.#id);
			writeGrid(session, this.#id, widths(grid.widths), heights(grid.heights));
		});
	}
	/** Insert an empty row before `row`, or at the end. */
	insertRow(row = this.rowCount): void {
		this.#insert('row', row);
	}
	insertColumn(column = this.columnCount): void {
		this.#insert('column', column);
	}
	deleteRow(row: number): void {
		this.#remove('row', row);
	}
	deleteColumn(column: number): void {
		this.#remove('column', column);
	}
	#insert(axis: Axis, at: number): void {
		this.#host.edit((session) => insertLine(session, this.#id, axis, at));
	}
	#remove(axis: Axis, at: number): void {
		this.#host.edit((session) => deleteLine(session, this.#id, axis, at));
	}
	/**
	 * Make one cell of a rectangle of cells. It keeps the look of the first one;
	 * the texts are joined with spaces.
	 */
	mergeCells(range: PubCellRange): PubTableCell {
		this.#host.edit((session) => mergeCells(session, this.#id, range));
		return new PubTableCell(this.#host, this.#id, range.row, range.column);
	}
}
