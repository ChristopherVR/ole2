/** Tables: a grid of cells whose texts are parts of one story. */

import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { objectOwner } from './contents.js';
import { ART, clientRecord, type ArtNode } from './escher.js';
import { cellField, decorationFields, decorations, gridField, setFields, tableOf } from './edit-shapes.js';
import { childrenOf, fieldOf, FT, longField, numberOf, PubFormatError, structField, withField, wordField, type PubField } from './fields.js';
import { frameOf, setFrame } from './geometry.js';
import { atom, container } from '../ppt/edit/record-node.js';
import { refusePub } from './refusal.js';
import { type PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';
import { addTableText, removeTableText } from './edit-table-text.js';
import { withoutLayout } from './layout.js';
import { decodeColor, encodeColor, type PubColor } from './text-format.js';
import { PubText, type PubHost } from './text-model.js';
import { readCellEnds } from './tokens.js';

const EMU = 12700;
const toPoints = (value: number): number => Math.round((value / EMU) * 1000) / 1000;
const CELL = { rowStart: 1, rowEnd: 2, columnStart: 3, columnEnd: 4, diagonal: 5, vertical: 7, margins: 0x0a } as const;
const VERTICAL = ['top', 'middle', 'bottom'] as const;
const MAX_SIDE = 128;

export interface PubBorder {
	readonly color?: PubColor;
	readonly widthPoints: number;
}
export type PubCellSide = 'left' | 'top' | 'right' | 'bottom';
interface CellPlace {
	readonly row: number;
	readonly column: number;
	readonly rowEnd: number;
	readonly columnEnd: number;
	readonly fields: readonly PubField[];
	/** Second half of a cell that a diagonal line divides. */
	readonly second: boolean;
}
interface Grid {
	readonly rows: number;
	readonly columns: number;
	readonly widths: readonly number[];
	readonly heights: readonly number[];
	readonly cellsObject: number;
	readonly story: number;
	readonly cells: readonly CellPlace[];
}
function gridOf(session: PubSession, handle: number): Grid {
	const fields = session.fields(handle);
	const need = (id: number): number => numberOf(fields, id) ?? broken();
	const [rows, columns, cellsObject, story] = [need(SHAPE.rows), need(SHAPE.columns), need(SHAPE.cells), need(SHAPE.story)];
	const sizes = childrenOf(fields, SHAPE.grid).map((step) => numberOf(step.fields, 2) ?? 0);
	const divided = new Set<number>();
	const cells = childrenOf(session.fields(cellsObject), 2).map((cell): CellPlace => {
		const at = (id: number): number => numberOf(cell.fields, id) ?? 0;
		const place = at(CELL.rowStart) * columns + at(CELL.columnStart);
		const second = divided.has(place);
		if (at(CELL.diagonal)) divided.add(place);
		return { row: at(CELL.rowStart), rowEnd: at(CELL.rowEnd), column: at(CELL.columnStart), columnEnd: at(CELL.columnEnd), fields: cell.fields ?? [], second };
	});
	const area = cells.filter((cell) => !cell.second).reduce((sum, cell) => sum + (cell.rowEnd - cell.row + 1) * (cell.columnEnd - cell.column + 1), 0);
	if (sizes.length !== rows + columns || area !== rows * columns || cells.some((cell) => cell.rowEnd >= rows || cell.columnEnd >= columns)) broken();
	return { rows, columns, cellsObject, story, cells, widths: sizes.slice(0, columns), heights: sizes.slice(columns) };
}
function broken(): never {
	throw new PubFormatError('Invalid Publisher table');
}

/** A table is as large as its rows and columns, whatever its frame says. */
export function tableSize(session: PubSession, handle: number): { width: number; height: number } {
	const { widths, heights } = gridOf(session, handle);
	return { width: sum(widths), height: sum(heights) };
}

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
			return ends[index] === undefined ? broken() : { start: index ? ends[index - 1]! + 1 : 0, end: ends[index]! };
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
	#cellIndex(grid: Grid): number {
		return this.row * grid.columns + this.column;
	}
	#fillShape(session: PubSession): ArtNode | undefined {
		const { grid } = this.#locate(session);
		return decorations(session).list.find((node) => {
			const fields = decorationFields(node);
			return tableOf(node) === this.#table && !fieldOf(fields, 1) && (numberOf(fields, 3) ?? 0) === this.#cellIndex(grid);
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
			const { grid } = this.#locate(session);
			const old = this.#fillShape(session);
			if (color === undefined) {
				if (old) decorations(session).remove(old);
				return;
			}
			const props = new Map([[PROP.fillColor, encodeColor(color)], [PROP.fillFlags, FILLED]]);
			if (old) return void setProps(old, props);
			const shape = decoration([longField(2, this.#table, FT.link), ...cellPlace(this.#cellIndex(grid))]);
			setProps(shape, props);
			decorations(session).add(shape);
		});
	}
	/** Grid points and direction of the border pieces along one side. */
	#pieces(cell: CellPlace, side: PubCellSide): { direction: number; from: [number, number]; to: [number, number] }[] {
		const flat = side === 'top' || side === 'bottom';
		const count = flat ? cell.columnEnd - cell.column + 1 : cell.rowEnd - cell.row + 1;
		return Array.from({ length: count }, (_, i) => {
			const row = side === 'bottom' ? cell.rowEnd + 1 : cell.row + (flat ? 0 : i);
			const column = side === 'right' ? cell.columnEnd + 1 : cell.column + (flat ? i : 0);
			return { direction: flat ? 1 : 2, from: [row, column], to: flat ? [row, column + 1] : [row + 1, column] };
		});
	}
	#borderShape(session: PubSession, piece: { direction: number; from: [number, number] }): ArtNode | undefined {
		return decorations(session).list.find((node) => {
			const fields = decorationFields(node);
			const at = (id: number): number => numberOf(fields, id) ?? 0;
			if (tableOf(node) !== this.#table || at(1) !== piece.direction) return false;
			const [along, across] = piece.direction === 1 ? [1, 0] : [0, 1];
			const [fromAcross, fromAlong, toAlong] = piece.direction === 1 ? [at(4), at(5), at(7)] : [at(5), at(4), at(6)];
			return fromAcross === piece.from[across!] && fromAlong <= piece.from[along!]! && toAlong > piece.from[along!]!;
		});
	}
	/** Border on one side; undefined when there is none. */
	border(side: PubCellSide): PubBorder | undefined {
		const session = this.#host.view();
		const { cell } = this.#locate(session);
		const shape = this.#borderShape(session, this.#pieces(cell, side)[0]!);
		if (!shape) return undefined;
		const color = decodeColor(getProp(shape, PROP.fillColor) ?? 0, session.scheme);
		return Object.freeze({ widthPoints: toPoints(getProp(shape, PROP.lineWidth) ?? 9525), ...(color ? { color } : {}) });
	}
	/** Set the border of one side, which a neighbouring cell shares; null removes it. */
	setBorder(side: PubCellSide, border: PubBorder | null): void {
		if (!['left', 'top', 'right', 'bottom'].includes(side)) refusePub('Unknown cell side');
		this.#host.edit((session) => {
			const { cell } = this.#locate(session);
			for (const piece of this.#pieces(cell, side)) this.#setPiece(session, piece, border);
		});
	}
	#setPiece(session: PubSession, piece: { direction: number; from: [number, number]; to: [number, number] }, border: PubBorder | null): void {
		const old = this.#borderShape(session, piece);
		const { remove, add } = decorations(session);
		if (old) {
			remove(old);
			this.#keepRest(old, piece, add);
		}
		if (!border) return;
		if (typeof border.widthPoints !== 'number' || !(border.widthPoints > 0 && border.widthPoints <= 1584)) refusePub('Border width must be more than 0 and at most 1584 points');
		add(borderShape(this.#table, piece, encodeColor(border.color ?? { rgb: '000000' }), Math.round(border.widthPoints * EMU)));
	}
	/** One stored border may run along several cells: keep what lies outside the piece. */
	#keepRest(old: ArtNode, piece: { direction: number; from: [number, number]; to: [number, number] }, add: (shape: ArtNode) => void): void {
		const fields = decorationFields(old);
		const from: [number, number] = [numberOf(fields, 4) ?? 0, numberOf(fields, 5) ?? 0];
		const to: [number, number] = [numberOf(fields, 6) ?? 0, numberOf(fields, 7) ?? 0];
		const along = piece.direction === 1 ? 1 : 0;
		const color = getProp(old, PROP.fillColor) ?? 0;
		const width = getProp(old, PROP.lineWidth) ?? 9525;
		if (from[along] < piece.from[along]) add(borderShape(this.#table, { direction: piece.direction, from, to: piece.from }, color, width));
		if (to[along] > piece.to[along]) add(borderShape(this.#table, { direction: piece.direction, from: piece.to, to }, color, width));
	}
}
/** The first cell is the one no field names. */
const cellPlace = (index: number): PubField[] => (index ? [longField(3, index)] : []);
const FILLED = 0x100010;
/** A shape without an object of its own, placed by table coordinates. */
function decoration(fields: readonly PubField[]): ArtNode {
	return container(ART.shape, [
		{ version: 2, instance: 1, type: ART.info, data: new Uint8Array([0, 0, 0, 0, 0, 0x0a, 0, 0]) },
		atom(ART.properties, new Uint8Array(), 0, 3),
		clientRecord(ART.anchor, fields),
	]);
}
function borderShape(table: number, piece: { direction: number; from: [number, number]; to: [number, number] }, color: number, width: number): ArtNode {
	const place = [...piece.from, ...piece.to].flatMap((value, i) => (value ? [longField(4 + i, value)] : []));
	const shape = decoration([longField(1, piece.direction), longField(2, table, FT.link), ...place]);
	setProps(shape, new Map([[PROP.fillColor, color], [PROP.fillFlags, FILLED], [PROP.lineWidth, width]]));
	return shape;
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
		this.#host.edit((session) => {
			const grid = simpleGrid(session, this.#id);
			const count = axis === 'row' ? grid.rows : grid.columns;
			if (!Number.isInteger(at) || at < 0 || at > count) refusePub(`The table has no ${axis} at this position`);
			if (count >= MAX_SIDE) refusePub(`A table has at most ${MAX_SIDE} ${axis}s`);
			const like = Math.max(0, at - 1);
			const cells: { place: CellPlace; from?: number }[] = [];
			forGrid(grid.rows + (axis === 'row' ? 1 : 0), grid.columns + (axis === 'column' ? 1 : 0), (row, column) => {
				const line = axis === 'row' ? row : column;
				const old = line === at ? like : line > at ? line - 1 : line;
				const source = axis === 'row' ? old * grid.columns + column : row * grid.columns + old;
				const place = { ...grid.cells[source]!, row, column, rowEnd: row, columnEnd: column };
				cells.push(line === at ? { place } : { place, from: source });
			});
			const add = (sizes: readonly number[]): number[] => [...sizes.slice(0, at), sizes[like]!, ...sizes.slice(at)];
			moveDecorations(session, this.#id, grid.columns, grid.columns + (axis === 'column' ? 1 : 0), axis, (line) => (line >= at ? line + 1 : line), at);
			session.quill = addTableText(session.quill, session.storyIndex(grid.story), cells.map((cell) => cell.from));
			writeCells(session, grid.cellsObject, cells.map((cell) => cell.place));
			writeGrid(session, this.#id, axis === 'column' ? add(grid.widths) : grid.widths, axis === 'row' ? add(grid.heights) : grid.heights);
		});
	}
	#remove(axis: Axis, at: number): void {
		this.#host.edit((session) => {
			const grid = simpleGrid(session, this.#id);
			const count = axis === 'row' ? grid.rows : grid.columns;
			if (!Number.isInteger(at) || at < 0 || at >= count) refusePub(`The table has no ${axis} at this position`);
			if (count < 2) refusePub(`A table needs at least one ${axis}`);
			const kept = grid.cells.map((cell, index) => ({ cell, index })).filter(({ cell }) => cell[axis] !== at);
			const cut = (sizes: readonly number[]): number[] => sizes.filter((_, i) => i !== at);
			moveDecorations(session, this.#id, grid.columns, grid.columns - (axis === 'column' ? 1 : 0), axis, (line) => (line > at ? line - 1 : line), undefined, at);
			session.quill = removeTableText(session.quill, session.storyIndex(grid.story), kept.map(({ index }) => index));
			writeCells(
				session,
				grid.cellsObject,
				kept.map(({ cell }) => {
					const row = axis === 'row' && cell.row > at ? cell.row - 1 : cell.row;
					const column = axis === 'column' && cell.column > at ? cell.column - 1 : cell.column;
					return { ...cell, row, column, rowEnd: row, columnEnd: column };
				}),
			);
			writeGrid(session, this.#id, axis === 'column' ? cut(grid.widths) : grid.widths, axis === 'row' ? cut(grid.heights) : grid.heights);
		});
	}
}
type Axis = 'row' | 'column';
function forGrid(rows: number, columns: number, visit: (row: number, column: number) => void): void {
	for (let row = 0; row < rows; row++) for (let column = 0; column < columns; column++) visit(row, column);
}
/** Rows and columns move only in a table without merged or divided cells. */
function simpleGrid(session: PubSession, handle: number): Grid {
	const grid = gridOf(session, handle);
	if (grid.cells.some((cell, i) => cell.second || cell.row !== cell.rowEnd || cell.column !== cell.columnEnd || cell.row * grid.columns + cell.column !== i))
		refusePub('Rows and columns of a table with merged or divided cells cannot be added or deleted');
	return grid;
}
function replaced(sizes: readonly number[], index: number, points: number): number[] {
	if (!Number.isInteger(index) || index < 0 || index >= sizes.length) refusePub('The table has no such row or column');
	if (typeof points !== 'number' || !(points >= 1 && points <= 1584)) refusePub('Table sizes must be 1 to 1584 points');
	return sizes.map((size, i) => (i === index ? Math.round(points * EMU) : size));
}
const sum = (values: readonly number[]): number => values.reduce((total, value) => total + value, 0);
function writeGrid(session: PubSession, handle: number, widths: readonly number[], heights: readonly number[]): void {
	const values: readonly PubField[] = [
		longField(SHAPE.rows, heights.length),
		longField(SHAPE.columns, widths.length),
		longField(SHAPE.tableWidth, sum(widths)),
		longField(SHAPE.tableHeight, sum(heights)),
		gridField(widths, heights),
	];
	const found = session.shape(handle);
	const frame = frameOf(session, found)!;
	setFields(session, handle, (fields) => values.reduce<readonly PubField[]>((list, field) => withField(list, field.id, field), fields));
	setFrame(session, found, { ...frame, width: sum(widths), height: sum(heights) });
	session.quill = withoutLayout(session.quill);
}
function writeCells(session: PubSession, handle: number, cells: readonly CellPlace[]): void {
	setFields(session, handle, (fields) => {
		const list = cells.map((cell) => {
			const place = childrenOf([cellField(cell.row, cell.column, cell.rowEnd, cell.columnEnd)], 0).filter((field) => field.id <= 4);
			return structField(0, [...place, ...cell.fields.filter((field) => field.id > 4)]);
		});
		const array = { ...fieldOf(fields, 2)!, fields: list.map((cell, i) => ({ ...cell, id: childrenOf(fields, 2)[0]?.id === 0 ? 0 : i })) };
		return withField(withField(fields, 1, wordField(1, list.length)), 2, array);
	});
}
/** Shift fills and borders behind an inserted or deleted row or column. */
function moveDecorations(
	session: PubSession,
	table: number,
	oldColumns: number,
	columns: number,
	axis: Axis,
	move: (line: number) => number,
	inserted?: number,
	deleted?: number,
): void {
	if (objectOwner(session.object(table)) === undefined) broken();
	const { list, remove } = decorations(session);
	for (const node of list.filter((item) => tableOf(item) === table)) {
		const anchor = node.children!.find((child) => child.type === ART.anchor)!;
		let fields = decorationFields(node);
		if (!fieldOf(fields, 1)) {
			const index = numberOf(fields, 3) ?? 0;
			const place = { row: Math.floor(index / oldColumns), column: index % oldColumns };
			if (place[axis] === deleted) {
				remove(node);
				continue;
			}
			place[axis] = move(place[axis]);
			fields = withField(fields, 3, cellPlace(place.row * columns + place.column)[0]);
		} else {
			const [first, last] = axis === 'row' ? [4, 6] : [5, 7];
			const from = numberOf(fields, first) ?? 0;
			const to = numberOf(fields, last) ?? 0;
			const across = from === to;
			if (deleted !== undefined && (across ? from === deleted + 1 && deleted > 0 : from === deleted && to === deleted + 1)) {
				remove(node);
				continue;
			}
			// Grid lines behind the change move; a line at the change stays in front of a new row.
			const next = (line: number): number => (inserted !== undefined ? (line > inserted || (!across && line === inserted && line === from) ? line + 1 : line) : move(line));
			const values: [number, number][] = [[first, across ? next(from) : next(from)], [last, across ? next(to) : inserted !== undefined ? (to > inserted ? to + 1 : to) : move(to)]];
			for (const [id, value] of values) fields = withField(fields, id, value ? longField(id, value) : undefined);
		}
		anchor.data = clientRecord(ART.anchor, fields).data!;
	}
}
