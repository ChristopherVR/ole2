/**
 * The grid of a table: rows and columns, merged and divided cells, and the
 * shapes in another drawing that fill cells and draw borders. Those refer to
 * cells by their place in the cell list, which has no fixed order.
 *
 * @module pub/edit-table
 */

import { getProp, PROP, setProps } from '../ppt/edit/shape-props.js';
import { atom, cloneNode, container } from '../ppt/edit/record-node.js';
import { ART, clientRecord, type ArtNode } from './escher.js';
import { cellField, decorationFields, decorations, gridField, setFields, tableOf } from './edit-shapes.js';
import { setTableText, type CellText } from './edit-table-text.js';
import { childrenOf, fieldOf, FT, joinBytes, longField, numberOf, PubFormatError, structField, u32, withField, wordField, type PubField } from './fields.js';
import { resize } from './geometry.js';
import { withoutLayout } from './layout.js';
import { refusePub } from './refusal.js';
import type { PubSession } from './session.js';
import { SHAPE } from './shape-fields.js';

export const CELL = { rowStart: 1, rowEnd: 2, columnStart: 3, columnEnd: 4, diagonal: 5, vertical: 7, height: 9, margins: 0x0a } as const;
/** Bits of the field that divides a cell: divided, direction, and which half. */
const HALF = { divided: 1, down: 2, first: 4 } as const;
const MAX_SIDE = 128;
const EMU = 12700;

export interface CellPlace {
	readonly row: number;
	readonly column: number;
	readonly rowEnd: number;
	readonly columnEnd: number;
	readonly fields: readonly PubField[];
	/** Second half of a cell that a diagonal line divides. */
	readonly second: boolean;
}
export interface Grid {
	readonly rows: number;
	readonly columns: number;
	readonly widths: readonly number[];
	readonly heights: readonly number[];
	readonly cellsObject: number;
	readonly story: number;
	readonly cells: readonly CellPlace[];
}
export function gridOf(session: PubSession, handle: number): Grid {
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

export const sum = (values: readonly number[]): number => values.reduce((total, value) => total + value, 0);
export const isMerged = (cell: CellPlace): boolean => cell.rowEnd > cell.row || cell.columnEnd > cell.column;

export function replaced(sizes: readonly number[], index: number, points: number): number[] {
	if (!Number.isInteger(index) || index < 0 || index >= sizes.length) refusePub('The table has no such row or column');
	if (typeof points !== 'number' || !(points >= 1 && points <= 1584)) refusePub('Table sizes must be 1 to 1584 points');
	return sizes.map((size, i) => (i === index ? Math.round(points * EMU) : size));
}
export function writeGrid(session: PubSession, handle: number, widths: readonly number[], heights: readonly number[]): void {
	const values: readonly PubField[] = [
		longField(SHAPE.rows, heights.length),
		longField(SHAPE.columns, widths.length),
		longField(SHAPE.tableWidth, sum(widths)),
		longField(SHAPE.tableHeight, sum(heights)),
		gridField(widths, heights),
	];
	const before = session.fields(handle);
	const old = childrenOf(before, SHAPE.grid).map((step) => numberOf(step.fields, 2) ?? 0);
	const columns = numberOf(before, SHAPE.columns)!;
	setFields(session, handle, (fields) => values.reduce<readonly PubField[]>((list, field) => withField(list, field.id, field), fields));
	// A table in a stretched group keeps its own sizes; only its frame is stretched.
	resize(session, session.shape(handle), sum(widths) / sum(old.slice(0, columns)), sum(heights) / sum(old.slice(columns)));
	session.quill = withoutLayout(session.quill);
}
/** The first cell is the one no field names. */
export const cellNumber = (index: number): PubField[] => (index ? [longField(3, index)] : []);
export const FILLED = 0x100010;
const RECTANGLE = { type: 1, flags: 0xa00 } as const;
/** The switch for an outline, stated as off: a shape that says nothing gets a black one. */
const NO_OUTLINE = 0x80000;
/** A shape without an object of its own, placed by table coordinates. */
export function decoration(fields: readonly PubField[], look: { readonly type: number; readonly flags: number } = RECTANGLE): ArtNode {
	const shape = container(ART.shape, [
		{ version: 2, instance: look.type, type: ART.info, data: joinBytes([u32(0), u32(look.flags)]) },
		atom(ART.properties, new Uint8Array(), 0, 3),
		clientRecord(ART.anchor, fields),
	]);
	setProps(shape, new Map([[PROP.lineFlags, NO_OUTLINE]]));
	return shape;
}
export function borderShape(table: number, piece: BorderPiece, color: number, width: number): ArtNode {
	const place = [...piece.from, ...piece.to].flatMap((value, i) => (value ? [longField(4 + i, value)] : []));
	const shape = decoration([longField(1, piece.direction), longField(2, table, FT.link), ...place]);
	setProps(shape, new Map([[PROP.fillColor, color], [PROP.fillFlags, FILLED], [PROP.lineWidth, width]]));
	return shape;
}

export type Axis = 'row' | 'column';
export type Place = readonly [row: number, column: number];
/** One step along a grid line; direction 1 runs across, 2 runs down. */
export interface BorderPiece {
	readonly direction: number;
	readonly from: Place;
	readonly to: Place;
}
const placeOfBorder = (fields: readonly PubField[]): BorderPiece => {
	const at = (id: number): number => numberOf(fields, id) ?? 0;
	return { direction: at(1), from: [at(4), at(5)], to: [at(6), at(7)] };
};
const isBorder = (fields: readonly PubField[]): boolean => fieldOf(fields, 1) !== undefined;
const ownDecorations = (session: PubSession, table: number): ArtNode[] => decorations(session).list.filter((node) => tableOf(node) === table);
const setAnchor = (node: ArtNode, fields: readonly PubField[]): void => {
	node.children!.find((child) => child.type === ART.anchor)!.data = clientRecord(ART.anchor, fields).data!;
};
const placeFields = (fields: readonly PubField[], { from, to }: BorderPiece): PubField[] =>
	[...from, ...to].reduce<readonly PubField[]>((list, value, i) => withField(list, 4 + i, value ? longField(4 + i, value) : undefined), fields) as PubField[];

export function borderAt(session: PubSession, table: number, piece: BorderPiece): ArtNode | undefined {
	const [along, across] = piece.direction === 1 ? [1, 0] : [0, 1];
	return ownDecorations(session, table).find((node) => {
		const place = placeOfBorder(decorationFields(node));
		if (place.direction !== piece.direction || (place.direction !== 1 && place.direction !== 2)) return false;
		return place.from[across!] === piece.from[across!] && place.from[along!]! <= piece.from[along!]! && place.to[along!]! > piece.from[along!]!;
	});
}
/** Set or remove one step of a border. One stored border may run along several cells: the rest of it stays. */
export function setBorderPiece(session: PubSession, table: number, piece: BorderPiece, look?: { readonly color: number; readonly width: number }): void {
	const old = borderAt(session, table, piece);
	const { remove, add } = decorations(session);
	if (old) {
		const fields = decorationFields(old);
		const { from, to } = placeOfBorder(fields);
		const along = piece.direction === 1 ? 1 : 0;
		remove(old);
		const rest: BorderPiece[] = [];
		if (from[along] < piece.from[along]) rest.push({ direction: piece.direction, from, to: piece.from });
		if (to[along] > piece.to[along]) rest.push({ direction: piece.direction, from: piece.to, to });
		for (const part of rest) {
			const copy = cloneNode(old);
			setAnchor(copy, placeFields(fields, part));
			add(copy);
		}
	}
	if (look) add(borderShape(table, piece, look.color, look.width));
}

/** A cell of the table that is being built, and where its content comes from. */
interface NewCell {
	readonly place: Pick<CellPlace, 'row' | 'column' | 'rowEnd' | 'columnEnd' | 'fields'>;
	readonly text: CellText;
	/** Cell whose fill it keeps. */
	readonly fill?: number;
}
function rebuild(session: PubSession, table: number, grid: Grid, cells: readonly NewCell[]): void {
	const { remove, add } = decorations(session);
	const numbers = new Map<number, number[]>();
	cells.forEach(({ fill }, i) => fill !== undefined && numbers.set(fill, [...(numbers.get(fill) ?? []), i]));
	for (const node of ownDecorations(session, table)) {
		const fields = decorationFields(node);
		if (isBorder(fields)) continue;
		const [next, ...others] = numbers.get(numberOf(fields, 3) ?? 0) ?? [];
		if (next === undefined) remove(node);
		else setAnchor(node, withField(fields, 3, cellNumber(next)[0]));
		for (const other of others) {
			const copy = cloneNode(node);
			setAnchor(copy, withField(fields, 3, cellNumber(other)[0]));
			add(copy);
		}
	}
	session.quill = setTableText(session.quill, session.storyIndex(grid.story), cells.map((cell) => cell.text));
	setFields(session, grid.cellsObject, (fields) => {
		const list = cells.map(({ place }) => {
			const sides = childrenOf([cellField(place.row, place.column, place.rowEnd, place.columnEnd)], 0).filter((field) => field.id <= 4);
			return structField(0, [...sides, ...place.fields.filter((field) => field.id > 4)]);
		});
		return withField(withField(fields, 1, wordField(1, list.length)), 2, { ...fieldOf(fields, 2)!, fields: list });
	});
}
const kept = (cell: CellPlace, index: number): NewCell => ({ place: cell, text: { from: [index], look: index }, fill: index });
const secondHalf = (grid: Grid, cell: CellPlace): number => grid.cells.findIndex((other) => other.second && other.row === cell.row && other.column === cell.column);
/** Fields of a cell that is not divided. */
const undivided = (fields: readonly PubField[]): PubField[] => fields.filter((field) => field.id !== CELL.diagonal);
const spans = (cell: CellPlace, axis: Axis): readonly [number, number] => (axis === 'row' ? [cell.row, cell.rowEnd] : [cell.column, cell.columnEnd]);
const spanning = (cell: CellPlace, axis: Axis, first: number, last: number): CellPlace =>
	axis === 'row' ? { ...cell, row: first, rowEnd: last } : { ...cell, column: first, columnEnd: last };
const cellAt = (grid: Grid, row: number, column: number): number =>
	grid.cells.findIndex((cell) => cell.row <= row && cell.rowEnd >= row && cell.column <= column && cell.columnEnd >= column);

/** Insert an empty row or column that looks like the one before it, as in Publisher. Cells merged across the place grow. */
export function insertLine(session: PubSession, table: number, axis: Axis, at: number): void {
	const grid = gridOf(session, table);
	const count = axis === 'row' ? grid.rows : grid.columns;
	if (!Number.isInteger(at) || at < 0 || at > count) refusePub(`The table has no ${axis} at this position`);
	if (count >= MAX_SIDE) refusePub(`A table has at most ${MAX_SIDE} ${axis}s`);
	const like = Math.max(0, at - 1);
	const cells = grid.cells.map((cell, i): NewCell => {
		const [first, last] = spans(cell, axis);
		return kept(first >= at ? spanning(cell, axis, first + 1, last + 1) : last >= at ? spanning(cell, axis, first, last + 1) : cell, i);
	});
	const others = axis === 'row' ? grid.columns : grid.rows;
	for (let other = 0; other < others; other++) {
		const look = axis === 'row' ? cellAt(grid, like, other) : cellAt(grid, other, like);
		const [first, last] = spans(grid.cells[look]!, axis);
		if (first < at && last >= at) continue;
		const [row, column] = axis === 'row' ? [at, other] : [other, at];
		const place = { row, column, rowEnd: row, columnEnd: column, fields: undivided(grid.cells[look]!.fields) };
		cells.push({ place, text: { from: [], look }, fill: look });
	}
	rebuild(session, table, grid, inOrder(cells, grid));
	const line = axis === 'row' ? 0 : 1;
	for (const node of ownDecorations(session, table)) {
		const fields = decorationFields(node);
		if (!isBorder(fields)) continue;
		// A grid line at the place stays in front of the new line; borders that run across it grow.
		const place = placeOfBorder(fields);
		const across = place.from[line] === place.to[line];
		const from = place.from[line] > at || (!across && place.from[line] === at) ? 1 : 0;
		const to = place.to[line] > at ? 1 : 0;
		setAnchor(node, placeFields(fields, { ...place, from: shifted(place.from, line, from), to: shifted(place.to, line, across ? from : to) }));
	}
	growBorders(session, table, axis, at, grid.cells);
	growEdges(session, table, axis, at, others);
	const add = (sizes: readonly number[]): number[] => [...sizes.slice(0, at), sizes[like]!, ...sizes.slice(at)];
	writeGrid(session, table, axis === 'column' ? add(grid.widths) : grid.widths, axis === 'row' ? add(grid.heights) : grid.heights);
}
/** The outer borders of the line before the new one go on along it. */
function growEdges(session: PubSession, table: number, axis: Axis, at: number, sides: number): void {
	const step = (line: number, side: number): BorderPiece =>
		axis === 'row' ? { direction: 2, from: [line, side], to: [line + 1, side] } : { direction: 1, from: [side, line], to: [side, line + 1] };
	for (const side of [0, sides]) {
		const old = borderAt(session, table, step(at ? at - 1 : 1, side));
		if (!old || borderAt(session, table, step(at, side))) continue;
		const copy = cloneNode(old);
		setAnchor(copy, placeFields(decorationFields(old), step(at, side)));
		decorations(session).add(copy);
	}
}
/** Where a merged cell grew, the borders along its sides grow with it. */
function growBorders(session: PubSession, table: number, axis: Axis, at: number, before: readonly CellPlace[]): void {
	const { add } = decorations(session);
	const step = (line: number, along: number): BorderPiece =>
		axis === 'column'
			? { direction: 1, from: [line, along], to: [line, along + 1] }
			: { direction: 2, from: [along, line], to: [along + 1, line] };
	for (const cell of before) {
		const [first, last] = spans(cell, axis);
		if (first >= at || last < at) continue;
		const [side, end] = spans(cell, axis === 'row' ? 'column' : 'row');
		for (const line of [side, end + 1]) {
			const old = borderAt(session, table, step(line, at - 1));
			if (!old || borderAt(session, table, step(line, at))) continue;
			const copy = cloneNode(old);
			setAnchor(copy, placeFields(decorationFields(old), step(line, at)));
			add(copy);
		}
	}
}
const shifted = (place: Place, line: number, by: number): Place => (line === 0 ? [place[0] + by, place[1]] : [place[0], place[1] + by]);
/** A list that was in reading order stays in reading order. */
function inOrder(cells: readonly NewCell[], grid: Grid): readonly NewCell[] {
	const compare = (a: NewCell['place'], b: NewCell['place']): number => a.row - b.row || a.column - b.column;
	const ordered = grid.cells.every((cell, i) => i === 0 || compare(grid.cells[i - 1]!, cell) <= 0);
	return ordered ? [...cells].sort((a, b) => compare(a.place, b.place)) : cells;
}

/** Delete a row or column with the cells that lie in it alone; merged cells shrink. */
export function deleteLine(session: PubSession, table: number, axis: Axis, at: number): void {
	const grid = gridOf(session, table);
	const count = axis === 'row' ? grid.rows : grid.columns;
	if (!Number.isInteger(at) || at < 0 || at >= count) refusePub(`The table has no ${axis} at this position`);
	if (count < 2) refusePub(`A table needs at least one ${axis}`);
	const cells = grid.cells.flatMap((cell, i): NewCell[] => {
		const [first, last] = spans(cell, axis);
		if (first === at && last === at) return [];
		return [kept(spanning(cell, axis, first > at ? first - 1 : first, last >= at ? last - 1 : last), i)];
	});
	rebuild(session, table, grid, cells);
	const { remove } = decorations(session);
	const line = axis === 'row' ? 0 : 1;
	// The border in front of the next line goes, except where that is the edge of the table.
	const lost = at === count - 1 ? at : at + 1;
	for (const node of ownDecorations(session, table)) {
		const fields = decorationFields(node);
		if (!isBorder(fields)) continue;
		const place = placeOfBorder(fields);
		const [from, to] = [place.from[line], place.to[line]];
		if (from === to ? from === lost : from === at && to === at + 1) {
			remove(node);
			continue;
		}
		const before = (value: number): number => (value > at ? -1 : 0);
		setAnchor(node, placeFields(fields, { ...place, from: shifted(place.from, line, before(from)), to: shifted(place.to, line, before(to)) }));
	}
	const cut = (sizes: readonly number[]): number[] => sizes.filter((_, i) => i !== at);
	writeGrid(session, table, axis === 'column' ? cut(grid.widths) : grid.widths, axis === 'row' ? cut(grid.heights) : grid.heights);
}

export interface PubCellRange {
	readonly row: number;
	readonly column: number;
	readonly rowSpan: number;
	readonly columnSpan: number;
}
/**
 * Make one cell of a rectangle of cells. Their texts are joined with a space, as
 * Publisher does it. A divided cell gives the text of both halves and loses its line.
 */
export function mergeCells(session: PubSession, table: number, range: PubCellRange): void {
	const grid = gridOf(session, table);
	const { row, column, rowSpan, columnSpan } = range;
	const [rowEnd, columnEnd] = [row + rowSpan - 1, column + columnSpan - 1];
	if (![row, column, rowSpan, columnSpan].every(Number.isInteger) || row < 0 || column < 0 || rowSpan < 1 || columnSpan < 1 || rowEnd >= grid.rows || columnEnd >= grid.columns)
		refusePub('The cells to merge are outside the table');
	const inside = (cell: CellPlace): boolean => cell.row <= rowEnd && cell.rowEnd >= row && cell.column <= columnEnd && cell.columnEnd >= column;
	const taken = grid.cells.map((cell, index) => ({ cell, index })).filter(({ cell }) => inside(cell));
	if (taken.some(({ cell }) => cell.row < row || cell.rowEnd > rowEnd || cell.column < column || cell.columnEnd > columnEnd))
		refusePub('The cells to merge cut through a merged cell');
	if (taken.length < 2) refusePub('Merging needs at least two cells');
	taken.sort((a, b) => a.cell.row - b.cell.row || a.cell.column - b.cell.column || Number(a.cell.second) - Number(b.cell.second));
	for (const { cell } of taken) if (!cell.second) setDiagonalLine(session, table, cell);
	const first = taken[0]!;
	const merged: NewCell = {
		place: { row, column, rowEnd, columnEnd, fields: undivided(first.cell.fields) },
		text: { from: taken.map(({ index }) => index), look: first.index },
		fill: first.index,
	};
	rebuild(session, table, grid, grid.cells.flatMap((cell, i) => (i === first.index ? [merged] : inside(cell) ? [] : [kept(cell, i)])));
	for (let r = row; r <= rowEnd; r++)
		for (let c = column; c <= columnEnd; c++) {
			if (r > row) setBorderPiece(session, table, { direction: 1, from: [r, c], to: [r, c + 1] });
			if (c > column) setBorderPiece(session, table, { direction: 2, from: [r, c], to: [r + 1, c] });
		}
	session.quill = withoutLayout(session.quill);
}
/** Take a merged cell apart. All parts keep the fill, the first one the text; Publisher puts the text of the second half of a divided cell right behind it. */
export function splitCell(session: PubSession, table: number, index: number): void {
	const grid = gridOf(session, table);
	const cell = grid.cells[index]!;
	if (!isMerged(cell)) refusePub('Only a merged cell can be split');
	const second = secondHalf(grid, cell);
	setDiagonalLine(session, table, cell);
	const parts: NewCell[] = [];
	for (let row = cell.row; row <= cell.rowEnd; row++)
		for (let column = cell.column; column <= cell.columnEnd; column++) {
			const place = { row, column, rowEnd: row, columnEnd: column, fields: undivided(cell.fields) };
			parts.push(parts.length ? { place, text: { from: [], look: index }, fill: index } : { place, text: { from: second < 0 ? [index] : [index, second], look: index, between: '' }, fill: index });
		}
	rebuild(session, table, grid, inOrder(grid.cells.flatMap((other, i) => (i === index ? parts : i === second ? [] : [kept(other, i)])), grid));
	session.quill = withoutLayout(session.quill);
}
export type PubCellDiagonal = 'up' | 'down';
const DIAGONAL = 3;
const LINE = { type: 20, down: 0xa00, up: 0xa40, visible: 0x80008 } as const;
/** The line that is drawn where a cell is divided. */
export function diagonalLine(session: PubSession, table: number, cell: CellPlace): ArtNode | undefined {
	return ownDecorations(session, table).find((node) => {
		const place = placeOfBorder(decorationFields(node));
		return place.direction === DIAGONAL && place.from[0] === cell.row && place.from[1] === cell.column;
	});
}
export function setDiagonalLine(session: PubSession, table: number, cell: CellPlace, look?: { readonly color: number; readonly width: number }): void {
	const old = diagonalLine(session, table, cell);
	const { remove, add } = decorations(session);
	if (old) remove(old);
	const direction = diagonalOf(cell);
	if (!look) return;
	if (!direction) refusePub('Only a divided cell has a diagonal border');
	const place = [cell.row, cell.column, cell.rowEnd + 1, cell.columnEnd + 1].flatMap((value, i) => (value ? [longField(4 + i, value)] : []));
	const shape = decoration([longField(1, DIAGONAL), longField(2, table, FT.link), ...place], { type: LINE.type, flags: LINE[direction] });
	setProps(shape, new Map([[PROP.lineColor, look.color], [PROP.lineWidth, look.width], [PROP.lineFlags, LINE.visible]]));
	add(shape);
}
export const diagonalOf = (cell: CellPlace): PubCellDiagonal | undefined => {
	const value = numberOf(cell.fields, CELL.diagonal);
	return value === undefined || !(value & HALF.divided) ? undefined : value & HALF.down ? 'down' : 'up';
};
/** Divide a cell along a diagonal, or make one cell of the halves again. */
export function divideCell(session: PubSession, table: number, index: number, diagonal: PubCellDiagonal | undefined): void {
	const grid = gridOf(session, table);
	const cell = grid.cells[index]!;
	const old = diagonalOf(cell);
	if (old === diagonal) return;
	const second = secondHalf(grid, cell);
	const half = (bits: number): PubField[] => withField(cell.fields, CELL.diagonal, wordField(CELL.diagonal, HALF.divided | (diagonal === 'down' ? HALF.down : 0) | bits, FT.short));
	const first: NewCell = {
		place: { ...cell, fields: diagonal ? half(HALF.first) : undivided(cell.fields) },
		text: { from: !diagonal && second >= 0 ? [index, second] : [index], look: index },
		fill: index,
	};
	const line = diagonalLine(session, table, cell);
	const look = line && { color: getProp(line, PROP.lineColor) ?? 0, width: getProp(line, PROP.lineWidth) ?? 9525 };
	setDiagonalLine(session, table, cell);
	const other: NewCell[] = diagonal ? [{ place: { ...cell, fields: withField(half(0), CELL.height, undefined) }, text: { from: second < 0 ? [] : [second], look: index }, ...(second < 0 ? {} : { fill: second }) }] : [];
	// Publisher keeps second halves behind all cells.
	const rest = grid.cells.flatMap((item, i) => (i === index ? [first] : i === second ? [] : [kept(item, i)]));
	rebuild(session, table, grid, [...rest, ...other]);
	if (diagonal && look) setDiagonalLine(session, table, gridOf(session, table).cells[index]!, look);
	session.quill = withoutLayout(session.quill);
}
