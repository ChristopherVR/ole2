/**
 * Tables. PowerPoint 97-2003 stores one as a flagged group ([MS-ODRAW]
 * 2.3.4.37) that holds a rectangle for each cell and a line for each stretch
 * of border. The rows and columns only exist as the edges of those shapes.
 *
 * @module ppt/edit/tables
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { allShapes, forgetShapes, newShapeId } from './drawing-ids.js';
import { releaseLinks } from './links.js';
import { releasePictures, retainPictures } from './pictures.js';
import { shapeProp9 } from './prog-tags.js';
import { atom, childOf, childrenOf, cloneNode, container, encodeNodes, patched, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { writeLine, type PptLineChange } from './shape-format.js';
import { addTextRecords } from './shape-insert.js';
import { getComplexProp, getProp, PROP, setComplexProp, setProps, setTextProp } from './shape-props.js';
import { findShape, FSP, fspOf, groupSpace, patriarchOf, readAnchor, shapeFlags, shapeIdOf, writeAnchor, type FoundShape, type Rect } from './shape-tree.js';
import { checkText, refuse, TextBody } from './text-body.js';

const LINE = 20;
const RECTANGLE = 1;
const MAX_LINES = 75;
/** Edges this close together are the same grid line; other writers round differently. */
const TOLERANCE = 2;

export type PptTableSide = 'top' | 'bottom' | 'left' | 'right';
export interface TableCell {
	shape: PptNode;
	row: number;
	column: number;
	rowSpan: number;
	columnSpan: number;
	/** Lines across the cell. */
	diagonals: PptNode[];
}
/** Border shape of one grid square's edge; undefined where nothing is drawn. */
type Edge = PptNode | undefined;
export interface TableGrid {
	x: number;
	y: number;
	/** Row heights and column widths in slide units. */
	rows: number[];
	columns: number[];
	cells: TableCell[];
	/** [line][column]: lines above, between and below the rows. */
	across: Edge[][];
	/** [line][row]: lines left of, between and right of the columns. */
	down: Edge[][];
}

/** One change of the grid, which the OOXML copy of the table repeats. */
export type TableStep =
	| { readonly kind: 'insert' | 'delete'; readonly axis: 'row' | 'column'; readonly at: number }
	| { readonly kind: 'merge' | 'unmerge'; readonly row: number; readonly column: number; readonly rowSpan: number; readonly columnSpan: number };

export interface TableChanges {
	readonly steps: readonly TableStep[];
	/** Shape identifiers of new cells with those of the cells that they were copied from. */
	readonly copies: ReadonlyMap<number, number>;
}

export const isTable = (shape: PptNode): boolean =>
	(shapeFlags(shape) & FSP.group) !== 0 && ((getProp(shape, PROP.tableFlags) ?? 0) & 1) !== 0;
/** Refuse an edit that would break the grid of the table around a cell. */
export function keepTable(found: FoundShape, action: string): void {
	if (found.groups[0] && isTable(found.groups[0])) refuse(`A table cell cannot be ${action} on its own; edit its table`);
}

const sum = (values: readonly number[]): number => values.reduce((total, value) => total + value, 0);
function edgesOf(values: number[]): number[] {
	const edges: number[] = [];
	for (const value of values.sort((a, b) => a - b))
		if (!edges.length || value - edges[edges.length - 1]! > TOLERANCE) edges.push(value);
	return edges;
}
const indexNear = (edges: readonly number[], value: number): number =>
	edges.findIndex((edge) => Math.abs(edge - value) <= TOLERANCE);

/**
 * Cut a cell back to the squares that no cell in front of it hides. PowerPoint does so when they form
 * a rectangle with the cell's own first square; its result for other shapes follows no known rule.
 */
function cutBack(cell: TableCell, taken: ReadonlyMap<number, TableCell>, columnCount: number): 'seen' | 'hidden' | undefined {
	const seen = (row: number, column: number): boolean => taken.get(row * columnCount + column) === cell;
	const { row, column, rowSpan, columnSpan } = cell;
	let count = 0;
	for (let r = row; r < row + rowSpan; r++) for (let c = column; c < column + columnSpan; c++) if (seen(r, c)) count++;
	if (!count) return 'hidden';
	if (!seen(row, column)) return undefined;
	let [width, height] = [1, 1];
	while (width < columnSpan && seen(row, column + width)) width++;
	while (height < rowSpan && seen(row + height, column)) height++;
	for (let r = row; r < row + height; r++) for (let c = column; c < column + width; c++) if (!seen(r, c)) return undefined;
	if (width * height !== count) return undefined;
	[cell.rowSpan, cell.columnSpan] = [height, width];
	return 'seen';
}

/** Rows, columns and cells of a table. Grid squares without a cell shape are left out. */
export function readTable({ shape, unit }: FoundShape): TableGrid {
	const irregular = (): never => refuse('Table cells do not form a regular grid');
	if (!isTable(shape)) refuse('Shape is not a table');
	const frame = readAnchor(shape);
	const space = groupSpace(shape);
	if (!frame || !space || space.width <= 0 || space.height <= 0) return irregular();
	const cells: Array<{ shape: PptNode; rect: Rect }> = [];
	const lines: Array<{ shape: PptNode; rect: Rect }> = [];
	for (const member of unit.children!.slice(1)) {
		const rect = member.type === OA.SpContainer ? readAnchor(member) : undefined;
		if (!rect) return irregular();
		(fspOf(member).instance === LINE ? lines : cells).push({ shape: member, rect });
	}
	// A line off the cell edges adds a row or column, as it does in PowerPoint.
	const straight = lines.filter(({ rect }) => rect.width <= TOLERANCE || rect.height <= TOLERANCE);
	const parts = [...cells, ...straight];
	const xs = edgesOf(parts.flatMap(({ rect }) => [rect.x, rect.x + rect.width]));
	const ys = edgesOf(parts.flatMap(({ rect }) => [rect.y, rect.y + rect.height]));
	const rowCount = ys.length - 1;
	const columnCount = xs.length - 1;
	if (rowCount < 1 || columnCount < 1 || rowCount > 1000 || columnCount > 1000) return irregular();
	// PowerPoint takes more columns than the table was saved with, but shows an ordinary group for more rows.
	const heights = getComplexProp(shape, PROP.tableRowHeights);
	if (heights && heights.length >= 2 && rowCount > viewOf(heights).getUint16(0, true)) return irregular();
	const taken = new Map<number, TableCell>();
	const placed: TableCell[] = [];
	for (const { shape: cell, rect } of cells) {
		const [left, right] = [rect.x, rect.x + rect.width].map((value) => indexNear(xs, value));
		const [top, bottom] = [rect.y, rect.y + rect.height].map((value) => indexNear(ys, value));
		if (left! < 0 || top! < 0 || right! <= left! || bottom! <= top!) return irregular();
		const result: TableCell = { shape: cell, row: top!, column: left!, rowSpan: bottom! - top!, columnSpan: right! - left!, diagonals: [] };
		for (let r = top!; r < bottom!; r++) for (let c = left!; c < right!; c++) taken.set(r * columnCount + c, result);
		placed.push(result);
	}
	const seen = placed.filter((cell) => {
		const part = cutBack(cell, taken, columnCount);
		return part === undefined ? irregular() : part === 'seen';
	});
	const across: Edge[][] = ys.map(() => new Array<Edge>(columnCount).fill(undefined));
	const down: Edge[][] = xs.map(() => new Array<Edge>(rowCount).fill(undefined));
	for (const { shape: line, rect } of lines) {
		const flat = rect.height <= TOLERANCE;
		if (flat || rect.width <= TOLERANCE) {
			const [edges, along, at, from, to] = flat
				? ([across, xs, indexNear(ys, rect.y), rect.x, rect.x + rect.width] as const)
				: ([down, ys, indexNear(xs, rect.x), rect.y, rect.y + rect.height] as const);
			const start = indexNear(along, from);
			const end = indexNear(along, to);
			if (at < 0 || start < 0 || end < 0) return irregular();
			for (let i = start; i < end; i++) edges[at]![i] = line;
		} else {
			const r = indexNear(ys, rect.y);
			const c = indexNear(xs, rect.x);
			const cell = r < 0 || c < 0 ? undefined : taken.get(r * columnCount + c);
			if (!cell || cell.row !== r || cell.column !== c || cell.row + cell.rowSpan !== indexNear(ys, rect.y + rect.height) || cell.column + cell.columnSpan !== indexNear(xs, rect.x + rect.width))
				return irregular();
			cell.diagonals.push(line);
		}
	}
	// Whole units that still add up to the frame.
	const sizes = (edges: readonly number[], from: number, extent: number, total: number): number[] => {
		const at = edges.map((edge) => Math.round(((edge - from) / extent) * total));
		return at.slice(1).map((edge, i) => edge - at[i]!);
	};
	return {
		x: frame.x,
		y: frame.y,
		columns: sizes(xs, xs[0]!, xs[columnCount]! - xs[0]!, frame.width),
		rows: sizes(ys, ys[0]!, ys[rowCount]! - ys[0]!, frame.height),
		cells: seen.sort((a, b) => a.row - b.row || a.column - b.column),
		across,
		down,
	};
}

/** What a border looks like, without its identity and position. */
const lookOf = (line: PptNode): string =>
	String(encodeNodes(line.children!.filter((node) => node.type !== OA.FSP && node.type !== OA.ChildAnchor)));

function writeGrid(session: EditSession, sheetId: number, found: FoundShape, grid: TableGrid): void {
	const { shape, unit } = found;
	const sheet = session.edit(sheetId);
	const document = session.editDocument();
	const old = unit.children!.slice(1);
	const xs = [grid.x];
	const ys = [grid.y];
	for (const width of grid.columns) xs.push(xs[xs.length - 1]! + width);
	for (const height of grid.rows) ys.push(ys[ys.length - 1]! + height);
	const place = (node: PptNode, x: number, y: number, right: number, bottom: number): PptNode => {
		writeAnchor(node, { x, y, width: right - x, height: bottom - y }, true);
		return node;
	};
	const used = new Set<PptNode>();
	/** A line may stand for several stretches after an edit; copies get their own identifier. */
	const own = (line: PptNode): PptNode => {
		const copy = used.has(line) || !old.includes(line);
		used.add(line);
		if (!copy) return line;
		const next = cloneNode(line);
		const id = newShapeId(document, sheet);
		patched(fspOf(next), (view) => view.setUint32(0, id, true));
		return next;
	};
	const cells = grid.cells.sort((a, b) => a.row - b.row || a.column - b.column);
	const members: PptNode[] = [];
	const boxOf = (cell: TableCell) => [xs[cell.column]!, ys[cell.row]!, xs[cell.column + cell.columnSpan]!, ys[cell.row + cell.rowSpan]!] as const;
	for (const cell of cells) members.push(place(cell.shape, ...boxOf(cell)));
	for (const cell of cells) for (const line of cell.diagonals) members.push(place(own(line), ...boxOf(cell)));
	const looks = new Map<PptNode, string>();
	const look = (line: PptNode): string => {
		let value = looks.get(line);
		if (value === undefined) looks.set(line, (value = lookOf(line)));
		return value;
	};
	const stretches = (edges: readonly Edge[][], order: readonly number[], put: (line: PptNode, at: number, from: number, to: number) => PptNode): void => {
		for (const at of order) {
			const row = edges[at]!;
			for (let from = 0; from < row.length; ) {
				const line = row[from];
				let to = from + 1;
				while (line && to < row.length && row[to] && look(row[to]!) === look(line)) to++;
				if (line) members.push(put(own(line), at, from, to));
				from = to;
			}
		}
	};
	const inner = (count: number): number[] => Array.from({ length: count - 1 }, (_, i) => i + 1);
	const vertical = (line: PptNode, at: number, from: number, to: number): PptNode => place(line, xs[at]!, ys[from]!, xs[at]!, ys[to]!);
	const horizontal = (line: PptNode, at: number, from: number, to: number): PptNode => place(line, xs[from]!, ys[at]!, xs[to]!, ys[at]!);
	const [columns, rows] = [grid.columns.length, grid.rows.length];
	// PowerPoint's own order: inner lines first, then the outline.
	stretches(grid.down, inner(columns), vertical);
	stretches(grid.across, inner(rows), horizontal);
	stretches(grid.down, [0, columns], vertical);
	stretches(grid.across, [0, rows], horizontal);
	const gone = old.filter((node) => !members.includes(node));
	unit.children = [shape, ...members];
	const [right, bottom] = [xs[columns]!, ys[rows]!];
	writeAnchor(shape, { x: grid.x, y: grid.y, width: right - grid.x, height: bottom - grid.y }, false);
	childOf(shape, OA.FSPGR)!.data = new ByteWriter().i32(grid.x).i32(grid.y).i32(right).i32(bottom).toBytes();
	const heights = new ByteWriter().u16(rows).u16(rows).u16(4);
	for (const height of grid.rows) heights.i32(height);
	setComplexProp(shape, PROP.tableRowHeights, heights.toBytes());
	if (gone.length) {
		releasePictures(document, gone);
		forgetShapes(document, sheet, gone.length);
		releaseLinks(session, gone);
	}
}

/** Open a table for a structural edit and store the result. */
export function editTable(session: EditSession, sheetId: number, shapeId: number, change: (grid: TableGrid, edit: GridEditor) => void): void {
	const sheet = session.edit(sheetId, 'Slide');
	const found = findShape(sheet, shapeId);
	const grid = readTable(found);
	session.releaseMirrors(found, 'Table has an OOXML metroBlob mirror');
	for (const member of allShapes(found.unit))
		if (member !== found.shape) session.releaseMirrors({ ...found, shape: member, groups: [found.shape] }, 'Table has an OOXML metroBlob mirror');
	const edit = new GridEditor(session, sheet, grid);
	session.tableChanges.set(shapeId, edit);
	edit.fillGaps();
	change(grid, edit);
	writeGrid(session, sheetId, found, grid);
}

const size = (value: number, what: string): number => {
	if (!Number.isInteger(value) || value < 1 || value > 0x7fff) refuse(`${what} must be a positive integer in master units`);
	return value;
};
export const bodyOf = (cell: PptNode): TextBody | undefined => {
	const box = childOf(cell, OA.ClientTextbox);
	const headers = box?.children ? childrenOf(box, RT.TextHeaderAtom) : [];
	if (!box || headers.length !== 1) return undefined;
	return new TextBody(box, headers[0]!, shapeProp9(cell, () => childOf(cell, OA.ClientData) ?? refuse('Table cell has no client data')));
};
/** The same grid with rows and columns swapped, sharing its cells. */
function swap(grid: TableGrid): void {
	[grid.rows, grid.columns] = [grid.columns, grid.rows];
	[grid.across, grid.down] = [grid.down, grid.across];
	for (const cell of grid.cells) {
		[cell.row, cell.column] = [cell.column, cell.row];
		[cell.rowSpan, cell.columnSpan] = [cell.columnSpan, cell.rowSpan];
	}
}

export class GridEditor {
	readonly steps: TableStep[] = [];
	readonly copies = new Map<number, number>();
	readonly #session: EditSession;
	readonly #sheet: PptNode;
	readonly #grid: TableGrid;
	constructor(session: EditSession, sheet: PptNode, grid: TableGrid) {
		this.#session = session;
		this.#sheet = sheet;
		this.#grid = grid;
	}

	cellAt(row: number, column: number): TableCell {
		const { rows, columns, cells } = this.#grid;
		if (!Number.isInteger(row) || !Number.isInteger(column) || row < 0 || column < 0 || row >= rows.length || column >= columns.length)
			refuse('Table has no such cell');
		return cells.find((cell) => cell.row <= row && row < cell.row + cell.rowSpan && cell.column <= column && column < cell.column + cell.columnSpan)!;
	}
	/** Add the cells that the file leaves out, as PowerPoint does when it opens it. */
	fillGaps(): void {
		const { rows, columns, cells } = this.#grid;
		const taken = new Set(cells.flatMap((cell) => Array.from({ length: cell.rowSpan * cell.columnSpan }, (_, i) => (cell.row + Math.floor(i / cell.columnSpan)) * columns.length + cell.column + (i % cell.columnSpan))));
		for (let i = 0; i < rows.length * columns.length; i++)
			if (!taken.has(i)) cells.push({ shape: newCell(this.#session, this.#sheet, ''), row: Math.floor(i / columns.length), column: i % columns.length, rowSpan: 1, columnSpan: 1, diagonals: [] });
	}
	/** An empty cell with the look of another one. */
	#copy(cell: TableCell): PptNode {
		const shape = cloneNode(cell.shape);
		const document = this.#session.editDocument();
		const id = newShapeId(document, this.#sheet);
		patched(fspOf(shape), (view) => view.setUint32(0, id, true));
		this.copies.set(id, shapeIdOf(cell.shape));
		const client = childOf(shape, OA.ClientData);
		if (client?.children) client.children = client.children.filter((node) => node.type !== RT.InteractiveInfo);
		const body = bodyOf(shape);
		if (body) {
			const [pf, cf] = [body.pf[0]!, body.cf[0]!];
			body.setInteractions([]);
			body.setText('', { removeAnchors: true });
			// The paragraph mark that remains takes the look of the first character.
			body.pf = [{ ...pf, count: 1 }];
			body.cf = [{ ...cf, count: 1 }];
			body.commit();
		}
		retainPictures(document, [shape]);
		return shape;
	}
	#insertLine(at: number, height: number | undefined): void {
		const grid = this.#grid;
		const { rows, columns, cells, across, down } = grid;
		if (!Number.isInteger(at) || at < 0 || at > rows.length) refuse('Table position is out of range');
		if (rows.length >= MAX_LINES) refuse(`A table can have at most ${MAX_LINES} rows and columns`);
		const model = at > 0 ? at - 1 : 0;
		const added: TableCell[] = [];
		for (let column = 0; column < columns.length; ) {
			const cell = this.cellAt(model, column);
			column = cell.column + cell.columnSpan;
			if (cell.row < at && cell.row + cell.rowSpan > at) continue;
			added.push({ shape: this.#copy(cell), row: at, column: cell.column, rowSpan: 1, columnSpan: cell.columnSpan, diagonals: [] });
		}
		for (const cell of cells) {
			if (cell.row >= at) cell.row++;
			else if (cell.row + cell.rowSpan > at) cell.rowSpan++;
		}
		cells.push(...added);
		across.splice(at, 0, [...across[at]!]);
		for (const line of down) line.splice(at, 0, line[model]);
		rows.splice(at, 0, height === undefined ? rows[model]! : size(height, 'Size'));
	}
	#deleteLine(at: number): void {
		const grid = this.#grid;
		const { rows, columns, cells, across, down } = grid;
		if (!Number.isInteger(at) || at < 0 || at >= rows.length) refuse('Table position is out of range');
		if (rows.length === 1) refuse('A table must keep a row and a column; delete the table instead');
		const last = at === rows.length - 1;
		across[at] = columns.map((_, column) => {
			const cell = this.cellAt(at, column);
			return last || cell.row < at ? across[at + 1]![column] : across[at]![column];
		});
		across.splice(at + 1, 1);
		for (const line of down) line.splice(at, 1);
		rows.splice(at, 1);
		grid.cells = cells.filter((cell) => cell.row !== at || cell.rowSpan > 1);
		for (const cell of grid.cells) {
			if (cell.row > at) cell.row--;
			else if (cell.row + cell.rowSpan > at) cell.rowSpan--;
		}
	}
	#swapped(change: () => void): void {
		swap(this.#grid);
		change();
		swap(this.#grid);
	}
	insertRow(at: number, height?: number): void {
		this.#insertLine(at, height);
		this.steps.push({ kind: 'insert', axis: 'row', at });
	}
	insertColumn(at: number, width?: number): void {
		this.#swapped(() => this.#insertLine(at, width));
		this.steps.push({ kind: 'insert', axis: 'column', at });
	}
	deleteRow(at: number): void {
		this.#deleteLine(at);
		this.steps.push({ kind: 'delete', axis: 'row', at });
	}
	deleteColumn(at: number): void {
		this.#swapped(() => this.#deleteLine(at));
		this.steps.push({ kind: 'delete', axis: 'column', at });
	}
	resize(kind: 'rows' | 'columns', at: number, value: number): void {
		const sizes = this.#grid[kind];
		if (!Number.isInteger(at) || at < 0 || at >= sizes.length) refuse('Table position is out of range');
		sizes[at] = size(value, kind === 'rows' ? 'Row height' : 'Column width');
	}
	/** Join the cells between two corners; their texts become paragraphs of the first. */
	merge(from: readonly [number, number], to: readonly [number, number]): void {
		const grid = this.#grid;
		const corners = [this.cellAt(...from), this.cellAt(...to)];
		const row = Math.min(...corners.map((cell) => cell.row));
		const column = Math.min(...corners.map((cell) => cell.column));
		const bottom = Math.max(...corners.map((cell) => cell.row + cell.rowSpan));
		const right = Math.max(...corners.map((cell) => cell.column + cell.columnSpan));
		const joined = grid.cells
			.filter((cell) => cell.row < bottom && cell.row + cell.rowSpan > row && cell.column < right && cell.column + cell.columnSpan > column)
			.sort((a, b) => a.row - b.row || a.column - b.column);
		if (joined.some((cell) => cell.row < row || cell.column < column || cell.row + cell.rowSpan > bottom || cell.column + cell.columnSpan > right))
			refuse('Cells to merge overlap another merged cell');
		const first = joined[0]!;
		if (joined.length === 1) return;
		const texts = joined.slice(1).flatMap((cell) => bodyOf(cell.shape)?.text || []);
		if (texts.length) {
			if (!bodyOf(first.shape)) addTextRecords(first.shape, '');
			const body = bodyOf(first.shape)!;
			body.replace(body.text.length, body.text.length, (body.text ? '\r' : '') + texts.join('\r'));
			body.commit();
		}
		Object.assign(first, { row, column, rowSpan: bottom - row, columnSpan: right - column });
		this.steps.push({ kind: 'merge', row, column, rowSpan: bottom - row, columnSpan: right - column });
		grid.cells = grid.cells.filter((cell) => cell === first || !joined.includes(cell));
		this.#inside(first, (edges, at, index) => {
			edges[at]![index] = undefined;
		});
	}
	#inside(cell: TableCell, visit: (edges: Edge[][], at: number, index: number) => void): void {
		const { across, down } = this.#grid;
		for (let r = cell.row; r < cell.row + cell.rowSpan; r++)
			for (let c = cell.column; c < cell.column + cell.columnSpan; c++) {
				if (r > cell.row) visit(across, r, c);
				if (c > cell.column) visit(down, c, r);
			}
	}
	/** Split a merged cell into the grid squares it covers; the text stays in the first. */
	unmerge(row: number, column: number): void {
		const grid = this.#grid;
		const cell = this.cellAt(row, column);
		const edge = grid.across[cell.row]![cell.column] ?? grid.down[cell.column]![cell.row];
		this.#inside(cell, (edges, at, index) => {
			edges[at]![index] = edge;
		});
		const { rowSpan, columnSpan } = cell;
		if (rowSpan * columnSpan > 1) this.steps.push({ kind: 'unmerge', row: cell.row, column: cell.column, rowSpan, columnSpan });
		cell.rowSpan = cell.columnSpan = 1;
		for (let r = 0; r < rowSpan; r++)
			for (let c = 0; c < columnSpan; c++)
				if (r || c)
					grid.cells.push({ shape: this.#copy(cell), row: cell.row + r, column: cell.column + c, rowSpan: 1, columnSpan: 1, diagonals: [] });
	}
	/** Change or remove the borders on some sides of a cell. */
	setBorder(cell: TableCell, sides: readonly PptTableSide[], change: PptLineChange | null): void {
		const grid = this.#grid;
		for (const side of sides) for (const { edges, at, index } of edgeSquares(grid, cell, side)) {
			if (change === null) {
				edges[at]![index] = undefined;
				continue;
			}
			const line = edges[at]![index];
			const next = line ? cloneNode(line) : newBorder();
			writeLine(next, change);
			edges[at]![index] = next;
		}
	}
}
function edgeSquares(grid: TableGrid, cell: TableCell, side: PptTableSide): Array<{ edges: Edge[][]; at: number; index: number }> {
	const flat = side === 'top' || side === 'bottom';
	if (!flat && side !== 'left' && side !== 'right') refuse('Unknown table border side');
	const at = side === 'top' ? cell.row : side === 'bottom' ? cell.row + cell.rowSpan : side === 'left' ? cell.column : cell.column + cell.columnSpan;
	return Array.from({ length: flat ? cell.columnSpan : cell.rowSpan }, (_, i) => ({
		edges: flat ? grid.across : grid.down,
		at,
		index: (flat ? cell.column : cell.row) + i,
	}));
}
/** Border shape at the start of one side of a cell. */
/** The line on each grid square along one side of a cell. */
export const edgeLines = (grid: TableGrid, cell: TableCell, side: PptTableSide): Array<PptNode | undefined> =>
	edgeSquares(grid, cell, side).map(({ edges, at, index }) => edges[at]![index]);
export const borderOf = (grid: TableGrid, cell: TableCell, side: PptTableSide): PptNode | undefined => {
	const { edges, at, index } = edgeSquares(grid, cell, side)[0]!;
	return edges[at]![index];
};

function member(type: number, props: ReadonlyArray<readonly [number, number]>): PptNode {
	const fsp = new ByteWriter().u32(0).u32(FSP.child | FSP.hasAnchor | FSP.hasType).toBytes();
	const shape = container(OA.SpContainer, [atom(OA.FSP, fsp, type, 2)]);
	setProps(shape, new Map(props));
	return shape;
}
function newCell(session: EditSession, sheet: PptNode, text: string): PptNode {
	const cell = member(RECTANGLE, [
		[PROP.textFlags, 0x60000],
		[PROP.fillFlags, 0x100000],
		[PROP.lineFlags, 0x80000],
	]);
	const id = newShapeId(session.editDocument(), sheet);
	patched(fspOf(cell), (view) => view.setUint32(0, id, true));
	addTextRecords(cell, text);
	return cell;
}
const newBorder = (): PptNode =>
	member(LINE, [
		[PROP.fillFlags, 0x100000],
		[PROP.lineColor, 0x08000001],
		[PROP.lineWidth, 12700],
		[PROP.lineFlags, 0x180018],
	]);

export interface NewTable {
	bounds: Rect;
	rows: number;
	columns: number;
	name: string | undefined;
	texts: ReadonlyArray<readonly string[]>;
}
export function addTable(session: EditSession, sheetId: number, { bounds, rows, columns, name, texts }: NewTable): number {
	for (const count of [rows, columns])
		if (!Number.isInteger(count) || count < 1 || count > MAX_LINES) refuse(`A table needs 1 to ${MAX_LINES} rows and columns`);
	if (!Array.isArray(texts) || texts.length > rows || texts.some((row) => !Array.isArray(row) || row.length > columns))
		refuse('Table texts do not fit its rows and columns');
	const { x, y, width, height } = bounds;
	if (width < columns || height < rows) refuse('Table is too small for its rows and columns');
	const sheet = session.edit(sheetId, 'Slide');
	const document = session.editDocument();
	const id = newShapeId(document, sheet);
	const shape = container(OA.SpContainer, [
		atom(OA.FSPGR, new Uint8Array(16), 0, 1),
		atom(OA.FSP, new ByteWriter().u32(id).u32(FSP.group | FSP.hasAnchor).toBytes(), 0, 2),
	]);
	setTextProp(shape, PROP.name, name ?? `Table ${id & 0x3ff}`);
	const extra = container(OA.TertiaryFOPT, [], 0);
	delete extra.children;
	Object.assign(extra, { version: 3, instance: 1, data: new ByteWriter().u16(PROP.tableFlags).u32(1).toBytes() });
	shape.children!.push(extra);
	const parts = (total: number, count: number): number[] =>
		Array.from({ length: count }, (_, i) => Math.round((total * (i + 1)) / count) - Math.round((total * i) / count));
	const cells: TableCell[] = [];
	for (let row = 0; row < rows; row++)
		for (let column = 0; column < columns; column++) {
			const text = texts[row]?.[column] ?? '';
			if (typeof text !== 'string') refuse('Table texts must be strings');
			checkText(text);
			cells.push({ shape: newCell(session, sheet, text), row, column, rowSpan: 1, columnSpan: 1, diagonals: [] });
		}
	const border = newBorder();
	const unit = container(OA.SpgrContainer, [shape]);
	const patriarch = patriarchOf(sheet);
	patriarch.children!.push(unit);
	writeGrid(session, sheetId, { shape, unit, parent: patriarch, groups: [] }, {
		x,
		y,
		rows: parts(height, rows),
		columns: parts(width, columns),
		cells,
		across: Array.from({ length: rows + 1 }, () => new Array<Edge>(columns).fill(border)),
		down: Array.from({ length: columns + 1 }, () => new Array<Edge>(rows).fill(border)),
	});
	return id;
}
/** Shape identifier of a cell. */
export const cellShapeId = (cell: TableCell): number => shapeIdOf(cell.shape);
