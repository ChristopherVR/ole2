import { describe, expect, it } from 'vitest';
import { parsePpt } from '../src/index.js';
import type { PptTable } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf, type PptNode } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { findShape, fspOf, readAnchor, writeAnchor } from '../src/ppt/edit/shape-tree.js';
import { describeSlide, editing, expectRefusal, reopen } from './ppt-editing-helpers.js';

const BOUNDS = { x: 200, y: 200, width: 3000, height: 900 };
const TEXTS = [
	['A', 'B', 'C'],
	['1', '2', '3'],
	['4', '5', '6'],
];
function deck() {
	const document = editing();
	const slide = document.addSlide();
	const shape = slide.addTable({ rows: 3, columns: 3, bounds: BOUNDS, texts: TEXTS, name: 'T' });
	const saved = (): PptTable => reopen(document).slides.at(-1)!.shapes.find((item) => item.name === 'T')!.table!;
	return { document, slide, shape, table: shape.table!, saved };
}
/** Cell texts by grid square; a merged cell shows in its first one. */
function layout(table: PptTable): string[] {
	return table.cells.map((cell) => `${cell.row},${cell.column}${cell.rowSpan + cell.columnSpan > 2 ? `+${cell.rowSpan}x${cell.columnSpan}` : ''}:${cell.text}`);
}

describe('PPT tables', () => {
	it('creates a table as PowerPoint 97-2003 stores one', () => {
		const { document, shape, saved } = deck();
		const before = describeSlide(editing().slides[1]!);
		expect(shape.bounds).toEqual(BOUNDS);
		expect([saved().rowCount, saved().columnCount, saved().rowHeights, saved().columnWidths]).toEqual([3, 3, [300, 300, 300], [1000, 1000, 1000]]);
		expect(layout(saved())).toEqual(TEXTS.flatMap((row, r) => row.map((text, c) => `${r},${c}:${text}`)));
		expect(saved().cell(1, 1)!.border('left')).toMatchObject({ visible: true, widthPoints: 1 });
		expect(saved().cell(1, 3)).toBeUndefined();
		// 1 group, 9 cells and 8 border lines.
		expect(reopen(document).slides.at(-1)!.shapes).toHaveLength(18);
		expect(document.slides[0]!.shapes[0]!.table).toBeUndefined();
		expect(describeSlide(reopen(document).slides[1]!)).toEqual(before);
	});
	it('edits cell text, formatting and fill through the cell shape', () => {
		const { table, saved } = deck();
		const cell = table.cell(1, 2)!;
		cell.text = 'Grüße Ω';
		cell.texts[0]!.formatCharacters(0, 5, { bold: true });
		cell.shape.setFill({ color: { rgb: 'FFCC00' } });
		const next = saved().cell(1, 2)!;
		expect([next.text, next.texts[0]!.runs[0]!.direct.bold, next.shape.fill.color]).toEqual(['Grüße Ω', true, { rgb: 'FFCC00' }]);
		expect(saved().cell(1, 1)!.text).toBe('2');
	});
	it('inserts rows and columns that look like their neighbours', () => {
		const { table, shape, saved } = deck();
		table.cell(2, 0)!.texts[0]!.formatCharacters(0, 1, { italic: true, fontSizePoints: 30 });
		table.insertRow();
		table.insertRow(0, 400);
		table.insertColumn(1, 500);
		expect([saved().rowHeights, saved().columnWidths]).toEqual([[400, 300, 300, 300, 300], [1000, 500, 1000, 1000]]);
		expect(shape.bounds).toEqual({ ...BOUNDS, width: 3500, height: 1600 });
		expect(layout(saved()).filter((cell) => !cell.endsWith(':'))).toEqual(['1,0:A', '1,2:B', '1,3:C', '2,0:1', '2,2:2', '2,3:3', '3,0:4', '3,2:5', '3,3:6']);
		table.cell(4, 0)!.text = 'new';
		expect(saved().cell(4, 0)!.texts[0]!.runs[0]!.direct).toMatchObject({ italic: true, fontSizePoints: 30 });
	});
	it('deletes rows and columns down to one cell', () => {
		const { document, table, saved } = deck();
		table.deleteRow(1);
		table.deleteColumn(2);
		expect(layout(saved())).toEqual(['0,0:A', '0,1:B', '1,0:4', '1,1:5']);
		table.deleteRow(0);
		table.deleteColumn(0);
		expect(layout(saved())).toEqual(['0,0:5']);
		expectRefusal(document, () => table.deleteRow(0), /must keep a row/);
		expectRefusal(document, () => table.deleteColumn(1), /out of range/);
	});
	it('merges and splits cells and keeps spans through row and column edits', () => {
		const { document, table, saved } = deck();
		table.mergeCells(1, 1, 0, 0);
		expect(layout(saved())).toEqual(['0,0+2x2:A\rB\r1\r2', '0,2:C', '1,2:3', '2,0:4', '2,1:5', '2,2:6']);
		expectRefusal(document, () => table.mergeCells(1, 2, 2, 1), /another merged cell/);
		table.insertRow(1);
		table.insertColumn(1);
		expect(layout(saved())[0]).toBe('0,0+3x3:A\rB\r1\r2');
		table.deleteRow(0);
		table.deleteColumn(2);
		expect(layout(saved())).toEqual(['0,0+2x2:A\rB\r1\r2', '0,2:', '1,2:3', '2,0:4', '2,1:', '2,2:6']);
		expect(saved().cell(1, 1)!.border('bottom')).toMatchObject({ widthPoints: 1 });
		table.unmergeCell(1, 1);
		expect(layout(saved()).slice(0, 5)).toEqual(['0,0:A\rB\r1\r2', '0,1:', '0,2:', '1,0:', '1,1:']);
		expect(saved().cell(1, 1)!.border('left')).toMatchObject({ widthPoints: 1 });
	});
	it('sets and removes borders', () => {
		const { table, saved } = deck();
		table.cell(1, 1)!.setBorder(['bottom', 'right'], { color: { rgb: '00FF00' }, widthPoints: 4 });
		table.cell(0, 0)!.setBorder('top', null);
		expect(saved().cell(2, 1)!.border('top')).toMatchObject({ widthPoints: 4, color: { rgb: '00FF00' } });
		expect(saved().cell(2, 0)!.border('top')).toMatchObject({ widthPoints: 1 });
		expect([saved().cell(0, 0)!.border('top'), saved().cell(0, 1)!.border('top')?.widthPoints]).toEqual([undefined, 1]);
		table.setBorders(null);
		expect(saved().cells.flatMap((cell) => (['top', 'left', 'right', 'bottom'] as const).map((side) => cell.border(side)))).toEqual(new Array(36).fill(undefined));
	});
	it('keeps the grid when a table is moved, resized, duplicated and deleted', () => {
		const { document, slide, shape, table, saved } = deck();
		shape.bounds = { x: 100, y: 1000, width: 6000, height: 1800 };
		expect([table.columnWidths, table.rowHeights]).toEqual([[2000, 2000, 2000], [600, 600, 600]]);
		table.setRowHeight(1, 700);
		expect(shape.bounds).toEqual({ x: 100, y: 1000, width: 6000, height: 1900 });
		const copy = slide.duplicate();
		copy.shapes[0]!.table!.cell(0, 0)!.text = 'copy';
		expect([saved().cell(0, 0)!.text, table.cell(0, 0)!.text]).toEqual(['copy', 'A']);
		shape.delete();
		expect(slide.shapes).toHaveLength(0);
		expect(reopen(document).slides.at(-1)!.shapes[0]!.table!.rowCount).toBe(3);
	});
	it('drops the links of deleted cells', () => {
		const { document, table } = deck();
		const links = () => childOf(new PptPackage(document.serialize()).document, 0x0409)!.children!.length;
		const before = links();
		table.cell(1, 1)!.texts[0]!.setLink(0, 1, { type: 'url', url: 'https://example.com/' });
		expect(links()).toBe(before + 1);
		table.insertRow(2);
		expect(table.cell(2, 1)!.texts[0]!.links).toEqual([]);
		table.deleteRow(1);
		expect(links()).toBe(before);
	});
	it('refuses edits that would break the grid atomically', () => {
		const { document, slide, shape, table } = deck();
		const cell = table.cell(0, 0)!.shape;
		expectRefusal(document, () => cell.delete(), /edit its table/);
		expectRefusal(document, () => (cell.bounds = { ...cell.bounds!, x: 0 }), /edit its table/);
		expectRefusal(document, () => cell.bringToFront(), /edit its table/);
		expectRefusal(document, () => (shape.rotation = 90), /cannot be turned/);
		expectRefusal(document, () => shape.ungroup(), /cannot be ungrouped/);
		expectRefusal(document, () => table.setRowHeight(0, 0), /positive integer/);
		expectRefusal(document, () => table.setBorder(0, 0, 'middle' as never, null), /Unknown table border/);
		expectRefusal(document, () => slide.addTable({ rows: 0, columns: 2, bounds: BOUNDS }), /1 to 75/);
		expectRefusal(document, () => slide.addTable({ rows: 1, columns: 1, bounds: BOUNDS, texts: [['a', 'b']] }), /do not fit/);
	});
});

describe('PPT tables with uneven grids', () => {
	/** The table of `deck` after moving, resizing or dropping some of its shapes. */
	function uneven(change: (cells: PptNode[], lines: PptNode[], move: (shape: PptNode, dx: number, dy: number, dw: number, dh: number) => void, drop: (shape: PptNode) => void) => void) {
		const { document, slide, shape } = deck();
		const pkg = new PptPackage(document.serialize());
		const session = new EditSession(pkg, false);
		const { unit } = findShape(session.edit(slide.persistId, 'Slide'), shape.shapeId);
		const of = (type: number) => unit.children!.slice(1).filter((node) => fspOf(node).instance === type);
		change(of(1), of(20), (node, dx, dy, dw, dh) => {
			const rect = readAnchor(node)!;
			writeAnchor(node, { x: rect.x + dx, y: rect.y + dy, width: rect.width + dw, height: rect.height + dh }, true);
		}, (node) => void unit.children!.splice(unit.children!.indexOf(node), 1));
		const opened = parsePpt(session.commit(pkg.baseline));
		return { opened, table: () => opened.slides.at(-1)!.shapes.find((item) => item.name === 'T')!.table! };
	}
	it('reads missing cells as gaps and fills them with the next edit', () => {
		const { opened, table } = uneven((cells, _lines, _move, drop) => drop(cells[4]!));
		expect([table().rowCount, table().cells.length, table().cell(1, 1)]).toEqual([3, 8, undefined]);
		table().setRowHeight(0, 400);
		expect(layout(table())).toEqual(['0,0:A', '0,1:B', '0,2:C', '1,0:1', '1,1:', '1,2:3', '2,0:4', '2,1:5', '2,2:6']);
		table().cell(1, 1)!.text = 'new';
		expect(layout(reopen(opened).slides.at(-1)!.shapes.find((item) => item.name === 'T')!.table!)[4]).toBe('1,1:new');
	});
	it('cuts back cells that lie behind others', () => {
		const { table } = uneven((cells, _lines, move) => move(cells[4]!, -400, 0, 400, 0));
		expect(table().columnWidths).toEqual([600, 400, 1000, 1000]);
		expect(layout(table()).slice(3, 6)).toEqual(['1,0:1', '1,1+1x2:2', '1,3:3']);
	});
	it('takes border lines between the cells as columns', () => {
		const { table } = uneven((_cells, lines, move) => move(lines[0]!, 200, 0, 0, 0));
		expect([table().columnWidths, layout(table())[1]]).toEqual([[1000, 200, 800, 1000], '0,1+1x2:B']);
		table().deleteColumn(1);
		expect([table().columnWidths, layout(table())[1]]).toEqual([[1000, 800, 1000], '0,1:B']);
	});
	it('reads whole cells that lie on top of each other as PowerPoint does', () => {
		// The front cell hides others; one of them keeps its first square. PowerPoint 16 gives the same tables.
		const hidden = uneven((cells, _lines, move) => move(cells[8]!, -1000, -300, 1000, 300));
		expect(layout(hidden.table())).toEqual(['0,0:A', '0,1:B', '0,2:C', '1,0:1', '1,1+2x2:6', '2,0:4']);
		const behind = uneven((cells, _lines, move) => move(cells[0]!, 0, 0, 1000, 300));
		expect(layout(behind.table())).toEqual(['0,0:A', '0,1:B', '0,2:C', '1,0:1', '1,1:2', '1,2:3', '2,0:4', '2,1:5', '2,2:6']);
		hidden.table().setRowHeight(0, 400);
		expect(layout(reopen(hidden.opened).slides.at(-1)!.shapes.find((item) => item.name === 'T')!.table!)).toHaveLength(6);
	});
	it('refuses overlaps that PowerPoint takes for a group or that follow no known rule', () => {
		const off = uneven((cells, _lines, move) => move(cells[4]!, 200, 100, 0, 0));
		expect(() => off.table()).not.toThrow();
		expect(() => off.table().rowCount).toThrow(/regular grid/);
		// An L is left of the middle cell.
		const corner = uneven((cells, _lines, move) => move(cells[4]!, 0, -300, 1000, 300));
		expect(() => corner.table().rowCount).toThrow(/regular grid/);
	});
});
