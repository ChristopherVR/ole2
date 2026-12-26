import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';
import { getProp, PROP } from '../src/ppt/edit/shape-props.js';
import { objectType, PO } from '../src/pub/contents.js';
import { decorations } from '../src/pub/edit-shapes.js';
import { fieldOf } from '../src/pub/fields.js';
import { PubSession } from '../src/pub/session.js';

const load = (name: string): PubDocument => parsePub(new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url))));
const named = (document: PubDocument, name: string): PubShape => {
	const find = (shapes: readonly PubShape[]): PubShape | undefined => shapes.map((shape) => (shape.name === name ? shape : find(shape.children))).find(Boolean);
	return find(document.pages[0]!.shapes)!;
};
const look = (shape: PubShape): unknown => ({
	frame: Object.values(shape.frame).map((side) => Math.round(side * 10) / 10),
	turn: [shape.rotationDegrees, shape.flipHorizontal, shape.flipVertical],
	cells: shape.table?.cells
		.map((cell) => [cell.row, cell.column, cell.rowSpan, cell.columnSpan, cell.text.text, cell.diagonal, cell.secondText?.text, cell.fillColor?.rgb])
		.sort((a, b) => Number(a[0]) - Number(b[0]) || Number(a[1]) - Number(b[1])),
});

describe('tables Publisher changed', () => {
	const document = load('tables.pub');
	const table = (name: string) => named(document, name).table!;
	table('joined').mergeCells({ row: 0, column: 0, rowSpan: 1, columnSpan: 2 });
	table('divided').cell(0, 0).unmerge();
	named(document, 'turned').rotationDegrees = 30;
	table('turned').insertRow(3);
	named(document, 'flipped').flipHorizontal = true;
	document.pages[0]!.group([named(document, 'member'), named(document, 'member-box')]).rotationDegrees = 90;
	const group = document.pages[0]!.group([named(document, 'stretched'), named(document, 'stretched-box')]);
	group.setFrame({ width: 208, height: 180 });
	group.ungroup();
	named(document, 'links').text!.addLink({ start: 7, end: 12 }, { url: 'http://d.example/' });
	const ours = parsePub(document.serialize());
	const expected = load('tables-changed.pub');

	it.each(['joined', 'turned', 'flipped', 'member', 'member-box', 'stretched', 'stretched-box'])('are changed the same way here: %s', (name) => {
		expect(look(named(ours, name))).toEqual(look(named(expected, name)));
	});
	it('are changed the same way here: divided', () => {
		// Publisher also made the row higher for the longer text.
		const { frame: _frame, ...rest } = look(named(ours, 'divided')) as { frame: unknown };
		expect(look(named(expected, 'divided'))).toMatchObject(rest);
	});
	it('keep their links apart', () => {
		expect(named(ours, 'links').text!.links).toEqual(named(expected, 'links').text!.links);
		expect(() => named(ours, 'links').text!.addLink({ start: 10, end: 15 }, { url: 'http://e.example/' })).toThrow(UnsupportedOle2EditError);
	});
	it('take in whole paragraphs, and the fields between them as plain text', () => {
		const made = createPub();
		const text = made.pages[0]!.addTextBox({ x: 20, y: 20, width: 200, height: 100 }, 'page \rnext line').text!;
		text.insertField(5, { kind: 'pageNumber' });
		expect(() => text.addLink({ start: 6, end: 7 }, { url: 'http://a.example/' })).toThrow(/needs text/);
		text.addLink({ start: 2, end: 11 }, { url: 'http://a.example/' });
		const saved = parsePub(made.serialize()).pages[0]!.shapes[0]!.text!;
		expect([saved.text, saved.fields, saved.links]).toEqual(['page #\rnext line', [], [{ start: 2, end: 11, text: 'ge #\rnext', url: 'http://a.example/' }]]);
	});
});

describe('copied tables', () => {
	it('stay listed as tables, without which Publisher does not open the file', () => {
		const document = createPub();
		document.pages[0]!.addTable({ x: 50, y: 50, width: 200, height: 60, rows: 2, columns: 2 });
		document.pages[0]!.duplicate();
		const session = new PubSession(document.serialize());
		const index = [...session.contents.objects.values()].find((object) => objectType(object) === PO.storyIndex)!;
		const items = fieldOf(index.fields, 2)!.fields!;
		expect(items.map((item) => item.fields!.map((field) => field.id))).toEqual([[1, 3, 7, 8, 9], [1, 3, 7, 8, 9]]);
	});
});

describe('tables in groups', () => {
	const make = (): { document: PubDocument; table: PubShape; box: PubShape } => {
		const document = createPub();
		const [page] = document.pages;
		const table = page!.addTable({ x: 50, y: 50, width: 200, height: 60, rows: 2, columns: 2, texts: [['a', 'b'], ['c', 'd']] });
		return { document, table, box: page!.addShape('ellipse', { x: 300, y: 60, width: 40, height: 40 }) };
	};
	it('keep their contents when the page is copied and the group deleted', () => {
		const { document, table, box } = make();
		table.table!.cell(0, 0).fillColor = { rgb: 'FF0000' };
		const [page] = document.pages;
		const group = page!.group([table, box]);
		const copy = page!.duplicate();
		group.delete();
		const after = parsePub(document.serialize());
		expect(after.pages[0]!.shapes).toHaveLength(0);
		const [again] = after.pages.find((item) => item.id === copy.id)!.shapes;
		expect(again!.children[0]!.table!.cell(0, 0).fillColor).toMatchObject({ rgb: 'FF0000' });
		expect(again!.children[0]!.table!.cells.map((cell) => cell.text.text)).toEqual(['a', 'b', 'c', 'd']);
	});
	it('stay stretched with their group when they grow', () => {
		const { document, table, box } = make();
		const group = document.pages[0]!.group([table, box]);
		group.setFrame({ width: 580, height: 120 });
		table.table!.insertRow(2);
		table.table!.setColumnWidth(0, 150);
		expect(table.frame).toMatchObject({ x: 50, y: 50, width: 500, height: 180 });
		expect(box.frame).toMatchObject({ x: 550, width: 80, height: 80 });
	});
});

describe('groups inside groups', () => {
	it('are made from shapes of a group without moving anything', () => {
		const document = createPub();
		const [page] = document.pages;
		const shapes = [0, 1, 2, 3].map((i) => page!.addShape('rectangle', { x: 50 + i * 90, y: 50 + i * 20, width: 60, height: 40 }));
		const group = page!.group(shapes);
		group.rotationDegrees = 40;
		group.setFrame({ width: 500 });
		const before = shapes.map((shape) => shape.frame);
		const inner = page!.group(group.children.slice(1, 3));
		const after = parsePub(document.serialize());
		const [outer] = after.pages[0]!.shapes;
		expect(outer!.children.map((shape) => [shape.type, shape.id === inner.id])).toEqual([['shape', false], ['group', true], ['shape', false]]);
		const flat = outer!.children.flatMap((shape) => (shape.children.length ? shape.children : [shape]));
		flat.forEach((shape, i) => Object.entries(shape.frame).forEach(([key, value]) => expect(value).toBeCloseTo(before[i]![key as 'x'], 1)));
		expect(() => page!.group([shapes[0]!, inner.children[0]!])).toThrow(UnsupportedOle2EditError);
		expect(() => page!.group(inner.children)).toThrow(UnsupportedOle2EditError);
	});
});

describe('borders and fills written here', () => {
	it('have no outline of their own', () => {
		const document = createPub();
		const { table } = document.pages[0]!.addTable({ x: 50, y: 50, width: 200, height: 60, rows: 2, columns: 2 });
		table!.cell(0, 0).fillColor = { rgb: 'FF0000' };
		table!.cell(0, 0).setBorder('bottom', { widthPoints: 3, color: { rgb: '0000FF' } });
		const { list } = decorations(new PubSession(document.serialize()));
		expect(list.map((shape) => getProp(shape, PROP.lineFlags))).toEqual([0x80000, 0x80000]);
	});
});

describe('patterns, gradients and pictures in cells', () => {
	it('are written, read and removed', () => {
		const doc = createPub();
		const { table } = doc.pages[0]!.addTable({ x: 20, y: 20, width: 200, height: 80, rows: 2, columns: 2 });
		table!.cell(0, 0).setFill({ pattern: 'smallGrid', color: { rgb: 'FF0000' }, backColor: { rgb: 'FFFF00' } });
		table!.cell(1, 1).setFill({ color: { rgb: '00FF00' } });
		const saved = parsePub(doc.serialize());
		const again = saved.pages[0]!.shapes[0]!.table!;
		expect(again.cell(0, 0).fill).toMatchObject({ type: 'pattern', pattern: 'smallGrid', color: { rgb: 'FF0000' }, backColor: { rgb: 'FFFF00' } });
		expect(again.cell(1, 1).fillColor).toEqual({ rgb: '00FF00' });
		expect(again.cell(0, 1).fill).toBeUndefined();
		again.cell(0, 0).setFill(null);
		expect(parsePub(saved.serialize()).pages[0]!.shapes[0]!.table!.cell(0, 0).fillColor).toBeUndefined();
	});
});

describe('rows and columns put into a table', () => {
	// Publisher 16 gives the new line the fills of the line before it and carries the outer borders on.
	it('look like the line before them', () => {
		const document = createPub();
		const table = document.pages[0]!.addTable({ x: 50, y: 50, width: 200, height: 60, rows: 2, columns: 2 }).table!;
		table.cell(0, 0).fillColor = { rgb: 'FF0000' };
		table.cell(1, 1).fillColor = { rgb: '00FF00' };
		table.cell(0, 0).setBorder('left', { widthPoints: 3, color: { rgb: '0000FF' } });
		table.cell(0, 1).setBorder('top', { widthPoints: 2, color: { rgb: '0000FF' } });
		table.insertRow(1);
		table.insertColumn(2);
		const after = parsePub(document.serialize()).pages[0]!.shapes[0]!.table!;
		const rows = [0, 1, 2].map((row) => [0, 1, 2].map((column) => after.cell(row, column).fillColor?.rgb));
		expect(rows).toEqual([['FF0000', undefined, undefined], ['FF0000', undefined, undefined], [undefined, '00FF00', '00FF00']]);
		expect([after.cell(1, 0).border('left')?.widthPoints, after.cell(2, 0).border('left')?.widthPoints]).toEqual([3, undefined]);
		expect([after.cell(0, 2).border('top')?.widthPoints, after.cell(1, 2).border('top')?.widthPoints]).toEqual([2, undefined]);
	});
});
