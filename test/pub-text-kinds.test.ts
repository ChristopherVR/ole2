import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, PubFormatError, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';
import { readAnchors, writeAnchors } from '../src/pub/inline-anchors.js';
import { PubSession } from '../src/pub/session.js';
import { withChunk } from '../src/pub/quill.js';

const bytes = new Uint8Array(readFileSync(new URL('./fixtures/pub/text-kinds.pub', import.meta.url)));
const open = (): PubDocument => parsePub(bytes);
const read = (document: PubDocument): PubDocument => parsePub(document.serialize());
const named = (document: PubDocument, name: string, page = 0): PubShape => document.pages[page]!.shapes.find((shape) => shape.name === name)!;
/** Name, position and side of the shapes in a text; every one must have its character. */
function inText(shape: PubShape): string[] {
	const text = shape.text?.text;
	return shape.inlineShapes.map((item) => {
		const { position, alignment } = item.inline!;
		if (text !== undefined) expect(text[position]).toBe('\ufffc');
		return `${item.name} ${position} ${alignment}`;
	});
}

describe('shapes that stand in a text', () => {
	it('are read from what Publisher wrote', () => {
		const document = open();
		expect(inText(named(document, 'one'))).toEqual(['single 3 inline']);
		expect(inText(named(document, 'two'))).toEqual(['right 3 right', 'left 7 left']);
		expect(inText(named(document, 'table'))).toEqual(['cell 4 inline']);
		expect(named(document, 'two').inlineShapes[1]!.text!.text).toBe('inner');
		expect(named(document, 'one').inlineShapes[0]!.frame).toMatchObject({ width: 30, height: 20 });
		expect(document.pages[0]!.shapes.some((shape) => shape.name === 'single')).toBe(false);
		expect(named(document, 'one').inline).toBeUndefined();
	});
	it('move with the text around them', () => {
		const document = open();
		named(document, 'two').text!.replaceText({ start: 0, end: 0 }, 'xx');
		named(document, 'one').text!.text = `z ${named(document, 'one').text!.text} z`;
		const saved = read(document);
		expect(inText(named(saved, 'two'))).toEqual(['right 5 right', 'left 9 left']);
		expect(inText(named(saved, 'one'))).toEqual(['single 5 inline']);
	});
	it('go with their character, and the character with them', () => {
		const document = open();
		const { text } = named(document, 'two');
		text!.replaceText({ start: 3, end: 4 }, '');
		expect(inText(named(document, 'two'))).toEqual(['left 6 left']);
		named(document, 'two').inlineShapes[0]!.delete();
		named(document, 'one').delete();
		const saved = read(document);
		expect(named(saved, 'two').text!.text).toBe('aa bbb cc');
		expect(inText(named(saved, 'two'))).toEqual([]);
		// Nothing of the deleted shapes stays in the file.
		const session = new PubSession(saved.serialize());
		expect([...session.shapes.keys()]).toHaveLength(saved.pages[0]!.shapes.length + 1);
	});
	it('are copied with a page', () => {
		const document = open();
		document.pages[0]!.duplicate();
		named(document, 'two').text!.text = 'gone';
		const saved = read(document);
		expect(inText(named(saved, 'two', 1))).toEqual(['right 3 right', 'left 7 left']);
		expect(inText(named(saved, 'table', 1))).toEqual(['cell 4 inline']);
		expect(inText(named(saved, 'two'))).toEqual([]);
		expect(named(saved, 'two', 1).inlineShapes[1]!.text!.text).toBe('inner');
		saved.pages[1]!.delete();
		expect(inText(named(read(saved), 'one'))).toEqual(['single 3 inline']);
	});
	it('stay in their cell when a table changes', () => {
		const document = open();
		const { table } = named(document, 'table');
		table!.insertRow(0);
		table!.insertColumn(0);
		const cell = (): string => named(document, 'table').table!.cell(1, 2).text.text;
		expect(cell()).toBe('aa \ufffcbbb');
		expect(inText(named(read(document), 'table'))).toEqual(['cell 8 inline']);
		named(document, 'table').table!.deleteColumn(2);
		expect(named(read(document), 'table').inlineShapes).toEqual([]);
	});
	it('come from the page and go back to it', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const box = page.addTextBox({ x: 50, y: 60, width: 200, height: 100 }, 'aa bbb cc');
		const round = page.addShape('ellipse', { x: 300, y: 50, width: 40, height: 20 });
		const small = page.addTextBox({ x: 300, y: 90, width: 50, height: 20 }, 'small');
		round.name = 'round';
		small.name = 'small';
		round.rotationDegrees = 30;
		box.text!.insertShape(3, round);
		box.text!.insertShape(0, small);
		small.setInlineAlignment('right');
		const saved = read(document);
		const [only] = saved.pages[0]!.shapes;
		expect(saved.pages[0]!.shapes).toHaveLength(1);
		expect(inText(only!)).toEqual(['round 4 inline', 'small 0 right']);
		only!.inlineShapes[0]!.moveOutOfText({ x: 10, y: 20 });
		only!.inlineShapes[0]!.moveOutOfText();
		const back = read(saved).pages[0]!.shapes;
		expect(back.map((shape) => shape.name ?? shape.text?.text)).toEqual(['aa bbb cc', 'round', 'small']);
		expect(back[1]).toMatchObject({ rotationDegrees: 30, inline: undefined });
		expect(back[1]!.frame).toMatchObject({ x: 10, y: 20, width: 40, height: 20 });
		expect(back[2]!.frame).toMatchObject({ x: 50, y: 60, width: 50, height: 20 });
	});
	it('can be a table, which takes the room of a rectangle without a line', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const words = 'aa bbb cc dd eee ff gg hhh ii';
		const boxes = [0, 1].map((at) => page.addTextBox({ x: 50 + 220 * at, y: 60, width: 200, height: 300 }, words));
		const table = page.addTable({ x: 60, y: 400, width: 90, height: 60, rows: 2, columns: 2 });
		table.table!.cell(1, 1).text.text = 'cell';
		const { frame } = table;
		const plain = page.addShape('rectangle', { ...frame });
		plain.setLine({ visible: false });
		boxes[0]!.text!.insertShape(3, table);
		boxes[1]!.text!.insertShape(3, plain);
		const saved = read(document);
		const [first, second] = saved.pages[0]!.shapes;
		expect(saved.pages[0]!.shapes).toHaveLength(2);
		const [held] = first!.inlineShapes;
		expect(held).toMatchObject({ type: 'table', frame: { x: 2.88, y: 2.88, width: frame.width, height: frame.height }, inline: { position: 3, alignment: 'inline' } });
		expect(held!.table!.cell(1, 1).text.text).toBe('cell');
		const measure = (text: string) => ({ width: 5 * text.length, lineHeight: 12, ascent: 9, descent: 3 });
		expect(first!.measureText(measure).heightPoints).toBe(second!.measureText(measure).heightPoints);
		held!.moveOutOfText({ x: 10, y: 20 });
		const back = read(saved).pages[0]!.shapes.find(({ type }) => type === 'table')!;
		expect(back).toMatchObject({ inline: undefined, frame: { x: 10, y: 20, width: frame.width, height: frame.height } });
		expect(back.table!.cell(1, 1).text.text).toBe('cell');
		document.pages[0]!.shapes[0]!.text!.text = 'gone';
		expect(read(document).pages[0]!.shapes.map(({ type, inlineShapes }) => [type, inlineShapes.length])).toEqual([['textBox', 0], ['textBox', 1]]);
	});
	it('can hold shapes in their own texts, as in Publisher', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const outer = page.addTextBox({ x: 50, y: 60, width: 300, height: 300 }, 'outer text');
		const table = page.addTable({ x: 60, y: 400, width: 120, height: 60, rows: 1, columns: 2 });
		const [early, late] = [0, 1].map((at) => page.addShape('ellipse', { x: 300, y: 400 + 30 * at, width: 20, height: 15 }));
		table.table!.cell(0, 0).text.insertShape(0, early!);
		outer.text!.insertShape(6, table);
		expect(() => page.shapes[0]!.inlineShapes[0]!.table!.cell(0, 1).text.insertShape(0, page.shapes[0]!)).toThrow(/holds itself/u);
		outer.inlineShapes[0]!.table!.cell(0, 1).text.insertShape(0, late!);
		const saved = read(document);
		const [box, ...others] = saved.pages[0]!.shapes;
		expect(others).toEqual([]);
		expect(box!.inlineShapes.map(({ type, inline }) => [type, inline!.position])).toEqual([['table', 6], ['shape', 0], ['shape', 2]]);
		// Out of all texts at once, to the corner of the outermost one.
		box!.inlineShapes[2]!.moveOutOfText();
		const back = read(saved).pages[0]!;
		expect(back.shapes).toHaveLength(2);
		expect(back.shapes[1]!.frame).toMatchObject({ x: 50, y: 60, width: 20, height: 15 });
		expect(back.shapes[0]!.inlineShapes).toHaveLength(2);
	});
	it('refuses what a text cannot hold', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const frame = { x: 0, y: 0, width: 50, height: 50 };
		const box = page.addTextBox(frame, 'text');
		const inner = page.addTextBox(frame, 'inner');
		const group = page.group([page.addShape('ellipse', frame), page.addShape('ellipse', frame)]);
		const table = page.addTable({ ...frame, rows: 1, columns: 1 });
		const shape = page.addShape('ellipse', frame);
		expect(() => box.text!.insertShape(0, box)).toThrow(UnsupportedOle2EditError);
		expect(() => box.text!.insertShape(0, group)).toThrow(/group/u);
		expect(() => table.table!.cell(0, 0).text.insertShape(0, table)).toThrow(UnsupportedOle2EditError);
		expect(() => box.text!.insertShape(5, shape)).toThrow(UnsupportedOle2EditError);
		expect(() => shape.setInlineAlignment('left')).toThrow(UnsupportedOle2EditError);
		expect(() => shape.moveOutOfText()).toThrow(UnsupportedOle2EditError);
		box.text!.insertShape(0, inner);
		expect(() => inner.text!.insertShape(0, box)).toThrow(/holds itself/u);
		expect(() => box.text!.insertShape(0, inner)).toThrow(UnsupportedOle2EditError);
		expect(() => box.measureText(() => ({ width: 5, lineHeight: 12 }))).toThrow(/descent/u);
	});
	it('reports a damaged list', () => {
		const session = new PubSession(bytes);
		const { quill } = session;
		const story = quill.stories.findIndex((_, i) => readAnchors(quill, i).length === 2);
		const chunk = quill.chunks.find((item) => item.name === 'EOBJ' && item.index === story)!;
		expect(readAnchors(writeAnchors(quill, story, readAnchors(quill, story)), story)).toEqual(readAnchors(quill, story));
		expect(writeAnchors(quill, story, readAnchors(quill, story)).chunks.find((item) => item.name === 'EOBJ' && item.index === story)!.data).toEqual(chunk.data);
		for (let at = 0; at < chunk.data.length; at++)
			for (const value of [0, 1, 0x7f, 0xff]) {
				const data = chunk.data.slice();
				data[at] = value;
				try {
					expect(readAnchors(withChunk(quill, 'EOBJ', story, data), story)).toHaveLength(data[0]!);
				} catch (error) {
					expect(error).toBeInstanceOf(PubFormatError);
				}
			}
		for (let length = 0; length < chunk.data.length; length++)
			expect(() => readAnchors(withChunk(quill, 'EOBJ', story, chunk.data.slice(0, length)), story)).toThrow(PubFormatError);
	});
});

describe('texts that are set in a special way', () => {
	it('are read from what Publisher wrote', () => {
		const document = open();
		expect(named(document, 'guides').text!.fields).toEqual([
			{ kind: 'phonetic', start: 3, end: 12, guide: { text: 'xyz', base: 'bbb', alignment: 'default', raisePoints: 10, fontName: 'Arial' } },
			{ kind: 'phonetic', start: 16, end: 25, guide: { text: 'uvw', base: 'ddd', alignment: 'left', raisePoints: 20.5, fontName: 'Arial', fontSizePoints: 8.5 } },
		]);
		expect(named(document, 'digits').text!.fields).toEqual([{ kind: 'horizontalInVertical', start: 3, end: 7 }]);
	});
	it('are written as Publisher does', () => {
		const document = createPub();
		const text = document.pages[0]!.addTextBox({ x: 0, y: 0, width: 300, height: 60 }, 'aa  cc ').text!;
		text.insertField(7, { kind: 'phonetic', guide: { text: 'uvw', base: 'ddd', alignment: 'left', raisePoints: 20.5, fontName: 'Arial', fontSizePoints: 8.5 } });
		text.insertField(3, { kind: 'phonetic', guide: { text: 'xyz', base: 'bbb' } });
		const mine = read(document).pages[0]!.shapes[0]!.text!;
		const theirs = named(open(), 'guides').text!;
		expect(mine.text).toBe(theirs.text);
		expect(mine.fields[1]).toEqual(theirs.fields[1]);
		mine.replaceField(mine.fields[0]!, { kind: 'horizontalInVertical', text: '12' });
		expect(mine.text.slice(0, 10)).toBe(named(open(), 'digits').text!.text);
		mine.removeField(mine.fields[1]!, { keepText: true });
		mine.removeField(mine.fields[0]!);
		expect(mine.text).toBe('aa  cc ddd');
		expect(mine.fields).toEqual([]);
	});
	it('change only as a whole or within a part', () => {
		const { text } = named(open(), 'guides');
		for (const range of [{ start: 3, end: 4 }, { start: 0, end: 5 }, { start: 5, end: 8 }, { start: 11, end: 14 }]) expect(() => text!.replaceText(range, '')).toThrow(UnsupportedOle2EditError);
		text!.replaceText({ start: 4, end: 7 }, 'guide');
		text!.replaceText({ start: 0, end: 3 }, '');
		expect(text!.fields[0]).toMatchObject({ start: 0, end: 11, guide: { text: 'guide', base: 'bbb' } });
		for (const guide of [{ text: '', base: 'b' }, { text: 'a\nb', base: 'b' }, { text: 'a', base: 'b', raisePoints: -1 }, { text: 'a', base: 'b', alignment: 'top' }])
			expect(() => text!.insertField(0, { kind: 'phonetic', guide: guide as never })).toThrow(UnsupportedOle2EditError);
	});
});

describe('links to pages by their place', () => {
	it('are read and written', () => {
		const document = open();
		const places = ['first', 'last', 'next', 'previous'] as const;
		for (const page of places) expect(named(document, page).text!.links).toEqual([{ start: 3, end: 7, text: 'link', page }]);
		expect(named(document, 'mail').text!.links).toEqual([{ start: 3, end: 7, text: 'link', url: 'mailto:a@example.com' }]);
		for (const page of places) named(document, 'one').text!.addLink({ start: 0, end: 2 }, { page });
		expect(named(read(document), 'one').text!.links).toEqual([{ start: 0, end: 2, text: 'aa', page: 'previous' }]);
		expect(() => named(document, 'one').text!.addLink({ start: 0, end: 2 }, { page: 'middle' as never })).toThrow(UnsupportedOle2EditError);
	});
});
