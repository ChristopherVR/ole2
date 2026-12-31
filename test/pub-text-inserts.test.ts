import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubShape, type PubTextMeasure } from '../src/index.js';
import { buildInserts } from './fixtures/pub/build-inserts-source.mjs';

interface Shown {
	readonly size?: number | null;
	readonly lines?: readonly number[];
	readonly overflows?: boolean;
	readonly height?: number;
}
const expected = JSON.parse(readFileSync(new URL('./fixtures/pub/inserts.expected.json', import.meta.url), 'utf8')) as Record<string, Shown>;
/** Widths of Arial in 2048 parts of the size, for the space and a to z, its line height and the part below the letters. */
const WIDTHS = [569, 1139, 1139, 1024, 1139, 1139, 569, 1139, 1139, 455, 455, 1024, 455, 1706, 1139, 1139, 1139, 1139, 682, 1024, 569, 1139, 1024, 1479, 1024, 1024, 1024];
const measure: PubTextMeasure = (text, { fontSizePoints = 0 }) => ({
	width: ([...text].reduce((sum, letter) => sum + WIDTHS[letter === ' ' ? 0 : letter.charCodeAt(0) - 96]!, 0) / 2048) * fontSizePoints,
	lineHeight: (2229 / 2048) * fontSizePoints,
	descent: (431 / 2048) * fontSizePoints,
});
const letters: PubTextMeasure = (text) => ({ width: text.length * 5, lineHeight: 10, descent: 2 });
const boxes = (kind: string): PubShape[] => buildInserts(createPub, kind).pages[0]!.shapes.filter((shape) => shape.name?.startsWith(`${kind} `));
/** Ends of the lines that Publisher shows; it counts the mark at the end of the text, too. */
const endsOf = (lengths: readonly number[], length: number): number[] => {
	let end = 0;
	return lengths.map((count) => Math.min(length, (end += count)));
};

describe('text with shapes and guides in it', () => {
	it.each(['lines', 'fitted', 'turned', 'columns'])('breaks where Publisher breaks it: %s', (kind) => {
		const other = boxes(kind).filter((shape) => {
			const said = expected[shape.name!]!;
			const size = shape.measureText(measure);
			const his = endsOf(said.lines!, shape.text!.text.length);
			return his.some((end, i) => end !== size.lines[i]?.end) || size.overflows !== said.overflows || (typeof said.size === 'number' && size.fontSizePoints !== undefined && size.fontSizePoints !== said.size);
		});
		expect(other.map((shape) => shape.name)).toEqual([]);
	});
	it('makes table rows as high as in Publisher', () => {
		for (const shape of boxes('rows')) expect(Math.abs(shape.table!.measureRows(measure)[0]! - expected[shape.name!]!.height!), shape.name).toBeLessThan(0.02);
	});
});

describe('room that a text needs', () => {
	const boxOf = (text: string): PubShape => {
		const shape = createPub().pages[0]!.addTextBox({ x: 0, y: 0, width: 105.76, height: 105.76 }, text);
		shape.text!.formatParagraphs({ spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } });
		return shape;
	};
	const withShape = (text: string, at: number, side?: 'left' | 'right'): PubShape => {
		const document = createPub();
		const page = document.pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 105.76, height: 105.76 }, text);
		shape.text!.formatParagraphs({ spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } });
		const other = page.addShape('rectangle', { x: 0, y: 0, width: 24, height: 36 });
		other.setLine({ visible: false });
		other.wrapDistances = { left: 3, top: 4, right: 3, bottom: 4 };
		shape.text!.insertShape(at, other);
		if (side) other.setInlineAlignment(side);
		return parsePub(document.serialize()).pages[0]!.shapes.find((item) => item.text?.text)!;
	};
	it('holds a shape between the letters', () => {
		const size = withShape('aaa bbb', 3).measureText(letters);
		expect(size.lines.map(({ topPoints, heightPoints }) => [topPoints, heightPoints])).toEqual([[0, 46]]);
	});
	it('has the shape at a side below its line', () => {
		const size = withShape('aaaa bbbb cccc dddd eeee ffff gggg', 1, 'left').measureText(letters);
		expect(size.lines.map(({ end }) => end)).toEqual([21, 35]);
	});
	it('needs the part of the letters below the line', () => {
		const shape = withShape('aaa', 1);
		expect(() => shape.measureText((text) => ({ width: text.length * 5, lineHeight: 10 }))).toThrow(UnsupportedOle2EditError);
		expect(() => shape.measureText((text) => ({ width: text.length * 5, lineHeight: 10, descent: -1 }))).toThrow(/descent/);
	});
	it('is not asked for the descent of plain text', () => {
		expect(boxOf('aaa').measureText((text) => ({ width: text.length * 5, lineHeight: 10 })).heightPoints).toBe(10);
	});
	it('refuses a shape at the side that is wider than the lines', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 60, height: 200 }, 'aaaa bbbb cccc dddd eeee');
		const wide = page.addShape('rectangle', { x: 0, y: 0, width: 90, height: 20 });
		shape.text!.insertShape(22, wide);
		wide.setInlineAlignment('left');
		expect(() => shape.measureText(letters)).toThrow(/wider than the lines/);
	});
	it('refuses the best size of text in columns with a guide in it', () => {
		const shape = boxOf('aaaa bbbb cccc');
		shape.setColumns(2, 4);
		shape.text!.insertField(4, { kind: 'phonetic', guide: { text: 'a', base: 'b', raisePoints: 6, fontName: 'Arial', fontSizePoints: 5 } });
		shape.textFit = 'shrink';
		expect(shape.measureText(measure).lines.length).toBeGreaterThan(0);
		shape.textFit = 'bestFit';
		expect(() => shape.measureText(measure)).toThrow(/phonetic guides/);
	});
	it('keeps the size when no size makes room for the shape', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 200, height: 40 }, 'aaaa bbbb');
		shape.text!.format({ fontName: 'Arial', fontSizePoints: 12 });
		shape.text!.insertShape(4, page.addShape('rectangle', { x: 0, y: 0, width: 20, height: 90 }));
		shape.textFit = 'bestFit';
		expect(shape.measureText(measure)).toMatchObject({ fontSizePoints: 12, overflows: true });
	});
});
