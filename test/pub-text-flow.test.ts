import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape, type PubTextMeasure } from '../src/index.js';
import { buildFlow } from './fixtures/pub/build-flow-source.mjs';

const expected = JSON.parse(readFileSync(new URL('./fixtures/pub/flow.expected.json', import.meta.url), 'utf8')) as { readonly lines: readonly (readonly string[])[]; readonly rows: Readonly<Record<string, number>> };
/** Widths of Arial in 2048 parts of the size, for the space and a to z, and its line height. */
const WIDTHS = [569, 1139, 1139, 1024, 1139, 1139, 569, 1139, 1139, 455, 455, 1024, 455, 1706, 1139, 1139, 1139, 1139, 682, 1024, 569, 1139, 1024, 1479, 1024, 1024, 1024];
const measure: PubTextMeasure = (text, { fontSizePoints = 0 }) => ({
	width: ([...text].reduce((sum, letter) => sum + WIDTHS[letter === ' ' ? 0 : letter.charCodeAt(0) - 96]!, 0) / 2048) * fontSizePoints,
	lineHeight: (2229 / 2048) * fontSizePoints,
});
const letters: PubTextMeasure = (text) => ({ width: text.length * 5, lineHeight: 10 });
/** Shape with a text, also one in a group. */
const textOf = (shapes: readonly PubShape[]): PubShape | undefined => shapes.flatMap((shape) => [shape, ...shape.children]).find((shape) => shape.text?.text);
/** Lines that a reader sees in all frames of a text. */
function linesOf(document: PubDocument, first: PubShape): string[] {
	const text = first.text!.text;
	const all = document.pages.flatMap((page) => page.shapes.flatMap((shape) => [shape, ...shape.children]));
	return first.linkedShapeIds
		.map((id) => all.find((shape) => shape.id === id)!)
		.flatMap((shape) => shape.measureText(measure).lines)
		.map(({ start, end }) => text.slice(start, end).trim());
}

describe('lines of text', () => {
	const document = buildFlow(createPub);
	document.pages.forEach((page, index) => {
		const shape = textOf(page.shapes);
		if (!shape) return;
		it(`are those of Publisher: ${shape.name}`, () => expect(linesOf(document, shape)).toEqual(expected.lines[index]));
	});
	it('are the same after saving', () => {
		const again = parsePub(document.serialize());
		again.pages.forEach((page, index) => {
			const shape = textOf(page.shapes);
			if (shape) expect(linesOf(again, shape)).toEqual(expected.lines[index]);
		});
	});
	it('make a divided cell as high as in Publisher', () => {
		for (const [name, height] of Object.entries(expected.rows)) {
			const shape = document.pages.flatMap((page) => page.shapes).find((item) => item.name === name)!;
			expect(Math.abs(shape.table!.measureRows(measure)[0]! - height), name).toBeLessThan(0.02);
		}
	});
	it('are given with their column and place', () => {
		const shape = createPub().pages[0]!.addTextBox({ x: 0, y: 0, width: 101.5, height: 25.76 }, 'aaa bbb ccc ddd');
		shape.setMargins({ left: 0, right: 0 });
		shape.setColumns(2, 20);
		shape.text!.formatParagraphs({ spaceBeforePoints: 0, spaceAfterPoints: 0, lineSpacing: { lines: 1 } });
		const size = shape.measureText(letters);
		expect(size.lines).toEqual([
			{ start: 0, end: 4, column: 0, topPoints: 0, heightPoints: 10 },
			{ start: 4, end: 8, column: 0, topPoints: 10, heightPoints: 10 },
			{ start: 8, end: 12, column: 1, topPoints: 0, heightPoints: 10 },
			{ start: 12, end: 15, column: 1, topPoints: 10, heightPoints: 10 },
		]);
		expect(size.columns).toEqual([{ heightPoints: 20, lineCount: 2 }, { heightPoints: 20, lineCount: 2 }]);
		expect([size.heightPoints, size.lineCount, size.overflows]).toEqual([20, 4, false]);
	});
});

describe('text settings of a frame', () => {
	it('can be columns and a direction', () => {
		const document = createPub();
		const shape = document.pages[0]!.addTextBox({ x: 0, y: 0, width: 200, height: 90 }, 'a');
		expect(shape.verticalText).toBe(false);
		shape.setColumns(3, 6);
		shape.verticalText = true;
		const again = parsePub(document.serialize()).pages[0]!.shapes[0]!;
		expect([again.columns, again.verticalText]).toEqual([{ count: 3, spacingPoints: 6 }, true]);
		again.verticalText = false;
		again.setColumns(1);
		expect([again.columns.count, again.verticalText]).toEqual([1, false]);
		expect(() => again.setColumns(64)).toThrow(UnsupportedOle2EditError);
		expect(() => again.setColumns(0)).toThrow(UnsupportedOle2EditError);
	});
	it('refuses an outline that is not known', () => {
		const page = createPub().pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 200, height: 90 }, 'a');
		const star = page.addShape('balloon', { x: 20, y: 20, width: 40, height: 40 });
		star.wrap = 'tight';
		expect(() => shape.measureText(letters)).toThrow(/outline/);
		star.frame = { x: 20, y: 200, width: 40, height: 40 };
		expect(shape.measureText(letters).lineCount).toBe(1);
		star.frame = { x: 20, y: 20, width: 40, height: 40 };
		star.wrap = 'square';
		expect(shape.measureText(letters).lineCount).toBe(1);
	});
	it('refuses text around the letters of WordArt', () => {
		const page = createPub().pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 200, height: 90 }, 'a');
		page.addWordArt({ text: 'Big', x: 20, y: 20, width: 60, height: 40 }).wrap = 'tight';
		expect(() => shape.measureText(letters)).toThrow(/outline/);
	});
	it('ends for text that no line can take', () => {
		const page = createPub().pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 6, height: 30 }, 'abc def');
		page.addShape('rectangle', { x: 0, y: 0, width: 60, height: 400 });
		expect(shape.measureText(letters).overflows).toBe(true);
	});
});
