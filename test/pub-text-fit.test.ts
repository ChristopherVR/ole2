import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape, type PubTextMeasure } from '../src/index.js';
import { PubSession } from '../src/pub/session.js';
import { sizeBefore } from '../src/pub/text-fit.js';
import { buildFit } from './fixtures/pub/build-fit-source.mjs';
import { buildSizes, KINDS } from './fixtures/pub/build-sizes-source.mjs';

const read = (name: string): Buffer => readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url));
interface Shown {
	readonly fit?: number;
	readonly sizes?: readonly number[];
	readonly lines?: number;
	readonly overflows?: boolean;
	readonly rows?: readonly number[];
}
const expected = JSON.parse(read('fitted.expected.json').toString('utf8')) as Record<string, Shown>;
/** Widths of Arial in 2048 parts of the size, for the space and a to z, and its line height. */
const WIDTHS = [569, 1139, 1139, 1024, 1139, 1139, 569, 1139, 1139, 455, 455, 1024, 455, 1706, 1139, 1139, 1139, 1139, 682, 1024, 569, 1139, 1024, 1479, 1024, 1024, 1024];
const ARIAL = 2229 / 2048;
const measure: PubTextMeasure = (text, { fontSizePoints = 0 }) => ({
	width: ([...text].reduce((sum, letter) => sum + WIDTHS[letter === ' ' ? 0 : letter.charCodeAt(0) - 96]!, 0) / 2048) * fontSizePoints,
	lineHeight: ARIAL * fontSizePoints,
});
const FITS = ['none', 'shrink', 'bestFit'] as const;
const shapes = (document: PubDocument): readonly PubShape[] => document.pages[0]!.shapes;
const named = (document: PubDocument, name: string): PubShape => shapes(document).find((shape) => shape.name === name)!;
const before = (document: PubDocument, shape: PubShape): number | undefined => sizeBefore(new PubSession(document.serialize()), shape.text!.storyId);

describe('text that fits its frame', () => {
	it('is read from a file that Publisher saved', () => {
		const document = parsePub(new Uint8Array(read('fitted.pub')));
		for (const shape of shapes(document)) {
			const said = expected[shape.name!]!;
			if (!said.sizes) continue;
			expect([shape.name, shape.textFit, shape.hyphenation]).toEqual([shape.name, FITS[said.fit!], false]);
			expect([...new Set(shape.text!.runs.map((run) => run.effective.fontSizePoints))]).toEqual(said.sizes);
		}
		expect(before(document, named(document, 'shrink-24-8'))).toBe(24);
		expect(before(document, named(document, 'bestFit-24-8'))).toBeUndefined();
	});
	it('gets the size, lines and overflow of Publisher', () => {
		const document = buildFit(createPub);
		let same = 0, fitted = 0;
		for (const shape of shapes(document)) {
			const said = expected[shape.name!]!;
			if (!said.sizes) continue;
			const size = shape.measureText(measure);
			expect([shape.name, size.overflows]).toEqual([shape.name, said.overflows]);
			// Publisher counts only the lines that it shows.
			if (!said.overflows) expect([shape.name, size.lineCount]).toEqual([shape.name, said.lines]);
			if (size.fontSizePoints === undefined) continue;
			fitted++;
			expect(Math.abs(size.fontSizePoints - said.sizes[0]!)).toBeLessThan(0.15);
			if (Math.abs(size.fontSizePoints - said.sizes[0]!) < 0.05) same++;
		}
		expect([fitted, same]).toEqual([16, 16]);
	});
	it.each(KINDS)('gets the size of Publisher in boxes with %s', (kind) => {
		const sizes = JSON.parse(read('sizes.expected.json').toString('utf8')) as Record<string, number>;
		const boxes = shapes(buildSizes(createPub, kind));
		const other = boxes.filter((shape) => shape.measureText(measure).fontSizePoints !== sizes[shape.name!]).map((shape) => shape.name);
		// Where several sizes fill the frame, Publisher can stop at another one.
		expect([boxes.length, other]).toEqual([16, { breaks: [], wrapped: ['wrapped 1'], columns: ['columns 7', 'columns 11'] }[kind]]);
	});
	it('keeps the size of text that no size fits', () => {
		const shape = createPub().pages[0]!.addTextBox({ x: 0, y: 0, width: 200, height: 20 }, Array(40).fill('a').join('\r'));
		shape.text!.format({ fontSizePoints: 24 });
		shape.textFit = 'bestFit';
		expect(shape.measureText(measure).fontSizePoints).toBe(24);
		shape.textFit = 'shrink';
		expect(shape.measureText(measure).fontSizePoints).toBe(9.6);
	});
	it('stores the shown size with the one before', () => {
		const document = buildFit(createPub);
		const shape = named(document, 'mixed');
		const size = shape.fitText(measure);
		expect(shape.text!.runs.map((run) => run.effective.fontSizePoints)).toEqual([size.fontSizePoints, 24, size.fontSizePoints]);
		expect(before(document, shape)).toBe(16);
		expect(shape.fitText(measure)).toEqual(size);
		shape.setFrame({ height: 200 });
		expect(shape.fitText(measure).fontSizePoints).toBe(16);
		expect(before(document, shape)).toBeUndefined();
	});
	it('starts again from a size that is set', () => {
		const document = parsePub(new Uint8Array(read('fitted.pub')));
		const shape = named(document, 'mixed');
		shape.text!.format({ fontSizePoints: 20 }, { start: 0, end: 1 });
		expect(before(document, shape)).toBeUndefined();
		expect(shape.text!.runs.map((run) => run.effective.fontSizePoints)).toEqual([20, 16, 24, 16]);
	});
	it('keeps its settings on a copied page', () => {
		const document = buildFit(createPub);
		const copy = document.pages[0]!.duplicate();
		const shape = copy.shapes.find((item) => item.name === 'mixed')!;
		expect([shape.textFit, shape.hyphenation]).toEqual(['shrink', false]);
		shape.textFit = 'none';
		shape.hyphenation = true;
		expect([shape.textFit, shape.hyphenation, named(document, 'mixed').textFit]).toEqual(['none', true, 'shrink']);
	});
	it('divides words where the caller says', () => {
		const page = createPub().pages[0]!;
		const shape = page.addTextBox({ x: 0, y: 0, width: 65.76, height: 60 }, 'lorem consectetur');
		shape.text!.format({ fontSizePoints: 10 });
		const letters: PubTextMeasure = (text) => ({ width: text.length * 5, lineHeight: 12 });
		const hyphenate = (word: string): number[] => (word === 'consectetur' ? [3, 6, 8] : []);
		expect(shape.measureText(letters, { hyphenate }).lineCount).toBe(2);
		shape.setFrame({ width: 45.76 });
		expect(shape.measureText(letters).lineCount).toBe(3);
		expect(shape.measureText(letters, { hyphenate }).lineCount).toBe(3);
		shape.hyphenation = false;
		shape.setFrame({ width: 65.76 });
		expect(shape.measureText(letters, { hyphenate }).lineCount).toBe(2);
	});
	it('refuses what it cannot measure', () => {
		const page = createPub().pages[0]!;
		const [first, second] = [page.addTextBox({ x: 0, y: 0, width: 90, height: 40 }, 'a'), page.addTextBox({ x: 0, y: 60, width: 90, height: 40 })];
		first.linkTo(second);
		expect(() => (first.textFit = 'shrink')).toThrow(UnsupportedOle2EditError);
		first.unlink();
		expect(() => (first.textFit = 'grow' as never)).toThrow(UnsupportedOle2EditError);
		expect(() => first.measureText(() => ({ width: Number.NaN, lineHeight: 1 }))).toThrow(UnsupportedOle2EditError);
		expect(() => page.addLine({ x: 0, y: 0 }, { x: 9, y: 9 }).measureText(measure)).toThrow(/no text/);
	});
});

describe('table rows', () => {
	it('grow with their text as in Publisher', () => {
		const document = buildFit(createPub);
		for (const name of ['rows', 'merged']) {
			const rows = named(document, name).table!.measureRows(measure);
			expect(rows).toHaveLength(2);
			rows.forEach((height, row) => expect(Math.abs(height - expected[name]!.rows![row]!)).toBeLessThan(0.02));
		}
	});
});
