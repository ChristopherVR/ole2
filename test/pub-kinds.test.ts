import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parsePub, readPublisher98, upgradePublisher98, type PubDocument, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
interface Reported {
	id: number;
	type: number;
	x: number;
	y: number;
	width: number;
	height: number;
	text?: string;
	fontName?: string;
	borderArt?: string;
	borderArtWidth?: number;
	progId?: string;
}
/** What Publisher said about the shapes, in their order on the page. */
const reported = JSON.parse(readFileSync(new URL('./fixtures/pub/kinds.expected.json', import.meta.url), 'utf8')) as Reported[];
const TYPES: Readonly<Record<number, string>> = { 1: 'shape', 5: 'shape', 7: 'object', 15: 'wordArt' };
const CONTROLS: Readonly<Record<number, string>> = { 100: 'checkBox', 101: 'button', 102: 'listBox', 103: 'textArea', 104: 'optionButton', 105: 'textBox' };
const shapesOf = (document: PubDocument): readonly PubShape[] => document.pages[0]!.shapes;
const find = (document: PubDocument, look: (shape: PubShape) => unknown): PubShape => shapesOf(document).find(look)!;

/** `slack`: forms the old versions store as pictures can lie a few points off. */
function expectReported(document: PubDocument, slack: number): void {
	const shapes = shapesOf(document);
	expect(shapes).toHaveLength(reported.length);
	shapes.forEach((shape, i) => {
		const said = reported[i]!;
		expect(shape.type).toBe(CONTROLS[said.type] ? 'formControl' : TYPES[said.type]);
		for (const side of ['x', 'y', 'width', 'height'] as const) expect(Math.abs(shape.frame[side] - said[side])).toBeLessThan(slack);
		expect(shape.formControl?.type).toBe(CONTROLS[said.type]);
		expect(shape.wordArt?.text).toBe(said.text);
		expect(shape.wordArt?.fontName).toBe(said.fontName);
		expect(shape.borderArt?.name).toBe(said.borderArt);
		expect(shape.borderArt?.widthPoints).toBe(said.borderArtWidth);
		expect(shape.object?.progId).toBe(said.progId);
	});
}
/** Settings that all three formats hold. */
function expectSettings(document: PubDocument): void {
	expect(document.borderArts).toEqual(['Blue frames']);
	expect(find(document, (shape) => shape.wordArt?.text === 'market').wordArt!.style).toBe('wave1');
	expect(find(document, (shape) => shape.presetType === 'freeform').path).toHaveLength(5);
	expect(find(document, (shape) => shape.presetType === 'roundedRectangle')).toMatchObject({ adjustments: [8640], shadow: { type: 'offset' } });
	expect(find(document, (shape) => shape.fill.type === 'gradient').fill.gradient!.stops.map((stop) => stop.color)).toEqual([{ rgb: 'FF0000' }, { rgb: '0000FF' }]);
	expect(find(document, (shape) => shape.fill.type === 'pattern').fill).toMatchObject({ pattern: 'horizontalBrick', color: { rgb: '804000' } });
	const control = (type: string) => find(document, (shape) => shape.formControl?.type === type).formControl;
	expect(control('checkBox')).toMatchObject({ name: 'news', selected: true });
	expect(control('listBox')!.items).toEqual([{ text: 'One', value: 'One', selected: false }, { text: 'Two', value: '2', selected: true }]);
	expect(control('button')).toMatchObject({ caption: 'Clear', action: 'reset' });
	expect(control('textBox')).toMatchObject({ text: 'hello', maximumLength: 20 });
	expect(control('textArea')!.required).toBe(true);
	expect(control('optionButton')).toMatchObject({ name: 'size', value: 'L' });
	const { file } = find(document, (shape) => shape.object).object!;
	expect(file).toMatchObject({ type: 'file', name: 'prices.txt' });
	expect(new TextDecoder().decode(file!.data)).toBe('Apples 3\r\nPears 4\r\n');
}

describe('special shapes in a file that Publisher saved', () => {
	it('reads what Publisher reports', () => {
		const document = parsePub(load('kinds.pub'));
		expectReported(document, 0.1);
		expectSettings(document);
	});
	it('keeps them through an edit beside them', () => {
		const document = parsePub(load('kinds.pub'));
		document.pages[0]!.addShape('ellipse', { x: 300, y: 400, width: 50, height: 50 }).delete();
		document.pages[0]!.name = 'Kinds';
		const again = parsePub(document.serialize());
		expectReported(again, 0.1);
		expectSettings(again);
	});
	it.each(['98', '2000'])('takes them over from a Publisher %s file', (version) => {
		const old = readPublisher98(load(`kinds-${version}.pub`))!;
		expect(old.pages.flatMap((page) => page.shapes).map((shape) => shape.type)).toEqual(expect.arrayContaining(['formControl', 'object']));
		const { document, lost } = upgradePublisher98(load(`kinds-${version}.pub`));
		const again = parsePub(document.serialize());
		expectReported(again, 0.1);
		expectSettings(again);
		expect(lost).toEqual(['preview pictures of embedded files, which Publisher draws again when they are opened']);
		expect(lost.join()).not.toMatch(/special objects|border art|one colour/);
	});
});
