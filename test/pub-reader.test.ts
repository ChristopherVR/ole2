import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { Ole2DocumentError, parseOle2, parsePub, type PubShape } from '../src/index.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url)));
const bytes = load('publication.pub');

/** What Publisher 16 reports through COM; see generate-pub-fixtures.ps1. */
interface NativeShape {
	id: number;
	type: number;
	x: number;
	y: number;
	width: number;
	height: number;
	rotation: number;
	text?: string;
	fillVisible?: boolean;
	fillColor?: number;
	lineVisible?: boolean;
	lineWeight?: number;
	lineColor?: number;
	children?: NativeShape[];
	columnWidths?: number[];
	rowHeights?: number[];
	cells?: { row: number; column: number; text: string; fill: number; borderBottom: number }[];
}
interface Native {
	pageSize: number[];
	pages: { id: number; master: number; ignoreMaster: boolean; shapes: NativeShape[] }[];
	masters: { id: number; shapes: NativeShape[] }[];
	words: { start: number; length: number; font: string; size: number; bold: boolean; italic: boolean; underline: number; color: number }[];
	paragraphs: { alignment: number; firstLine: number; left: number; right: number; before: number; after: number; lineSpacing: number; rule: number; style: string; list: number; tabs: number }[];
}
const native = JSON.parse(new TextDecoder().decode(load('publication.expected.json'))) as Native;
const hex = (bgr: number): string =>
	[bgr & 255, (bgr >> 8) & 255, bgr >> 16].map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();
const TYPES: Readonly<Record<number, string>> = { 1: 'shape', 6: 'group', 9: 'line', 13: 'picture', 17: 'textBox', 18: 'table' };

function compare(shape: PubShape, expected: NativeShape): void {
	expect([shape.id, shape.type]).toEqual([expected.id, TYPES[expected.type]]);
	const { x, y, width, height } = shape.frame;
	for (const [mine, theirs] of [[x, expected.x], [y, expected.y], [width, expected.width], [height, expected.height], [shape.rotationDegrees, expected.rotation]])
		expect(mine).toBeCloseTo(theirs!, 1);
	expect(shape.children.length).toBe(expected.children?.length ?? 0);
	shape.children.forEach((child, i) => compare(child, expected.children![i]!));
	if (expected.fillVisible !== undefined) expect(shape.fill.visible).toBe(expected.fillVisible);
	if (expected.fillVisible) expect(shape.fill.color?.rgb).toBe(hex(expected.fillColor!));
	if (expected.lineVisible !== undefined) expect(shape.line.visible).toBe(expected.lineVisible);
	if (expected.lineVisible) expect([shape.line.widthPoints, shape.line.color?.rgb]).toEqual([expected.lineWeight, hex(expected.lineColor!)]);
	if (expected.text !== undefined) expect(`${shape.text!.text}\r`).toBe(expected.text);
	if (!expected.cells) return;
	const table = shape.table!;
	table.columnWidths.forEach((value, i) => expect(value).toBeCloseTo(expected.columnWidths![i]!, 1));
	table.rowHeights.forEach((value, i) => expect(value).toBeCloseTo(expected.rowHeights![i]!, 1));
	for (const cell of expected.cells) {
		const mine = table.cell(cell.row, cell.column);
		expect(`${mine.text.text}\r`).toBe(cell.text);
		expect(mine.fillColor?.rgb ?? 'FFFFFF').toBe(hex(cell.fill));
		expect(mine.border('bottom')?.widthPoints ?? 0).toBe(cell.borderBottom);
	}
}

describe('Publisher reader', () => {
	it('selects the Publisher model', () => {
		expect(parseOle2(bytes).kind).toBe('pub');
		expect(parseOle2(bytes, { expect: 'pub' }).pages).toHaveLength(3);
		expect(() => parseOle2(bytes, { expect: 'ppt' })).toThrow(Ole2DocumentError);
		expect(parseOle2(bytes, { expect: 'cfb' }).detectedFormat).toBe('pub');
		expect(() => parsePub(load('../sample-deck.ppt'))).toThrow(Ole2DocumentError);
	});

	it('reports the pages, shapes and tables that Publisher reports', () => {
		const pub = parsePub(bytes);
		expect([pub.pageSize.width, pub.pageSize.height]).toEqual(native.pageSize);
		expect(pub.pages.map((page) => [page.id, page.masterId, page.ignoreMaster])).toEqual(
			native.pages.map((page) => [page.id, page.master, page.ignoreMaster]),
		);
		expect(pub.masterPages.map((page) => page.id)).toEqual(native.masters.map((page) => page.id));
		for (const [pages, expected] of [[pub.pages, native.pages], [pub.masterPages, native.masters]] as const)
			pages.forEach((page, i) => {
				expect(page.shapes.map((shape) => shape.id)).toEqual(expected[i]!.shapes.map((shape) => shape.id));
				page.shapes.forEach((shape, at) => compare(shape, expected[i]!.shapes[at]!));
			});
		expect(pub.pages[1]!.name).toBe('Details');
		expect(pub.masterPages[1]!.abbreviation).toBe('B');
		expect(pub.masterPages[1]!.name).toBe('Second master');
		expect(pub.unsupportedObjects).toEqual([]);
	});

	it('reports the character and paragraph formatting that Publisher reports', () => {
		const { text } = parsePub(bytes).pages[0]!.shapes[0]!;
		const runs = text!.runs;
		for (const word of native.words) {
			const run = runs.find((item) => item.start <= word.start && item.end > word.start);
			if (!run) continue;
			const { fontName, fontSizePoints, bold, italic, underline, color } = run.effective;
			expect([fontName, fontSizePoints, bold ?? false, italic ?? false, underline ?? 'none', color?.rgb]).toEqual([
				word.font, word.size, word.bold, word.italic, word.underline ? 'single' : 'none', hex(word.color),
			]);
		}
		expect(text!.paragraphs).toHaveLength(native.paragraphs.length);
		text!.paragraphs.forEach(({ effective }, i) => {
			const expected = native.paragraphs[i]!;
			expect(['left', 'center', 'right'].indexOf(effective.alignment ?? 'left')).toBe(expected.alignment);
			expect(effective.styleName ?? 'Normal').toBe(expected.style);
			expect([effective.leftIndentPoints ?? 0, effective.rightIndentPoints ?? 0, effective.firstLineIndentPoints ?? 0]).toEqual([
				expected.left, expected.right, expected.firstLine,
			]);
			expect([effective.spaceBeforePoints ?? 0, effective.spaceAfterPoints ?? 0]).toEqual([expected.before, expected.after]);
			expect(Object.values(effective.lineSpacing!)[0]).toBeCloseTo(expected.lineSpacing, 2);
			expect({ bullet: 23, arabic: 0 }[effective.list?.style as 'bullet'] ?? 255).toBe(expected.list);
			expect(effective.tabs?.length ?? 0).toBe(expected.tabs);
		});
		expect(text!.links).toEqual([{ start: text!.text.length - 4, end: text!.text.length, text: 'site', url: 'https://example.com/' }]);
	});

	it('gives names, descriptions, pictures and linked frames', () => {
		const pub = parsePub(bytes);
		const shapes = pub.pages[0]!.shapes;
		const badge = shapes.find((shape) => shape.name === 'Badge')!;
		expect([badge.alternativeText, badge.presetType]).toEqual(['Green badge', 'ellipse']);
		const picture = shapes.find((shape) => shape.type === 'picture')!;
		expect([picture.picture!.format, [...picture.picture!.data.subarray(1, 4)]]).toEqual(['png', [0x50, 0x4e, 0x47]]);
		const [from, to] = pub.pages[1]!.shapes;
		expect(from!.linkedShapeIds).toEqual([from!.id, to!.id]);
		expect(to!.text!.text).toBe(from!.text!.text);
	});

	it('names a drawing whose container is stored as a plain record', () => {
		// Header of a container of shapes, F003: version 15 in the low bits makes it a container.
		const damaged = new Uint8Array(bytes);
		let found = 0;
		for (let i = 0; i + 4 < damaged.length; i++) if (damaged[i] === 0x0f && damaged[i + 1] === 0 && damaged[i + 2] === 0x03 && damaged[i + 3] === 0xf0) { damaged[i] = 0; found++; }
		expect(found).toBeGreaterThan(0);
		expect(() => parsePub(damaged)).toThrow(/Publisher page drawing is missing|Invalid Publisher group/);
	});

	it('falls back to container inspection when the Publisher streams are damaged', () => {
		for (const at of [0x3000, 0x6000, 0x9000, 0xc000]) {
			const damaged = new Uint8Array(bytes);
			damaged.fill(0xff, at, at + 512);
			const document = parseOle2(damaged);
			expect(['pub', 'cfb']).toContain(document.kind);
		}
	});
}, 30_000);
