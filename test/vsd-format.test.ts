import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { dataView, readVsdChunks } from '../src/vsd-chunks.js';
import { readVsdDrawing } from '../src/vsd-reader.js';
import { VsdDocument, type VsdShape } from '../src/vsd-document.js';

const load = (name: string): VsdDocument =>
	new VsdDocument(
		new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}.vsd`, import.meta.url))),
	);
const shapeOf = (doc: VsdDocument, page: number, id: number): VsdShape =>
	doc.pages.find((p) => p.id === page)!.shapes.find((s) => s.id === id)!;
const reload = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.serialize());
const spans = (runs: readonly { start: number; end: number }[]): number[][] =>
	runs.map(({ start, end }) => [start, end]);

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.serialize();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(doc.serialize()).toEqual(before);
	expect(doc.revision).toBe(revision);
}

describe('VSD formats in effect', () => {
	it('reads the line, fill and text block cells of a shape', () => {
		const shape = shapeOf(load('native-formulas'), 0, 4);
		expect(shape.line).toMatchObject({
			weight: 0,
			pattern: 23,
			rounding: 0.2,
			beginArrow: 4,
			endArrow: 5,
			beginArrowSize: 1,
			endArrowSize: 4,
			cap: 2,
			color: { index: 24, red: 127, green: 127, blue: 127, transparency: 0.4 },
		});
		expect(shape.fill).toMatchObject({ pattern: 0, background: { index: 5 }, shadowPattern: 2 });
		expect(shape.textBlock).toMatchObject({
			leftMargin: 0,
			rightMargin: 0.3,
			topMargin: 0.4,
			bottomMargin: 0.5,
			verticalAlign: 'bottom',
			background: { index: 3, red: 0, green: 255, blue: 0 },
			defaultTabStop: 0.75,
			vertical: true,
		});
	});

	it('falls back to the chain of line, fill and text styles', () => {
		const shape = shapeOf(load('native-formulas'), 0, 5);
		expect(shape.line).toMatchObject({ pattern: 23, color: { red: 127, green: 127, blue: 127 } });
		expect(shape.fill!.pattern).toBe(0);
		expect(shape.paragraphRuns).toMatchObject([{ start: 0, end: 6, align: 'left' }]);
	});

	it('falls back to the master shape', () => {
		const doc = load('native-rich');
		const inherited = shapeOf(doc, 4, 2);
		expect(inherited.text).toBeUndefined();
		expect(inherited.effectiveText).toBe('Master text\n');
		expect(inherited.fill!.foreground).toMatchObject({ red: 255, green: 200, blue: 0 });
		expect(inherited.line!.weight).toBeCloseTo(4 / 72, 12);
		expect(shapeOf(doc, 4, 3).fill!.foreground).toMatchObject({ red: 0, green: 255, blue: 0 });
	});

	it('reads character and paragraph runs', () => {
		const shape = shapeOf(load('native-formulas'), 0, 4);
		expect(spans(shape.characterRuns)).toEqual([[0, 3], [3, 4], [4, 7], [7, 26]]);
		expect(shape.characterRuns[0]).toMatchObject({
			fontName: 'Arial',
			bold: true,
			letterCase: 'upper',
			position: 'superscript',
			scale: 0.8,
			doubleUnderline: true,
			color: { green: 255 },
		});
		expect(shape.characterRuns[0]!.size * 72).toBeCloseTo(20, 10);
		expect(shape.characterRuns[2]).toMatchObject({ underline: true, smallCaps: true, position: 'subscript' });
		expect(shape.paragraphRuns.map((run) => run.align)).toEqual(['left', 'center', 'left']);
		expect(shape.paragraphRuns[1]).toMatchObject({ bullet: 3, leftIndent: 0.21, lineSpacing: -1.5 });
	});

	it('reads page names, layers and pictures', () => {
		const doc = load('native-rich');
		expect(doc.pages.map((page) => page.name)).toEqual(['Rich', 'Masters']);
		expect(doc.masters).toEqual([
			{ id: 2, name: 'Owned master' },
			{ id: 5, name: 'Dynamic connector' },
		]);
		expect(doc.pages[0]!.layers).toMatchObject([
			{ index: 0, name: 'Layer A', visible: true, printable: true },
			{ index: 1, name: 'Layer B', visible: false, printable: false, color: { blue: 255 } },
		]);
		expect(shapeOf(doc, 0, 2).layerIndexes).toEqual([0, 1]);
		const { picture } = shapeOf(doc, 0, 10);
		expect(picture).toMatchObject({ kind: 'bitmap', contentType: 'image/png' });
		expect([...picture!.data.subarray(1, 4)]).toEqual([0x50, 0x4e, 0x47]);
	});
});

describe('VSD format edits', () => {
	it('stores standard colours by index and adds others to the colour table once', () => {
		const doc = load('native-rich');
		shapeOf(doc, 0, 2).setLine({ color: { red: 255, green: 0, blue: 0 }, weight: 0.05, cap: 1 });
		expect(shapeOf(doc, 0, 2).line).toMatchObject({ weight: 0.05, cap: 1, color: { index: 2 } });
		const color = { red: 12, green: 34, blue: 56 };
		shapeOf(doc, 0, 2).setFill({ foreground: color, background: color, foregroundTransparency: 0.2 });
		shapeOf(doc, 0, 3).setLine({ color });
		const next = reload(doc);
		const { foreground, background } = shapeOf(next, 0, 2).fill!;
		expect(foreground).toEqual({ index: 33, ...color, transparency: 0.2 });
		expect(background).toMatchObject({ index: 33, ...color });
		expect(shapeOf(next, 0, 3).line!.color).toMatchObject({ index: 33, ...color });
	});

	it.each([
		['native-formulas', 5],
		['native-hierarchy', 6],
	])('gives a shape of %s its own record and keeps the inherited values', (name, id) => {
		const doc = load(name);
		const before = shapeOf(doc, 0, id).line!;
		shapeOf(doc, 0, id).setLine({ weight: 0.03 });
		const after = shapeOf(reload(doc), 0, id);
		expect(after.line).toEqual({ ...before, weight: 0.03 });
		expect(after.fill).toEqual(shapeOf(load(name), 0, id).fill);
	});

	it('changes text block values and removes a background', () => {
		const doc = load('native-formulas');
		shapeOf(doc, 0, 4).setTextBlock({ verticalAlign: 'middle', leftMargin: 0.2, background: null });
		const block = shapeOf(reload(doc), 0, 4).textBlock!;
		expect(block).toMatchObject({ verticalAlign: 'middle', leftMargin: 0.2, rightMargin: 0.3 });
		expect(block.background).toBeUndefined();
	});

	it('splits character runs at the ends of a range', () => {
		const doc = load('native-formulas');
		const before = shapeOf(doc, 0, 4).characterRuns;
		shapeOf(doc, 0, 4).setCharacterFormat({ bold: true, size: 0.25 }, { start: 8, end: 11 });
		const runs = shapeOf(reload(doc), 0, 4).characterRuns;
		expect(spans(runs)).toEqual([[0, 3], [3, 4], [4, 7], [7, 8], [8, 11], [11, 26]]);
		expect(runs.slice(0, 3)).toEqual(before.slice(0, 3));
		expect(runs[4]).toMatchObject({ bold: true, size: 0.25 });
		expect(runs[5]).toEqual({ ...before[3], start: 11 });
	});

	it('stores explicit counts once a list has several runs', () => {
		// Visio ignores a last run whose count is zero when other runs precede it.
		const doc = load('native-formulas');
		shapeOf(doc, 0, 5).setCharacterFormat({ bold: true }, { start: 1, end: 3 });
		const { blocks } = readVsdDrawing(doc.serialize());
		const counts = blocks.flatMap((block) =>
			block.type !== 0x15
				? []
				: readVsdChunks(block.bytes)
						.filter((chunk) => chunk.type === 0x94)
						.map((chunk) => dataView(block.bytes).getUint32(chunk.start, true)),
		);
		expect(counts.slice(-3)).toEqual([1, 2, 3]);
	});

	it('gives an instance its own runs', () => {
		const doc = load('native-hierarchy');
		const before = shapeOf(doc, 0, 6).characterRuns;
		shapeOf(doc, 0, 6).setCharacterFormat({ bold: true }, { start: 0, end: 3 });
		const runs = shapeOf(reload(doc), 0, 6).characterRuns;
		expect(runs[0]).toEqual({ ...before[0], start: 0, end: 3, bold: true });
		expect(runs[1]).toEqual({ ...before[0], start: 3 });
	});

	it('formats whole paragraphs', () => {
		const doc = load('native-formulas');
		shapeOf(doc, 0, 4).setParagraphFormat({ align: 'right', bullet: 2 }, { start: 22, end: 23 });
		const runs = shapeOf(reload(doc), 0, 4).paragraphRuns;
		expect(runs.map((run) => [run.start, run.end, run.align, run.bullet])).toEqual([
			[0, 14, 'left', 0],
			[14, 21, 'center', 3],
			[21, 26, 'right', 2],
		]);
	});

	it('changes layer switches', () => {
		const doc = load('native-rich');
		doc.pages[0]!.setLayer(1, { visible: true, locked: true });
		const { layers } = reload(doc).pages[0]!;
		expect(layers[1]).toMatchObject({ name: 'Layer B', visible: true, printable: false, locked: true });
		expect(layers[0]).toEqual(load('native-rich').pages[0]!.layers[0]);
	});

	it('refuses bad values without changing the document', () => {
		const doc = load('native-rich');
		const shape = shapeOf(doc, 0, 2);
		const color = { red: 256, green: 0, blue: 0 };
		expectRefusal(doc, 'invalid-format-value', () => shape.setLine({ color }));
		expectRefusal(doc, 'invalid-format-value', () => shape.setLine({ weight: -1 }));
		expectRefusal(doc, 'invalid-format-value', () => shape.setFill({ pattern: 1.5 }));
		expectRefusal(doc, 'unsupported-format-value', () => shape.setLine({ constructor: 1 } as object));
		expectRefusal(doc, 'unknown-font', () => shape.setCharacterFormat({ fontId: 9999 }));
		expectRefusal(doc, 'invalid-text-range', () =>
			shape.setCharacterFormat({ bold: true }, { start: 2, end: 99 }),
		);
		expectRefusal(doc, 'missing-shape-text', () =>
			shapeOf(doc, 0, 5).setCharacterFormat({ bold: true }),
		);
		expectRefusal(doc, 'missing-layer', () => doc.pages[0]!.setLayer(9, { visible: true }));
	});

	it('replaces a font size formula by a constant', () => {
		const doc = load('native-formulas');
		const shape = shapeOf(doc, 0, 1);
		shape.setCharacterFormat({ size: 0.3 });
		expect(shapeOf(reload(doc), 0, 1).characterRuns[0]!.size).toBe(0.3);
	});
});
