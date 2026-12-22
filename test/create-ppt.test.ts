import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt } from '../src/index.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childrenOf } from '../src/ppt/edit/record-node.js';
import { encodePng } from '../src/utils/png-encoder.js';
import { editing, expectRefusal } from './ppt-editing-helpers.js';

const bounds = { x: 400, y: 400, width: 2000, height: 900 };
const lists = (bytes: Uint8Array): number[] => childrenOf(new PptPackage(bytes).document, 0x0ff0).map((node) => node.instance);

describe('createPpt', () => {
	it('starts with one master, no slides and the given size', () => {
		const document = createPpt();
		expect([document.slides.length, document.masters.length, document.dirty]).toEqual([0, 1, false]);
		expect(document.slideSize).toEqual({ width: 5760, height: 4320 });
		expect(createPpt({ width: 7680 }).slideSize).toEqual({ width: 7680, height: 4320 });
		expect(() => createPpt({ width: 10 })).toThrow(/Slide size/);
		expect(() => createPpt({ height: 4320.5 })).toThrow(/Slide size/);
	});

	it('takes edits and reopens with them', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addTextBox({ text: 'Hello\rworld', bounds }).texts[0]!.formatCharacters(0, 5, { bold: true, fontName: 'Georgia' });
		slide.createNotes('Remember');
		slide.addTable({ rows: 2, columns: 2, bounds });
		slide.duplicate();
		for (const compact of [false, true]) {
			if (compact) document.compact();
			const saved = parsePpt(document.serialize());
			expect(saved.slides).toHaveLength(2);
			expect(saved.slides[1]!.shapes[0]!.text).toBe('Hello\nworld'.replace('\n', '\r'));
			expect(saved.slides[1]!.shapes[0]!.texts[0]!.runs[0]!.effective).toMatchObject({ bold: true, fontName: 'Georgia' });
			expect(saved.slides[1]!.notes?.texts.map((text) => text.text)).toContain('Remember');
			expect(saved.slides[0]!.shapes.some((shape) => shape.table?.rowCount === 2)).toBe(true);
		}
	});

	it('leaves out slide lists without slides, which PowerPoint rejects', () => {
		expect(lists(createPpt().serialize())).toEqual([1]);
		const document = editing();
		while (document.slides.length) document.slides[0]!.delete();
		expect(lists(document.serialize())).toEqual([1]);
		document.addSlide().createNotes('Back');
		expect(lists(document.serialize())).toEqual([1, 0, 2]);
	});

	it('keeps property edits made between content edits and copies caller bytes', () => {
		const document = createPpt();
		const slide = document.addSlide();
		document.documentProperties.setBuiltIn('title', 'Made here');
		const data = Buffer.from('embedded text');
		const preview = Buffer.from(encodePng(2, 2, new Uint8Array(16).fill(200)));
		slide.addObject({ data, fileName: 'a.txt', preview, bounds });
		data.fill(0);
		preview.fill(0);
		document.documentProperties.setBuiltIn('subject', 'Later');
		slide.addTextBox({ text: 'After', bounds });
		const saved = parsePpt(document.serialize());
		expect([saved.documentProperties.builtIn.title, saved.documentProperties.builtIn.subject]).toEqual(['Made here', 'Later']);
		expect(new TextDecoder().decode(saved.slides[0]!.objects[0]!.file!.data)).toBe('embedded text');
		expect(saved.pictures[0]!.image).toMatchObject({ format: 'png', widthPx: 2 });
	});

	it('changes the slide size only', () => {
		const document = editing();
		const shapes = JSON.stringify(document.slides.map((slide) => slide.shapes.map((shape) => shape.bounds)));
		document.slideSize = { width: 8000, height: 4500 };
		expect(document.slideSize).toEqual({ width: 8000, height: 4500 });
		expect(JSON.stringify(document.slides.map((slide) => slide.shapes.map((shape) => shape.bounds)))).toBe(shapes);
		expectRefusal(document, () => (document.slideSize = { width: 1, height: 4500 }), /Slide size/);
	});
});
