import { describe, expect, it } from 'vitest';

import { createPub, parseOle2, parsePub, UnsupportedOle2EditError } from '../src/index.js';

describe('createPub', () => {
	it('makes an empty publication with one page and one master page', () => {
		const doc = createPub();
		expect(doc.pageSize).toEqual({ width: 612, height: 792 });
		expect(doc.pages).toHaveLength(1);
		expect(doc.masterPages).toHaveLength(1);
		expect(doc.pages[0]!.shapes).toEqual([]);
		expect(doc.textStyles.map((style) => style.name)).toContain('Normal');
		expect(parseOle2(doc.serialize()).kind).toBe('pub');
	});

	it('takes the page size, margins and font', () => {
		const doc = createPub({ width: 500, height: 300, margin: 20, fontName: 'Georgia', fontSizePoints: 14 });
		expect(doc.pageSize).toEqual({ width: 500, height: 300 });
		expect(doc.orientation).toBe('landscape');
		const box = doc.pages[0]!.addTextBox({ x: 20, y: 20, width: 200, height: 50 }, 'Hello');
		expect(box.text!.runs[0]!.effective).toMatchObject({ fontName: 'Georgia', sizePoints: 14 });
	});

	it('is a full base for edits that survive a second read', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		page.addTextBox({ x: 40, y: 40, width: 300, height: 60 }, 'Made from nothing').text!.format({ bold: true, color: { rgb: 'C00000' } });
		page.addShape('star5', { x: 50, y: 200, width: 80, height: 80 });
		page.addTable({ x: 50, y: 400, width: 300, height: 90, rows: 2, columns: 2, texts: [['a', 'b'], ['c', 'd']] });
		doc.addPage().addTextBox({ x: 20, y: 20, width: 100, height: 40 }, 'two');
		const again = parsePub(doc.serialize());
		expect(again.pages).toHaveLength(2);
		expect(again.pages[0]!.shapes).toHaveLength(3);
		expect(again.pages[0]!.shapes[0]!.text!.text).toContain('Made from nothing');
		expect(again.pages[1]!.shapes[0]!.text!.text).toContain('two');
	});

	it('refuses options that make no page', () => {
		for (const options of [{ width: 1 }, { height: Number.NaN }, { margin: 400 }, { fontName: '' }, { fontSizePoints: 0 }])
			expect(() => createPub(options)).toThrow(UnsupportedOle2EditError);
	});
});
