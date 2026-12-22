import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseDoc, parsePpt, parsePub, parseVsd, parseXls } from '../src/ole2-document.js';

const load = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));

describe('content and property edits on one document', () => {
	it('keeps both in a Word document, whatever their order', () => {
		const doc = parseDoc(load('doc/rich-runs.doc')), [first, second] = doc.paragraphs;
		first!.text = 'A first paragraph longer than before';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		doc.documentProperties.setCustom('Reviewed', true);
		second!.insertAfter('Inserted after the property edit');
		doc.documentProperties.setCustom('Reviewed', undefined);
		doc.documentProperties.setCustom('Stage', 'final');
		first!.setCharacterFormat({ sizePt: 33 });
		const reopened = parseDoc(doc.serialize());
		expect(reopened.paragraphs.slice(0, 3).map((p) => p.text)).toEqual([first!.text, second!.text, 'Inserted after the property edit']);
		expect(reopened.paragraphs[0]!.runs[0]!.directFontSizePoints).toBe(33);
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
		expect(reopened.documentProperties.custom.map((item) => [item.name, item.value])).toEqual([['Stage', 'final']]);
	});
	it('does not let alternating edits of a Word document pile up released streams', () => {
		const doc = parseDoc(load('doc/rich-runs.doc')), sizes: number[] = [];
		for (let i = 0; i < 12; i++) {
			doc.paragraphs[0]!.text = i % 2 ? 'Short text' : 'A somewhat longer first paragraph';
			doc.documentProperties.setBuiltIn('title', `Title ${i % 2}`);
			sizes.push(doc.serialize().length);
		}
		const streams = [...doc.entries].reduce((sum, entry) => sum + (entry.name === 'WordDocument' ? entry.size : 0), 0);
		expect(sizes.at(-1)! - sizes[1]!).toBeLessThan(streams);
	});
	it('keeps both in a workbook', () => {
		const doc = parseXls(load('xls/workbook-features.xls')), sheet = doc.sheets[0]!;
		sheet.setCell(40, 3, 'Before');
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		sheet.setCell(41, 3, 'After');
		const reopened = parseXls(doc.serialize());
		expect([40, 41].map((row) => reopened.sheets[0]!.cell(row, 3).value)).toEqual(['Before', 'After']);
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
	it('keeps both in protected files', () => {
		const password = 'Test-Pass-1';
		const book = parseXls(load('protected/protected.xls'), { password }), sheet = book.sheets[0]!;
		sheet.setCell(40, 3, 'Before');
		book.documentProperties.setBuiltIn('title', 'Changed title');
		sheet.setCell(41, 3, 'After');
		const reopened = parseXls(book.serialize(), { password });
		expect([40, 41].map((row) => reopened.sheets[0]!.cell(row, 3).value)).toEqual(['Before', 'After']);
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
		const deck = parsePpt(load('protected/protected.ppt'), { password, ooxmlMirror: 'discard' });
		deck.slides[0]!.texts[0]!.text = 'Before the property edit';
		deck.documentProperties.setBuiltIn('title', 'Changed title');
		deck.slides[0]!.texts[1]!.text = 'After the property edit';
		const again = parsePpt(deck.serialize(), { password });
		expect(again.slides[0]!.texts.slice(0, 2).map((text) => text.text)).toEqual(['Before the property edit', 'After the property edit']);
		expect(again.documentProperties.builtIn.title).toBe('Changed title');
	});
	it('keeps both when a chart and a sheet are added to a workbook', () => {
		const doc = parseXls(load('xls/workbook-features.xls')), sheet = doc.sheets[0]!;
		const values = `'${sheet.name}'!$A$1:$A$3`;
		const chart = sheet.insertChart({ type: 'line', series: [{ values }] }, { row: 40, col: 0 });
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		chart.setTitle('After');
		sheet.copy('Copy');
		const reopened = parseXls(doc.serialize());
		expect([0, 1].map((index) => reopened.sheets[index]!.charts.at(-1)!.title?.text)).toEqual(['After', 'After']);
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
	it('keeps both in a drawing', () => {
		const doc = parseVsd(load('vsd/native-visio16-v11.vsd')), shape = doc.pages[0]!.shapes.find((item) => item.text)!;
		shape.text = 'Before the property edit\n\n';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		shape.text = 'After the property edit\n\n';
		const reopened = parseVsd(doc.serialize());
		expect(reopened.pages[0]!.shapes.find((item) => item.id === shape.id)!.text).toBe('After the property edit\n\n');
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
	it('keeps both in a publication', () => {
		const doc = parsePub(load('pub/publication.pub')), shape = doc.pages[0]!.shapes[0]!;
		shape.text!.text = 'Before the property edit';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		shape.text!.text = 'After the property edit';
		doc.documentProperties.setCustom('Stage', 'final');
		const reopened = parsePub(doc.serialize());
		expect(reopened.pages[0]!.shapes[0]!.text!.text).toBe('After the property edit');
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
		expect(reopened.documentProperties.custom.map((item) => [item.name, item.value])).toEqual([['Stage', 'final']]);
	});
});
