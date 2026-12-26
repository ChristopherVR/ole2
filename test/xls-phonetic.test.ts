import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument } from '../src/index.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-phonetic.xls', import.meta.url))));
function reopened(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

describe('XLS phonetic guides', () => {
	it('reads the guides that Excel stores', () => {
		const sheet = load().sheets[0]!;
		expect(sheet.cell(0, 0).phonetic).toMatchObject({
			type: 'fullwidthKatakana', alignment: 'left', visible: false,
			runs: [{ text: 'トウキョウ', start: 0, length: 2 }, { text: 'ト', start: 2, length: 1 }],
		});
		// Excel leaves the list out when one guide covers the whole text.
		expect(sheet.cell(1, 0).phonetic).toMatchObject({ type: 'hiragana', alignment: 'center', runs: [{ text: 'とうきょう', start: 0, length: 3 }] });
		expect(sheet.cell(2, 0).phonetic).toMatchObject({ type: 'noConversion', alignment: 'distributed', runs: [{ text: 'xyz', start: 1, length: 2 }] });
		expect(sheet.cell(3, 0).phonetic).toBeUndefined();
	});

	it('keeps the guides of characters that an edit leaves alone', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		sheet.cell(0, 0).value = 'x東京都';
		expect(sheet.cell(0, 0).phonetic!.runs).toEqual([{ text: 'トウキョウ', start: 1, length: 2 }, { text: 'ト', start: 3, length: 1 }]);
		sheet.setCell(0, 0, 'x東京');
		expect(sheet.cell(0, 0).phonetic!.runs).toEqual([{ text: 'トウキョウ', start: 1, length: 2 }]);
		sheet.cell(1, 0).setRichText([{ text: '東' }, { text: '京都', font: { bold: true } }]);
		expect(sheet.cell(1, 0).phonetic!.runs).toEqual([{ text: 'とうきょう', start: 0, length: 3 }]);
		sheet.cell(2, 0).value = 'other';
		expect(sheet.cell(2, 0).phonetic).toBeUndefined();
		document.compact();
		expect(sheet.cell(1, 0).phonetic!.runs).toHaveLength(1);
		reopened(document);
	});

	it('sets, shows and removes guides', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells([{ row: 1, col: 1, value: 'one two' }, { row: 1, col: 2, value: 'three' }, { row: 2, col: 1, value: 5 }]);
		const cell = sheet.cell(1, 1);
		cell.setPhonetic({ runs: [{ text: 'b', start: 4, length: 3 }, { text: 'a', start: 0, length: 3 }], visible: true });
		expect(cell.phonetic).toMatchObject({ visible: true, type: 'fullwidthKatakana', runs: [{ text: 'a' }, { text: 'b' }] });
		expect(document.workbook.fonts[cell.phonetic!.font]!.size).toBe(Math.round(document.workbook.fonts[cell.style!.font]!.size / 2));
		sheet.cell(1, 2).setPhonetic({ runs: [{ text: 'c', start: 0, length: 5 }], type: 'hiragana', visible: true });
		cell.setPhonetic({ visible: false, alignment: 'center' });
		expect(cell.phonetic).toMatchObject({ visible: false, alignment: 'center', runs: [{ text: 'a' }, { text: 'b' }] });
		const again = reopened(document).sheets[0]!;
		expect(again.cell(1, 2).phonetic).toMatchObject({ visible: true, runs: [{ text: 'c', start: 0, length: 5 }] });
		again.cell(1, 2).setPhonetic(null);
		expect(again.cell(1, 2).phonetic).toBeUndefined();
		expect(() => cell.setPhonetic({ runs: [{ text: 'a', start: 5, length: 3 }] })).toThrow('invalid-phonetic');
		expect(() => cell.setPhonetic({ runs: [{ text: 'a', start: 0, length: 3 }, { text: 'b', start: 2, length: 2 }] })).toThrow('invalid-phonetic');
		expect(() => sheet.cell(2, 1).setPhonetic({ runs: [{ text: 'a', start: 0, length: 1 }] })).toThrow('phonetic-needs-text');
	});
});
