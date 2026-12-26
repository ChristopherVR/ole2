import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument, type XlsFontHeights } from '../src/index.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

// Excel saved this file on a screen at 150 %.
const load = (): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-row-heights.xls', import.meta.url))));
const saved = (document: XlsDocument, name: string): Map<number, number> => new Map(document.workbook.sheets.find((s) => s.name === name)!.rows.map(({ row, height }) => [row, height]));
/** Widths of the characters from a space to `z` in Arial of 20 pixels, as Windows gives them. */
const ARIAL = [6, 6, 7, 11, 11, 18, 13, 4, 7, 7, 8, 12, 6, 7, 6, 6, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 6, 6, 12, 12, 12, 11, 20, 13, 13, 14, 14, 13, 12, 16, 13, 6, 10, 13, 11, 17, 13, 16, 13, 16, 14, 13, 12, 13, 13, 19, 13, 14, 12, 6, 6, 6, 8, 11, 7, 11, 11, 10, 11, 11, 6, 11, 10, 4, 4, 10, 4, 16, 10, 11, 11, 11, 7, 10, 6, 10, 9, 15, 9, 10, 9];

describe('XLS row heights', () => {
	it.each(['Fonts', 'Mixed'])('works out the heights of Excel on sheet %s', (name) => {
		const document = load();
		const sheet = document.sheets.find((s) => s.name === name)!;
		const heights = saved(document, name);
		const rows = sheet.measureRows({ dpi: 144, measureText: (text) => text.length });
		expect(rows.length).toBeGreaterThan(20);
		for (const { row, height } of rows) expect(height, `row ${row}`).toBeCloseTo(heights.get(row)!, 2);
		if (name === 'Fonts') expect(rows.every(({ reason }) => !reason)).toBe(true);
	});

	it('counts the lines of wrapped texts with the measures of the caller', () => {
		const document = load();
		const sheet = document.sheets.find((s) => s.name === 'Wrapped')!;
		const heights = saved(document, 'Wrapped');
		const measureText = (text: string): number => Array.from(text).reduce((sum, char) => sum + ARIAL[char.charCodeAt(0) - 32]!, 0);
		const rows = sheet.measureRows({ dpi: 144, measureText });
		expect(rows).toHaveLength(60);
		for (const { row, height } of rows) expect(height, `row ${row}`).toBeCloseTo(heights.get(row)!, 2);
		// The widths of common fonts are known without a callback.
		expect(sheet.measureRows({ dpi: 144 })).toEqual(rows);
	});

	it.each([['Fonts', 0], ['Wrapped', 0], ['Turned', 0], ['Both', 1]] as const)('knows small, wrapped and turned text on sheet %s', (name, different) => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-row-heights-screen.xls', import.meta.url))));
		const heights = saved(document, name);
		const rows = document.sheets.find((s) => s.name === name)!.measureRows({ dpi: 96 });
		expect(rows.length).toBeGreaterThanOrEqual(90);
		const off = rows.filter(({ row, height }) => Math.abs(height! - heights.get(row)!) > 0.01);
		// One text in the tiniest letters is a pixel higher in Excel; the reason says that it can be.
		expect(off).toHaveLength(different);
		expect(off.every(({ row, height, reason }) => reason === 'turned-text' && Math.abs(height! - heights.get(row)!) < 1)).toBe(true);
	});

	it('gives no height for texts that it cannot measure', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const font = { name: 'No Such Font', size: 12 };
		sheet.setCells([{ row: 0, col: 0, value: 'wraps here' }, { row: 1, col: 0, value: 'turned' }, { row: 2, col: 0, value: '\u4e2d\u6587 text' }, { row: 3, col: 0, value: 'two\nlines' }, { row: 4, col: 0, value: 5 }]);
		sheet.cell(0, 0).setStyle({ font, alignment: { wrap: true } });
		sheet.cell(1, 0).setStyle({ font, alignment: { rotation: 90 } });
		sheet.cell(2, 0).setStyle({ alignment: { wrap: true } });
		sheet.cell(3, 0).setStyle({ alignment: { rotation: 90 } });
		sheet.cell(4, 0).setStyle({ numFmt: '_-* 0_-', alignment: { rotation: 45 } });
		const fontHeights = ({ name }: { name: string }): XlsFontHeights | undefined => name === font.name ? { ascent: 14, descent: 5, externalLeading: 0 } : undefined;
		expect(sheet.measureRows()).toEqual([
			{ row: 0, reason: 'font' }, { row: 1, reason: 'font' }, { row: 2, reason: 'wrapped-text' }, { row: 3, reason: 'turned-text' }, { row: 4, reason: 'turned-text' },
		]);
		expect(sheet.measureRows({ fontHeights }).slice(0, 2)).toEqual([{ row: 0, reason: 'wrapped-text' }, { row: 1, reason: 'turned-text' }]);
		const measureText = (text: string): number => text.length * 8;
		expect(sheet.measureRows({ fontHeights, measureText })[0]).toMatchObject({ row: 0, height: 33 });
	});

	it('stores the heights without making them the choice of the user', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells([{ row: 0, col: 0, value: 'a' }, { row: 1, col: 0, value: 'b' }, { row: 2, col: 0, value: 'c' }, { row: 3, col: 0, value: 'd' }]);
		sheet.cell(1, 0).setStyle({ font: { name: 'Times New Roman', size: 12 } });
		sheet.cell(2, 0).setStyle({ font: { name: 'No Such Font', size: 12 } });
		sheet.setRow(3, { height: 40 });
		expect(sheet.fitRows()).toEqual([{ row: 0, height: 12.75 }, { row: 1, height: 15.75 }, { row: 2, reason: 'font' }]);
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(parseXls(bytes).workbook.sheets[0]!.rows).toMatchObject([
			{ row: 0, height: 12.75, customHeight: false }, { row: 1, height: 15.75, customHeight: false }, { row: 2 }, { row: 3, height: 40, customHeight: true },
		]);
		const fontHeights = ({ name }: { name: string }): XlsFontHeights | undefined => name === 'No Such Font' ? { ascent: 14, descent: 5, externalLeading: 0 } : undefined;
		expect(sheet.measureRows({ firstRow: 2, lastRow: 2, fontHeights })).toEqual([{ row: 2, height: 16.5 }]);
		expect(() => sheet.measureRows({ dpi: 0 })).toThrow(RangeError);
	});
});
