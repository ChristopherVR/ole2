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
		// Excel measures some lines a little differently, which the reason says.
		const same = rows.filter(({ row, height }) => Math.abs(height! - heights.get(row)!) < 0.01);
		expect([same.length, rows.length]).toEqual([57, 60]);
		expect(rows.filter((row) => !same.includes(row)).every(({ reason }) => reason === 'wrapped-text')).toBe(true);
		// Without measures no height is given.
		expect(sheet.measureRows({ dpi: 144 }).find(({ row }) => row === 5)).toEqual({ row: 5, reason: 'wrapped-text' });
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
