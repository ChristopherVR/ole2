import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { valuePasses } from '../src/legacy-excel-pivot-filters.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-empty-items.xls', import.meta.url)));

/** Values and looks of all cells on a sheet, blank ones with a format as well. */
const cells = (document: XlsDocument, tab: number): string[] => {
	const { sheets, xfs } = document.workbook;
	return sheets[tab]!.cells
		.map(({ row, col, value, xf }) => {
			const { numFmt, alignment, border } = xfs[xf]!;
			const shown = typeof value === 'number' ? Number(value.toPrecision(12)) : value;
			return { at: row * 256 + col, text: JSON.stringify([row, col, shown, numFmt, alignment.horizontal, alignment.vertical, alignment.indent ?? 0, border]) };
		})
		.sort((a, b) => a.at - b.at)
		.map(({ text }) => text);
};

describe('pivot tables with filters and items without data', () => {
	it('lays out every table as Excel did', () => {
		const document = parseXls(input);
		const before = document.workbook;
		const tables = before.sheets.slice(1).map((_, i) => cells(document, i + 1));
		expect(tables).toHaveLength(36);
		before.sheets.slice(1).forEach(({ pivotTables }, i) => document.sheets[i + 1]!.refreshPivotTable(pivotTables![0]!.name));
		const after = document.workbook;
		after.sheets.slice(1).forEach((sheet, i) => {
			expect(cells(document, i + 1), sheet.name).toEqual(tables[i]);
			expect(sheet.pivotTables, sheet.name).toEqual(before.sheets[i + 1]!.pivotTables);
		});
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	}, 30_000);

	const totals = new Map([[0, 4], [1, NaN], [2, 7], [3, 1]]);
	const best = (top: boolean, count: number, unit: 'items' | 'percent' | 'sum'): number[] =>
		[...valuePasses({ tests: [], best: { top, count, unit } } as unknown as Parameters<typeof valuePasses>[0], totals)].sort();

	it('puts an item with an error behind the others, whether the largest or the smallest are asked for', () => {
		expect(best(true, 3, 'items')).toEqual([0, 2, 3]);
		expect(best(false, 3, 'items')).toEqual([0, 2, 3]);
	});

	it('keeps at least one item, and all of them when a percentage has nothing to work with', () => {
		expect(best(true, 0, 'sum')).toEqual([2]);
		const zeros = new Map([[0, 0], [1, 0], [2, 0]]);
		const filter = { tests: [], best: { top: true, count: 20, unit: 'percent' } } as unknown as Parameters<typeof valuePasses>[0];
		expect(valuePasses(filter, zeros).size).toBe(3);
	});
});
