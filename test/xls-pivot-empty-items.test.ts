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

	it('goes on with the numbers and items that Excel leaves behind, where a filter meets errors or collapsed items', () => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-leftovers.xls', import.meta.url))));
		const { sheets } = document.workbook;
		const tables = sheets.map((_, i) => cells(document, i));
		expect(sheets).toHaveLength(13);
		sheets.forEach(({ pivotTables }, i) => pivotTables && document.sheets[i]!.refreshPivotTable(pivotTables[0]!.name));
		sheets.forEach(({ name }, i) => expect(cells(document, i), name).toEqual(tables[i]));
		checkXlsPointers(document.serialize());
	}, 30_000);

	it('finds the empty items inside many others without a search of all for each', () => {
		const document = parseXls(input);
		const { sheets } = document.workbook;
		// The third table has two values beside each other and a filter inside three fields.
		sheets.forEach(({ pivotTables }, i) => i && i !== 3 && document.sheets[i]!.removePivotTable(pivotTables![0]!.name));
		const rows = Array.from({ length: 800 }, (_, i) => [`R${i % 400}`, `I${i % 12}`, i % 12, i % 101, i % 97, i % 89]);
		document.sheets[0]!.setCells(rows.flatMap((values, y) => values.map((value, col) => ({ row: y + 1, col, value }))));
		const [table] = sheets[3]!.pivotTables!;
		document.sheets[3]!.updatePivotTable(table!.name, { source: { sheet: sheets[0]!.name, range: { firstRow: 0, lastRow: rows.length, firstCol: 0, lastCol: 5 } } });
		const start = performance.now();
		expect(() => document.sheets[3]!.refreshPivotTable(table!.name)).toThrow('pivot-table-too-large');
		expect(performance.now() - start).toBeLessThan(10_000);
	}, 30_000);

	const totals = new Map([[0, 4], [1, NaN], [2, 7], [3, 1]]);
	const best = (top: boolean, count: number, unit: 'items' | 'percent' | 'sum'): number[] =>
		[...valuePasses({ tests: [], best: { top, count, unit } } as unknown as Parameters<typeof valuePasses>[0], totals)].sort();

	it('puts an item with an error behind the others, whether the largest or the smallest are asked for', () => {
		expect(best(true, 3, 'items')).toEqual([0, 2, 3]);
		expect(best(false, 3, 'items')).toEqual([0, 2, 3]);
	});

	it('counts an item with an error by what the group before left in its place', () => {
		const filter = { tests: [], best: { top: true, count: 80, unit: 'percent' } } as unknown as Parameters<typeof valuePasses>[0];
		const slots: number[] = [];
		const kept = (...numbers: number[]): number[] => [...valuePasses(filter, new Map(numbers.map((number, at) => [at, number])), slots)].sort();
		// Nothing is left yet: 6 is all there is.
		expect(kept(6, NaN)).toEqual([0]);
		expect(kept(3, 9)).toEqual([0, 1]);
		// The smaller number was sorted to the end, so that the error stands for 3 now: 20 of 23.
		expect(kept(20, NaN)).toEqual([0]);
		expect(kept(6, NaN)).toEqual([0, 1]);
	});

	it('puts the error with the lower code first', () => {
		const filter = { tests: [], best: { top: true, count: 1, unit: 'items' } } as unknown as Parameters<typeof valuePasses>[0];
		const errors = new Map([[0, NaN], [1, NaN], [2, NaN]]);
		expect([...valuePasses(filter, errors, [], new Map([[0, 42], [1, 7], [2, 15]]))]).toEqual([1]);
	});

	it('keeps at least one item, and all of them when a percentage has nothing to work with', () => {
		expect(best(true, 0, 'sum')).toEqual([2]);
		const zeros = new Map([[0, 0], [1, 0], [2, 0]]);
		const filter = { tests: [], best: { top: true, count: 20, unit: 'percent' } } as unknown as Parameters<typeof valuePasses>[0];
		expect(valuePasses(filter, zeros).size).toBe(3);
	});
});
