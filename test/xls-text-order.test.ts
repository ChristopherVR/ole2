import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls } from '../src/index.js';
import { compareText } from '../src/legacy-excel-text-order.js';

/** Orders that Excel 16 gave: -1, 0 or 1 for two texts, and the items of a pivot table. */
const MEASURED = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-text-order.json', import.meta.url), 'utf8')) as {
	pairs: [left: string, right: string, order: number][];
	items: string[];
	sorted: string[];
};

describe('order of texts', () => {
	it('passes over hyphens and apostrophes and has the symbols and accents of Excel', () => {
		const off = MEASURED.pairs.filter(([a, b, order]) => Math.sign(compareText(a, b)) !== order || Math.sign(compareText(b, a)) !== 0 - order);
		expect(off).toEqual([]);
	});
	it('decides comparisons, COUNTIF and searches in sorted lists', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const names = ['co', "co'n", 'con', 'co-op', 'coop', 'cool'];
		sheet.setCells(names.map((value, row) => ({ row, col: 0, value })));
		const formulas = ['"co-op"<"cool"', '"co-op">"cook"', '"coop"<"co-op"', '"co-op"="coop"', 'COUNTIF(A1:A6,">con")', 'COUNTIF(A1:A6,"<=coop")', 'NUMBERVALUE("1.5",","," ")', 'DOLLAR(-4,-1)'];
		formulas.forEach((formula, row) => sheet.setFormula(row, 2, formula));
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(formulas.map((_, row) => sheet.cell(row, 2).value)).toEqual([false, true, true, false, 4, 5, 1.5, '$0']);
	});
	it('is the one of pivot tables', () => {
		const document = createXls();
		const data = document.sheets[0]!;
		data.setCells([['Item', 'Units'], ...MEASURED.items.map((item) => [item, 1])].flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const sheet = document.addSheet('P');
		sheet.addPivotTable({ name: 'Order', row: 2, col: 0, source: { sheet: data.name, range: { firstRow: 0, lastRow: MEASURED.items.length, firstCol: 0, lastCol: 1 } }, rows: ['Item'], values: [{ field: 'Units' }] });
		const shown = MEASURED.sorted.map((_, i) => String(sheet.cell(i + 3 + 1, 0).value));
		const first = shown.indexOf(MEASURED.sorted[1]!);
		expect(shown.slice(first, first + 150)).toEqual(MEASURED.sorted.slice(1, 151));
	});
	it('is the one of filters', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		['Name', 'co', "co'n", 'con', 'co-op', 'coop', 'cool'].forEach((value, row) => sheet.setCell(row, 0, value));
		sheet.setAutoFilter({ firstRow: 0, lastRow: 6, firstCol: 0, lastCol: 0 }, { filters: { 0: { type: 'custom', criteria: [{ operator: '<', value: 'cool' }] } } });
		expect(document.workbook.sheets[0]!.rows.filter((row) => row.hidden).map(({ row }) => row)).toEqual([4, 5, 6]);
	});
});
