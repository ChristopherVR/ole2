import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-newer.xls', import.meta.url)));

/** Values and looks of the cells on a sheet. Excel leaves formats of earlier layouts on blank ones. */
const cells = (document: XlsDocument, tab: number): string[] => {
	const { sheets, xfs } = document.workbook;
	return sheets[tab]!.cells
		.filter(({ value }) => value !== null)
		.map(({ row, col, value, xf }) => {
			const { numFmt, alignment } = xfs[xf]!;
			const shown = typeof value === 'number' ? Number(value.toPrecision(12)) : value;
			return { at: row * 256 + col, text: `${row},${col} ${JSON.stringify(shown)} ${numFmt} ${alignment.horizontal} ${alignment.vertical} ${alignment.indent ?? 0}` };
		})
		.sort((a, b) => a.at - b.at)
		.map(({ text }) => text);
};

describe('pivot tables of Excel 2007 and later', () => {
	it('lays out every table as Excel did, with its settings kept', () => {
		const document = parseXls(input);
		const before = document.workbook;
		const tables = before.sheets.slice(1).map((_, i) => cells(document, i + 1));
		expect(tables).toHaveLength(30);
		before.sheets.slice(1).forEach(({ pivotTables }, i) => document.sheets[i + 1]!.refreshPivotTable(pivotTables![0]!.name));
		const after = document.workbook;
		after.sheets.slice(1).forEach((sheet, i) => {
			expect(cells(document, i + 1), sheet.name).toEqual(tables[i]);
			expect(sheet.merges, sheet.name).toEqual(expect.arrayContaining([...before.sheets[i + 1]!.merges]));
			expect(sheet.pivotTables, sheet.name).toEqual(before.sheets[i + 1]!.pivotTables);
		});
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	}, 30_000);

	it('changes such a table and keeps the settings that still apply', () => {
		const document = parseXls(input);
		const tab = document.workbook.sheets.findIndex(({ name }) => name === 'plain0');
		const [table] = document.workbook.sheets[tab]!.pivotTables!;
		document.sheets[tab]!.updatePivotTable(table!.name, { rows: ['Size'], columns: ['Region'], pages: [] });
		const [changed] = document.workbook.sheets[tab]!.pivotTables!;
		expect([changed!.rows, changed!.columns]).toEqual([['Size'], ['Region']]);
		const shown = cells(document, tab);
		// Another change and back gives the same table.
		document.sheets[tab]!.updatePivotTable(table!.name, { rows: ['Item', 'Size'], columns: [] });
		document.sheets[tab]!.updatePivotTable(table!.name, { rows: ['Size'], columns: ['Region'] });
		expect(cells(document, tab)).toEqual(shown);
		checkXlsPointers(document.serialize());
	});

	it('refuses subtotals of another function beside calculated items, as Excel does', () => {
		const document = parseXls(input);
		const { sheets } = document.workbook;
		const tab = sheets.findIndex(({ pivotTables }) => pivotTables?.[0]!.fields.some((field) => field.name === 'Item' && field.calculatedItems));
		const [table] = sheets[tab]!.pivotTables!;
		expect(() => document.sheets[tab]!.updatePivotTable(table!.name, { fields: { Item: { subtotals: ['sum', 'count'] } } })).toThrow(
			'pivot-calculated-item-with-subtotal',
		);
	});
});
