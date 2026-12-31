import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument, type XlsSheetNode } from '../src/index.js';
import { toR1C1 } from '../src/legacy-excel-r1c1.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name: string): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-query-rules-${name}.xls`, import.meta.url))));
const result = (count: number) => ({ columns: ['H1', 'H2'], rows: Array.from({ length: count }, (_, i) => [(i + 1) * 10 + 1, (i + 1) * 10 + 2]) });

/** The formulas that hold for each cell, written from the cell. */
function rules(sheet: XlsSheetNode, kind: 'conditionalFormats' | 'dataValidations'): Record<string, string[]> {
	const cells: Record<string, string[]> = {};
	const { conditionalFormats = [], dataValidations = [] } = sheet.document.workbook.sheets[sheet.index]!;
	const items = kind === 'dataValidations'
		? dataValidations.map(({ ranges, formula1 }) => ({ ranges, formula: formula1! }))
		: conditionalFormats.flatMap(({ ranges, rules: list }) => list.map((rule) => ({ ranges, formula: rule.formula1! })));
	for (const { ranges, formula } of items) {
		const [first] = ranges;
		// Excel names the sheet in a reference that was lost.
		const text = toR1C1(formula.replace(/'[^']+'!#REF!/g, '#REF!'), first!.firstRow, first!.firstCol);
		for (const { firstRow, lastRow, firstCol, lastCol } of ranges)
			for (let row = firstRow; row <= lastRow; row++) for (let col = firstCol; col <= lastCol; col++) (cells[`${'ABCDEFG'[col]}${row + 1}`] ??= []).push(text);
	}
	for (const list of Object.values(cells)) list.sort();
	return cells;
}

describe('rules on a query that gets more or fewer rows', () => {
	const document = load('before');
	const excel = load('after');
	for (const sheet of document.sheets) {
		it(`are divided as in Excel: ${sheet.name}`, () => {
			sheet.refreshQueryTable(sheet.queryTables[0]!.name, result(Number(sheet.name.split(' ').at(-1))));
			const bytes = document.serialize();
			checkXlsPointers(bytes);
			const saved = parseXls(bytes).sheets[sheet.index]!;
			for (const kind of ['conditionalFormats', 'dataValidations'] as const) expect(rules(saved, kind)).toEqual(rules(excel.sheets[sheet.index]!, kind));
		});
	}

	it('follow the size of a list whose cells do not move', () => {
		const created = createXls();
		const [sheet] = created.sheets;
		sheet!.addQueryTable({ row: 1, col: 1, source: { type: 'odbc', connection: 'ODBC;DSN=x', command: 'select 1' }, name: 'Q', list: true, ...result(6) });
		sheet!.addConditionalFormat([{ firstRow: 2, lastRow: 7, firstCol: 1, lastCol: 2 }], [{ type: 'expression', formula1: 'B3>MAX($C$3:$C$8)' }]);
		sheet!.refreshQueryTable('Q', { ...result(4), overwrite: true });
		const [format] = parseXls(created.serialize()).workbook.sheets[0]!.conditionalFormats!;
		expect(format!.ranges).toEqual([{ firstRow: 2, lastRow: 5, firstCol: 1, lastCol: 2 }]);
		expect(format!.rules[0]!.formula1).toBe('B3>MAX($C$3:$C$6)');
	});

	it('are given to thousands of new rows at once', () => {
		const created = createXls();
		const [sheet] = created.sheets;
		sheet!.addQueryTable({ row: 1, col: 1, source: { type: 'web', url: 'https://example.com/' }, name: 'Q', ...result(10) });
		sheet!.addConditionalFormat([{ firstRow: 2, lastRow: 11, firstCol: 1, lastCol: 2 }], [{ type: 'expression', formula1: 'B3>5' }]);
		// Cell by cell this took half a minute.
		sheet!.refreshQueryTable('Q', { ...result(16_000), overwrite: true });
		const { conditionalFormats } = parseXls(created.serialize()).workbook.sheets[0]!;
		expect(conditionalFormats!.map(({ ranges }) => ranges)).toEqual([[{ firstRow: 2, lastRow: 16_001, firstCol: 1, lastCol: 2 }]]);
	});

	it('give new rows the format that two in turns would continue with', () => {
		const created = createXls();
		const [sheet] = created.sheets;
		sheet!.addQueryTable({ row: 1, col: 1, source: { type: 'web', url: 'https://example.com/' }, name: 'Q', ...result(3) });
		for (const row of [1, 3]) sheet!.cell(row, 1).setStyle({ font: { bold: true } });
		sheet!.refreshQueryTable('Q', result(5));
		// Rows 2 and 4 are bold and the last one is not in turn; the new ones follow row 3.
		expect([5, 6].map((row) => sheet!.cell(row, 1).style?.font?.bold ?? false)).toEqual([false, false]);
	});
});
