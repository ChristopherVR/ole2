import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsWorkbook } from '../src/types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-details.xls', import.meta.url)));

/** Every cell of a table with its value, number format, alignment and borders. */
const cells = ({ sheets, xfs }: XlsWorkbook, tab: number): string[] =>
	sheets[tab]!.cells
		.map(({ row, col, value, xf }) => {
			const { numFmt, alignment, border } = xfs[xf]!;
			const shown = typeof value === 'number' ? Number(value.toPrecision(12)) : value;
			return { at: row * 256 + col, text: `${row},${col} ${JSON.stringify([shown, numFmt, alignment.horizontal, alignment.vertical, alignment.indent ?? 0, border])}` };
		})
		.sort((a, b) => a.at - b.at)
		.map(({ text }) => text);

describe('pivot tables whose settings bear on each other', () => {
	it('lays out every table as Excel did', () => {
		const document = parseXls(input);
		const before = document.workbook;
		expect(before.sheets).toHaveLength(37);
		before.sheets.slice(1).forEach(({ pivotTables }, i) => document.sheets[i + 1]!.refreshPivotTable(pivotTables![0]!.name));
		const after = document.workbook;
		after.sheets.slice(1).forEach((sheet, i) => {
			expect(cells(after, i + 1), sheet.name).toEqual(cells(before, i + 1));
			expect(sheet.merges, sheet.name).toEqual(expect.arrayContaining([...before.sheets[i + 1]!.merges]));
			expect(sheet.pivotTables, sheet.name).toEqual(before.sheets[i + 1]!.pivotTables);
		});
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	}, 60_000);
});
