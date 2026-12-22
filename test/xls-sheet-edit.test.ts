import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (path = 'xls/workbook-editing.xls'): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url))));
const names = (document: XlsDocument): string[] => document.sheets.map((sheet) => sheet.name);

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	const sheets = [...document.sheets];
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect(document.sheets).toEqual(sheets);
}

describe('XLS sheet list edits', () => {
	it('moves tabs and keeps formulas, names and handles on their sheets', { timeout: 30_000 }, () => {
		const document = load();
		const [formulas, lists, data, extras, pivot] = document.sheets;
		const cells = formulas!.snapshot.cells;
		formulas!.move(3);
		lists!.move(4);
		expect(names(document)).toEqual(['Data', 'Extras', 'Formulas', 'Pivot', 'Lists']);
		expect([data, extras, formulas, pivot, lists].map((sheet) => sheet!.index)).toEqual([
			0, 1, 2, 3, 4,
		]);
		const saved = reopen(document);
		expect(saved.sheets[2]!.snapshot.cells).toEqual(cells);
		expect(saved.sheets[2]!.cell(0, 9).formula).toBe('Lists!A1&Local');
		const local = saved.workbook.names.filter((name) => name.name === 'Local');
		expect(local.map((name) => [name.localSheet, name.formula]).sort()).toEqual([
			[0, 'Data!$B$2'],
			[2, 'Formulas!$A$2'],
		]);
		refuses(document, () => formulas!.move(5), 'invalid-sheet-position');
		refuses(document, () => document.moveSheet(9, 0), 'sheet');
	});

	it('adds worksheets that can be edited like others', { timeout: 30_000 }, () => {
		const document = load();
		const cell = document.sheets[0]!.cell(0, 9);
		const added = document.addSheet('Neu 日本', 0);
		expect(added.index).toBe(0);
		expect(cell.sheetIndex).toBe(1);
		added.setFormula(3, 3, "SUM(Data!B2:B4)&'Neu 日本'!A1");
		added.setCell(0, 0, 'x');
		added.setColumns(0, 0, { width: 30 });
		added.setRow(9, { hidden: true });
		added.mergeCells({ firstRow: 5, lastRow: 6, firstCol: 0, lastCol: 1 });
		added.setHyperlink({ firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0 }, { location: 'Data!A1' });
		const last = document.addSheet('Last');
		expect(last.index).toBe(6);
		cell.formula = "'Neu 日本'!A1&Last!A1";
		const saved = reopen(document);
		expect(saved.sheets[1]!.cell(0, 9).formula).toBe("'Neu 日本'!A1&Last!A1");
		expect(saved.sheets[0]!.cell(3, 3).formula).toBe("SUM(Data!B2:B4)&'Neu 日本'!A1");
		refuses(document, () => document.addSheet('last'), 'duplicate-sheet-name');
		refuses(document, () => document.addSheet('a:b'), 'invalid-sheet-name');
		refuses(document, () => document.addSheet('Ok', 99), 'invalid-sheet-position');
	});

	it('removes sheets and turns references to them into #REF!', () => {
		const document = load();
		const [formulas, lists, data] = document.sheets;
		const cell = lists!.cell(0, 0);
		lists!.remove();
		expect(names(document)).toEqual(['Formulas', 'Data', 'Extras', 'Pivot']);
		expect([lists!.index, data!.index]).toEqual([-1, 1]);
		expect(() => cell.value).toThrow('sheet-not-found');
		expect(() => lists!.name).toThrow('sheet-not-found');
		const saved = reopen(document);
		expect(saved.sheets[0]!.cell(0, 9).formula).toBe('#REF!A1&Local');
		expect(saved.sheets[0]!.cell(1, 9).formula).toBe('SUM(Data!B2:B4)');
		expect(saved.workbook.names.find((name) => name.name === 'Colours')?.formula).toBe(
			'#REF!$A$1:$A$4',
		);
		// Formulas on another sheet use the local name of `Data`.
		refuses(document, () => data!.remove(), 'name-in-use');
		formulas!.setCell(2, 9, 1);
		data!.remove();
		expect(reopen(document).workbook.names.filter((name) => name.name === 'Local')).toHaveLength(1);
	});

	it('refuses to remove the last visible sheet or a sheet of a VBA project', () => {
		const document = load('xls/workbook-features.xls');
		document.sheets[0]!.remove();
		refuses(document, () => document.sheets[0]!.remove(), 'last-visible-sheet');
		const macros = load('vba/excel-modules.xls');
		refuses(macros, () => macros.sheets[0]!.remove(), 'vba-project');
	});
});
