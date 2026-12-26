import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, encryptOfficeDocument, readOfficeEncryption, parseXls, UnsupportedOle2EditError, type XlsSheetNode } from '../src/index.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const png = load('doc/objects-input-a.png');

/** Features that were written separately and share the workbook model. */
describe('XLS features used together', () => {
	it('copies a sheet with a pivot table and changes the source of the copy', () => {
		const document = parseXls(load('xls/workbook-pivots.xls'));
		const index = document.workbook.sheets.findIndex((sheet) => sheet.pivotTables?.length);
		const before = document.workbook.sheets[index]!.pivotTables!;
		document.sheets[index]!.copy('Copied');
		const copied = parseXls(document.serialize()).workbook.sheets[index + 1]!;
		expect(copied.name).toBe('Copied');
		expect(copied.pivotTables).toStrictEqual(before);
	});

	it('keeps charts, pictures and visual rules when it calculates, copies and changes properties', () => {
		const document = createXls({ sheets: ['Data', 'Report'] }), [data, report] = document.sheets as [XlsSheetNode, XlsSheetNode];
		[3, 9, 6].forEach((value, row) => data!.setCell(row, 0, value));
		data!.setCell(3, 0, 0);
		data!.cell(3, 0).formula = '=SUM(A1:A3)';
		data!.addConditionalFormat([{ firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 0 }], [{ type: 'colorScale', colorScale: [{ at: { type: 'min' }, color: { rgb: 'FF0000' } }, { at: { type: 'max' }, color: { rgb: '00FF00' } }] }]);
		report!.insertChart({ type: 'column', series: [{ values: 'Data!$A$1:$A$3' }] }, { row: 0, col: 0 });
		report!.insertPicture(png, { row: 20, col: 0 });
		report!.insertControl('spinner', { row: 30, col: 0, linkedCell: 'Data!$A$2', value: 9 });
		report!.insertOleObject({ row: 34, col: 0, data: Uint8Array.of(7), fileName: 'a.bin', preview: png });
		document.documentProperties.setBuiltIn('title', 'Combined');
		expect(document.recalculate().uncalculated).toStrictEqual([]);
		report!.copy();
		data!.copy();
		const again = parseXls(document.serialize());
		expect(again.sheets.map((sheet) => sheet.name)).toStrictEqual(['Data', 'Data (2)', 'Report', 'Report (2)']);
		expect([0, 1].map((index) => again.sheets[index]!.cell(3, 0).value)).toStrictEqual([18, 18]);
		expect([0, 1].map((index) => again.workbook.sheets[index]!.conditionalFormats[0]!.rules[0]!.type)).toStrictEqual(['colorScale', 'colorScale']);
		expect([2, 3].map((index) => [again.sheets[index]!.charts.length, again.sheets[index]!.pictures.length])).toStrictEqual([[1, 1], [1, 1]]);
		expect([2, 3].map((index) => [again.sheets[index]!.controls[0]!.snapshot.linkedCell, again.sheets[index]!.oleObjects[0]!.file!.data[0]])).toStrictEqual([['Data!$A$2', 7], ['Data!$A$2', 7]]);
		expect(again.documentProperties.builtIn.title).toBe('Combined');
	});

	it('copies and protects a sheet with shapes in a chart, controls and links', () => {
		const document = createXls({ sheets: ['Data'] }), [data] = document.sheets as [XlsSheetNode];
		[3, 9, 6].forEach((value, row) => data.setCell(row, 0, value));
		const chart = data.insertChart({ type: 'column', series: [{ values: 'Data!$A$1:$A$3' }] }, { row: 5, col: 0 });
		chart.insertShape('textBox', { left: 10, top: 10, width: 60, height: 20, text: 'Peak' });
		data.insertActiveX('comboBox', { row: 30, col: 0, text: '9', listRange: 'A1:A3', linkedCell: 'B1' });
		data.insertOleObject({ row: 34, col: 0, path: 'C:\\data\\a.xls', preview: png });
		data.insertControl('spinner', { row: 40, col: 0, linkedCell: 'B2', value: 4 });
		data.copy();
		const again = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		for (const sheet of again.sheets) {
			expect(sheet.charts[0]!.shapes.map((shape) => shape.text)).toStrictEqual(['Peak']);
			expect(sheet.oleObjects.map((item) => item.control?.text ?? item.path)).toStrictEqual(['9', 'C:\\data\\a.xls']);
			expect(sheet.controls[0]!.snapshot.linkedCell).toBe('$B$2');
		}
	});

	it('follows names and sheets in the values of visual rules', () => {
		const document = createXls({ sheets: ['Data', 'Other', 'Last'] }), [data] = document.sheets as [XlsSheetNode];
		const at = (formula: string) => ({ type: 'formula' as const, formula }), color = { rgb: '336699' };
		document.defineName('First', '=Data!$A$1');
		document.defineName('Low', '=Data!$B$1');
		document.defineName('High', '=Data!$B$2');
		const range = (col: number) => [{ firstRow: 0, lastRow: 4, firstCol: col, lastCol: col }];
		data.addConditionalFormat(range(0), [{ type: 'colorScale', colorScale: [{ at: at('Low'), color }, { at: { type: 'percentile', value: 50 }, color }, { at: at('High'), color }] }]);
		data.addConditionalFormat(range(1), [{ type: 'dataBar', dataBar: { color, min: at('Low'), max: at('High') } }]);
		data.addConditionalFormat(range(2), [{ type: 'iconSet', iconSet: { icons: '3Arrows', thresholds: [{ at: at('Low'), orEqual: true }, { at: at('High'), orEqual: false }] } }]);
		const values = (sheet: number) => JSON.stringify(parseXls(document.serialize()).workbook.sheets[sheet]!.conditionalFormats).match(/"formula":"[^"]*"/gu)!.map((text) => text.slice(11, -1));
		expect(values(0)).toStrictEqual(['Low', 'High', 'Low', 'High', 'Low', 'High']);
		expect(() => document.removeName('Low')).toThrow('name-in-use');
		document.removeName('First'); // moves the names behind it
		document.sheets[1]!.remove();
		expect(values(0)).toStrictEqual(['Low', 'High', 'Low', 'High', 'Low', 'High']);
		data.copy();
		expect(values(1)).toStrictEqual(['Low', 'High', 'Low', 'High', 'Low', 'High']);
	});

	it('keeps pivot tables, comment boxes, named rules and links apart in one protected file', () => {
		const document = createXls({ sheets: ['Data', 'Report'], defaultFont: { name: 'Calibri', size: 11 } });
		const [data, report] = document.sheets as [XlsSheetNode, XlsSheetNode];
		const rows = [['Kind', 'Qty', 'Cost'], ['a', 5, 2], ['b', 15, 3], ['a', 25, 4]];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		data.setCell(4, 1, 0);
		data.cell(4, 1).formula = '=SUM(B2:B4)';
		data.setComment(0, 0, { text: 'Look', box: { shape: 'ellipse', pattern: 'trellis', line: { width: 2 } } });
		data.addConditionalFormat([{ firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 1 }], [{ type: 'expression', preset: 'aboveAverage', style: { font: { bold: true } } }]);
		// The page field adds a drop-down, the picture shares the picture store with the pattern.
		report.insertPicture(png, { row: 30, col: 0 });
		report.addPivotTable({
			name: 'P',
			row: 4,
			col: 0,
			source: { sheet: 'Data', range: { firstRow: 0, lastRow: 3, firstCol: 0, lastCol: 2 } },
			pages: ['Kind'],
			rows: ['Qty'],
			fields: { Qty: { group: { every: 10, start: 0, end: 30 } } },
			calculatedFields: { Margin: 'Qty-Cost' },
			values: [{ field: 'Margin' }],
		});
		data.setCell(4, 2, 0);
		data.cell(4, 2).formula = '=GETPIVOTDATA("Margin",Report!A5)';
		expect(document.recalculate().uncalculated).toStrictEqual([]);
		expect([1, 2].map((col) => data.cell(4, col).value)).toStrictEqual([45, 36]);
		data.setComment(0, 0, { box: { pattern: null } });
		const opened = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.workbook.sheets).toStrictEqual(document.workbook.sheets);
		expect(opened.sheets[1]!.pictures).toHaveLength(1);
		opened.sheets[1]!.refreshPivotTable('P');
		expect(opened.workbook.sheets[1]!.cells).toStrictEqual(document.workbook.sheets[1]!.cells);
	});

	it('upgrades a protected Excel 95 workbook and keeps it protected', () => {
		const password = 'Test-Pass-1';
		const document = parseXls(encryptOfficeDocument(load('xls/workbook-biff5.xls'), password, { scheme: 'xor' }), { password });
		document.upgradeToBiff8();
		document.sheets[0]!.setCell(50, 0, 'edited');
		// Notes became comments, which are drawings; Excel rejects those under the old scheme and
		// changes the scheme when it saves.
		expect(() => document.serialize({ scheme: 'xor' })).toThrow(UnsupportedOle2EditError);
		const saved = document.serialize();
		expect(readOfficeEncryption(saved)).toMatchObject({ scheme: 'rc4-cryptoapi', keyBits: 128 });
		expect(() => parseXls(saved)).toThrow('password');
		const again = parseXls(saved, { password });
		expect([again.workbook.biffVersion, again.sheets[0]!.cell(50, 0).value]).toStrictEqual([8, 'edited']);
		again.sheets[0]!.insertPicture(png, { row: 60, col: 0 });
		expect(parseXls(again.serialize(), { password }).sheets[0]!.pictures).toHaveLength(1);
	});
});
