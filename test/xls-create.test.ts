import { describe, expect, it } from 'vitest';
import { createXls, identifyLegacyOffice, parseOle2, parseXls } from '../src/index.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

describe('createXls', () => {
	it('creates an unchanged document with one empty worksheet', () => {
		const document = createXls();
		expect([document.kind, document.dirty, document.revision]).toEqual(['xls', false, 0]);
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(identifyLegacyOffice(bytes)).toMatchObject({ format: 'xls' });
		expect(parseOle2(bytes).kind).toBe('xls');
		const { workbook } = parseXls(bytes);
		expect(workbook.sheets).toHaveLength(1);
		expect(workbook.sheets[0]).toMatchObject({
			name: 'Sheet1',
			kind: 'worksheet',
			state: 'visible',
			cells: [],
			view: { selected: true, showGridLines: true },
			unsupported: [],
		});
		expect(workbook).toMatchObject({ activeSheet: 0, date1904: false, unsupported: [], names: [] });
		expect(workbook.fonts[0]).toMatchObject({ name: 'Arial', size: 10, bold: false });
		expect(workbook.xfs[15]).toMatchObject({ isStyle: false, numFmt: 'General', font: 0 });
	});

	it('names several sheets in tab order and selects the first', () => {
		const document = createXls({ sheets: ['Daten', '日本', 'Third'], date1904: true });
		expect(document.revision).toBe(0);
		const { workbook } = parseXls(document.serialize());
		expect(workbook.sheets.map((sheet) => sheet.name)).toEqual(['Daten', '日本', 'Third']);
		expect(workbook.sheets.map((sheet) => sheet.view.selected)).toEqual([true, false, false]);
		expect([workbook.date1904, workbook.activeSheet]).toEqual([true, 0]);
	});

	it('is filled through the document model', () => {
		const document = createXls({ sheets: ['Orders', 'Settings'] });
		const [orders, settings] = document.sheets;
		const range = { firstRow: 1, lastRow: 2, firstCol: 1, lastCol: 1 };
		orders!.setCells([
			{ row: 0, col: 0, value: 'Item' },
			{ row: 1, col: 0, value: 'Ünïcode 日本' },
			{ row: 1, col: 1, value: 12.5 },
			{ row: 2, col: 1, value: 7 },
			{ row: 65535, col: 255, value: true },
		]);
		settings!.setCell(0, 0, 0.2);
		document.defineName('Rate', 'Settings!$A$1');
		orders!.setFormula(3, 1, 'SUM(B2:B3)*Rate', 3.9);
		orders!.cell(0, 0).setStyle({ font: { bold: true, color: { rgb: '1F4E79' } } });
		orders!.cell(1, 1).setStyle({ numFmt: '#,##0.00' });
		orders!.setColumns(0, 0, { width: 24 });
		orders!.mergeCells({ firstRow: 5, lastRow: 6, firstCol: 0, lastCol: 1 });
		orders!.setComment(1, 1, { text: 'note' });
		orders!.addDataValidation([range], { type: 'decimal', operator: 'greaterThan', formula1: '0' });
		orders!.addConditionalFormat([range], [
			{ type: 'cellIs', operator: 'greaterThan', formula1: '10', style: { font: { bold: true } } },
		]);
		document.addSheet('Notes', 0);
		document.documentProperties.setBuiltIn('title', 'Made here');
		orders!.setCell(4, 0, 'after the property');
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		const saved = parseXls(bytes);
		expect(saved.workbook).toEqual(document.workbook);
		expect(saved.sheets.map((sheet) => sheet.name)).toEqual(['Notes', 'Orders', 'Settings']);
		expect(saved.sheets[1]!.cell(3, 1).snapshot).toMatchObject({
			formula: 'SUM(B2:B3)*Rate',
			value: 3.9,
		});
		expect(saved.sheets[1]!.cell(0, 0).style).toMatchObject({ isStyle: false });
		expect(saved.documentProperties.builtIn.title).toBe('Made here');
	});

	it('starts shapes from the row height of the default font', () => {
		const document = createXls({ defaultFont: { name: 'Calibri', size: 11 }, sheets: ['A', 'B'] });
		checkXlsPointers(document.serialize());
		expect(document.workbook.fonts.every(({ name, size }) => name === 'Calibri' && size === 11)).toBe(true);
		// Excel makes rows of Calibri 11 fifteen points high.
		const picture = document.sheets[1]!.insertShape('rectangle', { row: 2, col: 0 });
		expect(picture.bounds!.top).toBe(30);
	});

	it('takes another default font', () => {
		const document = createXls({ sheets: ['A', 'B'], defaultFont: { name: 'Calibri', size: 11 } });
		expect(document.dirty).toBe(false);
		document.sheets[1]!.setCell(0, 0, 'x');
		const { workbook } = parseXls(document.serialize());
		expect(workbook.fonts.slice(0, 4).map(({ name, size }) => [name, size])).toEqual(
			Array.from({ length: 4 }, () => ['Calibri', 11]),
		);
		expect(workbook.sheets.map(({ defaultRowHeight }) => defaultRowHeight)).toEqual([15, 15]);
		for (const defaultFont of [{ name: '', size: 10 }, { size: 0 }, { size: 410 }, { size: Number.NaN }, { name: 'x'.repeat(32), size: 10 }, null as never])
			expect(() => createXls({ defaultFont })).toThrow('invalid-default-font');
	});

	it('takes colours for the palette', () => {
		const document = createXls({ palette: ['102030', undefined, 'abcdef'], sheets: ['A', 'B'] });
		document.sheets[1]!.setCell(0, 0, 1);
		document.sheets[1]!.cell(0, 0).setStyle({ fill: { pattern: 'solid', fg: { index: 8 } }, font: { color: { rgb: 'ABCDEF' } } });
		const { palette, xfs, fonts, sheets } = parseXls(document.serialize()).workbook;
		expect(palette).toHaveLength(64);
		expect(palette.slice(8, 12)).toEqual(['102030', 'FFFFFF', 'ABCDEF', '00FF00']);
		const xf = xfs[sheets[1]!.cells[0]!.xf]!;
		expect(xf.fill.fg).toMatchObject({ index: 8, rgb: '102030' });
		expect(fonts[xf.font]!.color).toMatchObject({ index: 10, rgb: 'ABCDEF' });
		expect(createXls().workbook.palette.slice(8, 11)).toEqual(['000000', 'FFFFFF', 'FF0000']);
		for (const palette of [['12345'], ['#102030'], new Array<string>(57).fill('000000'), 'FF0000' as never, [5 as never]]) expect(() => createXls({ palette })).toThrow('invalid-palette');
	});

	it('refuses sheet lists Excel cannot open', () => {
		expect(() => createXls({ sheets: [] })).toThrow('sheet-required');
		expect(() => createXls({ sheets: ['a/b'] })).toThrow('invalid-sheet-name');
		expect(() => createXls({ sheets: ['Same', 'same'] })).toThrow('duplicate-sheet-name');
	});
});
