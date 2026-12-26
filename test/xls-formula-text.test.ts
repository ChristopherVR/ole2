import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsCalculationOptions, type XlsCellValue } from '../src/index.js';
import { isBare, quoteBookSheet, quoteSheetName } from '../src/legacy-excel-sheet-quote.js';

const fixture = (name: string): Buffer => readFileSync(new URL(`./fixtures/xls/${name}`, import.meta.url));
const measured = JSON.parse(fixture('workbook-formula-text.json').toString('utf8')) as Record<'opened' | 'closed', [XlsCellValue, string][]> & { folder: string };
const path = `${measured.folder}Text.xls`;
const [TEXTS, CELLS, LINKS] = [6, 7, 9];

/** Values of a column after a calculation, by formula; formulas that keep their stored result give the reason. */
function column(options: XlsCalculationOptions, col: number): { formula: string; stored: XlsCellValue; value: XlsCellValue | { reason: string } }[] {
	const document = parseXls(fixture('workbook-formula-text.xls'));
	const sheet = document.workbook.sheets.findIndex(({ name }) => name === 'Sheet1');
	const cells = (): readonly { row: number; col: number; value: XlsCellValue; formula?: string }[] => document.workbook.sheets[sheet]!.cells.filter((cell) => cell.col === col && cell.formula !== undefined) as never;
	const before = cells();
	const { uncalculated } = document.recalculate(options);
	return cells().map(({ row, value, formula }, i) => {
		const open = uncalculated.find((item) => item.sheet === sheet && item.row === row && item.col === col);
		return { formula: formula!, stored: before[i]!.value, value: open ? { reason: open.reason } : value };
	});
}

describe('text of formulas and what is known about cells', () => {
	it('writes formulas as Excel shows them, with its marks for single values', () => {
		const texts = column({ path }, TEXTS);
		expect(texts.length).toBeGreaterThan(200);
		expect(texts.map(({ value }) => value)).toEqual(texts.map(({ stored }) => stored));
		expect(texts.filter(({ value }) => String(value).includes('@')).length).toBeGreaterThan(80);
	});

	it('tells about the selected cell, the window and the file', () => {
		const cells = column({ path }, CELLS);
		expect(cells.map(({ value }) => value)).toEqual(cells.map(({ stored }) => stored));
		expect(cells.slice(0, 8).map(({ value }) => value)).toEqual([
			`${measured.folder}[Text.xls]Sheet1`, `${measured.folder}[Text.xls]Sheet1`, `${measured.folder}[Text.xls]Sheet2`,
			'$C$3', '$B$3', '[Text.xls]Sheet2!$A$1', "'[Text.xls]My sheet'!$B$2", '[Text.xls]名前!$A$1',
		]);
		const reasons = column({}, CELLS).map(({ value }) => (value as { reason?: string }).reason);
		expect(reasons.slice(0, 9)).toEqual(['file-name', 'file-name', 'file-name', undefined, undefined, 'file-name', 'file-name', 'file-name', undefined]);
		// What the caller says goes first, and a workbook that was not saved has no path.
		expect(column({ path, resolver: ({ name }) => (name === 'INFO' ? 9 : undefined) }, CELLS).filter(({ formula }) => /numfile|origin/.test(formula)).map(({ value }) => value)).toEqual([9, 9]);
		expect(column({ path: 'Book1' }, CELLS)[5]!.value).toBe('[Book1]Sheet2!$A$1');
		expect(column({ path: 'Book1' }, CELLS)[0]!.value).toEqual({ reason: 'file-name' });
		expect(column({ path: 'https://example.com/a/Text.xls' }, CELLS)[0]!.value).toBe('https://example.com/a/[Text.xls]Sheet1');
		for (const wrong of ['', 'C:\\data\\', 'a[1].xls', 5]) expect(() => createXls().recalculate({ path: wrong as string })).toThrow('invalid-calculation-options');
	});

	it('tells about cells of another workbook only while it is open', () => {
		const source = parseXls(fixture('workbook-formula-text-source.xls')).workbook;
		const closed = column({ path }, LINKS);
		const opened = column({ path, externalWorkbook: () => source }, LINKS);
		expect(closed.map(({ value }) => value)).toEqual(measured.closed.map(([value]) => value));
		expect(opened.map(({ value }) => value)).toEqual(measured.opened.map(([value]) => value));
		expect(column({ path }, LINKS + 1).map(({ value }) => value)).toEqual(measured.closed.map(([, text]) => text));
		expect(column({ path, externalWorkbook: () => source }, LINKS + 1).map(({ value }) => value)).toEqual(measured.opened.map(([, text]) => text));
		// The file keeps the link relative to its own folder, which nobody gave here.
		expect(column({}, LINKS + 1)[0]!.value).toEqual({ reason: 'folder-of-linked-workbook' });
		// A formula that could need marks is not guessed, and values alone say nothing about formats.
		const cells = [{ row: 0, col: 0, value: 6, formula: 'INDEX(B1:B9,C1)' }];
		const bare = column({ path, externalWorkbook: () => ({ sheets: [{ name: 'Q', cells }] }) }, LINKS);
		expect(bare[0]!.value).toEqual({ reason: 'formula-text-of-other-workbook' });
		expect(bare.find(({ formula }) => formula.includes('"format"'))!.value).toEqual({ reason: 'cell-information' });
	});

	it('follows the reference style of the workbook', () => {
		const made = createXls();
		made.sheets[0]!.setFormula(3, 2, 'SUM(A1:$B$2)');
		made.sheets[0]!.setFormula(4, 2, 'FORMULATEXT(C4)&CELL("address",B1)&INFO("origin")&CELL("address")');
		const bytes = Buffer.from(made.getBytes());
		const mode = Buffer.from([0x0f, 0, 2, 0, 1, 0]);
		expect(bytes.indexOf(mode)).toBeGreaterThan(0);
		const read = (): XlsCellValue => {
			const document = parseXls(bytes);
			expect(document.recalculate().uncalculated).toEqual([]);
			return document.sheets[0]!.cell(4, 2).value;
		};
		expect(read()).toBe('=SUM(A1:$B$2)$B$1$A:$A$1$A$1');
		for (let at = bytes.indexOf(mode); at >= 0; at = bytes.indexOf(mode)) bytes[at + 4] = 0;
		expect(read()).toBe('=SUM(R[-3]C[-2]:R2C2)R1C2$A:R1C1R1C1');
	});

	it('puts names in quotes where Excel does', () => {
		for (const name of ['Über', '名前', 'a€b', 'a…b', 'XFE1', 'R0', 'C1.5', 'R5.', 'a　b', '「a」', 'x_1.2', 'ABCD1', 'Rate']) expect([name, quoteSheetName(name)]).toEqual([name, name]);
		for (const name of ['a b', 'A1', 'XFD1048576', 'R', 'c', 'RC5', 'R1C1a', 'c5a', 'true', '2020', '.a', 'a-b', "it's", 'a\u00a0b', 'a»b', 'a£b']) expect(quoteSheetName(name)).toBe(`'${name.replace("'", "''")}'`);
		expect([quoteBookSheet('', '2020.xls', 'A1'), quoteBookSheet('', 'a-b.xls', 'One'), quoteBookSheet('', 'a.xls', '1'), quoteBookSheet('C:\\', 'a.xls', 'One')]).toEqual(['[2020.xls]A1', "'[a-b.xls]One'", "'[a.xls]1'", "'C:\\[a.xls]One'"]);
		let bare = 0;
		for (let code = 0x80; code < 0x10000; code++) if ((code < 0xd800 || code > 0xdfff) && isBare(String.fromCharCode(code))) bare++;
		expect(bare).toBe(0x10000 - 0x80 - 0x800 - 3996);
		// Formulas can be entered as they are shown.
		const document = createXls();
		document.addSheet('Next');
		for (const name of ['Über', '名前', 'a€b', 'a　b', 'c5a', 'XFE1']) {
			document.renameSheet(1, name);
			const formula = `${quoteSheetName(name)}!B2`;
			document.sheets[0]!.setFormula(0, 0, formula);
			expect(document.workbook.sheets[0]!.cells[0]!.formula).toBe(formula);
		}
	});
});
