import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { decodeBookPath, encodeBookPath } from '../src/legacy-excel-external-books.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name = 'editing'): XlsDocument =>
	parseXls(
		new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-${name}.xls`, import.meta.url))),
	);

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

describe('formulas that refer to other workbooks', () => {
	it('encodes paths as Excel does', () => {
		for (const [path, raw] of [
			['Book.xls', '\u0001Book.xls'],
			['sub\\Book.xls', '\u0001sub\u0003Book.xls'],
			['C:\\data\\Book.xls', '\u0001\u0001Cdata\u0003Book.xls'],
			['\\\\server\\share\\Book.xls', '\u0001\u0001@server\u0003share\u0003Book.xls'],
			['\\a\\Book.xls', '\u0001\u0002a\u0003Book.xls'],
			['http://example.com/Book.xls', '\u0001\u0005\u001bhttp://example.com/Book.xls'],
		] as const) {
			expect(encodeBookPath(path)).toBe(raw);
			expect(decodeBookPath(raw)).toBe(path);
		}
		// A DDE link names a program and a topic.
		expect(decodeBookPath('Program\u0003Topic')).toBeUndefined();
		for (const path of ['', '..\\Book.xls', 'a\\\\b.xls', 'C:Book.xls', 'a*.xls', 'x'.repeat(256)])
			expect(() => encodeBookPath(path)).toThrow('invalid-external-path');
	});

	it.each(['editing', '1904'])('writes, caches and calculates them in workbook-%s', (name) => {
		const document = load(name);
		const sheet = document.sheets[0]!;
		const formulas = [
			"'[Prices.xls]Price list'!B2*2",
			"SUM('[Prices.xls]Price list'!B1:B3)",
			"'C:\\data\\[Rates.xls]One'!$A$1",
			"[Prices.xls]Second!A1&\"x\"",
			"COUNTIF('[Prices.xls]Price list'!B1:B3,1)",
		];
		const text = (formula: string) => formula.replace("'C:\\data\\[Rates.xls]One'", '[Rates.xls]One');
		formulas.forEach((formula, i) => sheet.setFormula(40 + i, 5, formula));
		expect(formulas.map((_, i) => sheet.cell(40 + i, 5).formula)).toEqual(formulas.map(text));
		expect(document.workbook.externalBooks).toEqual([
			{ path: 'Prices.xls', sheets: [{ name: 'Price list' }, { name: 'Second' }] },
			{ path: 'C:\\data\\Rates.xls', sheets: [{ name: 'One' }] },
		]);
		const own = ({ row, col }: { row: number; col: number }) => col === 5 && row >= 40;
		expect(document.recalculate().uncalculated.filter(own)).toHaveLength(5);

		const cells = [
			{ row: 0, col: 1, value: 1 },
			{ row: 1, col: 1, value: 2.5 },
			{ row: 1, col: 2, value: 'ü日本' },
			{ row: 1, col: 4, value: { error: '#N/A' as const } },
			{ row: 2, col: 1, value: true },
		];
		document.setExternalCells('Prices.xls', 'Second', [{ row: 0, col: 0, value: 'old' }]);
		document.setExternalCells('prices.xls', 'price list', [...cells].reverse());
		document.setExternalCells('Prices.xls', 'Second', [{ row: 0, col: 0, value: 'new' }]);
		document.setExternalCells('Rates.xls', 'One', []);
		expect(document.workbook.externalBooks).toEqual([
			{
				path: 'Prices.xls',
				sheets: [
					{ name: 'Price list', cells },
					{ name: 'Second', cells: [{ row: 0, col: 0, value: 'new' }] },
				],
			},
			{ path: 'C:\\data\\Rates.xls', sheets: [{ name: 'One', cells: [] }] },
		]);
		expect(document.recalculate().uncalculated.filter(own)).toEqual([]);
		// As in Excel, COUNTIF does not read closed workbooks.
		expect(formulas.map((_, i) => sheet.cell(40 + i, 5).value)).toEqual([
			5,
			3.5,
			0,
			'newx',
			{ error: '#VALUE!' },
		]);
		reopen(document).sheets[0]!.setFormula(50, 5, '[Prices.xls]Second!B2');
		// A cache of many cells takes several records.
		const wide = Array.from({ length: 600 }, (_, i) => ({
			row: i >> 8,
			col: i & 255,
			value: 'x'.repeat(100),
		}));
		document.setExternalCells('Big.xls', 'S', wide);
		expect(document.workbook.externalBooks!.at(-1)!.sheets[0]!.cells).toEqual(wide);
		reopen(document);
	});

	it('writes and calculates names of other workbooks', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		expect(() => sheet.setFormula(40, 5, 'SUM(Prices.xls!Total)')).toThrow('formula-unknown-name');
		document.setExternalName('C:\\data\\Prices.xls', 'Total', 'List!$B$1:$B$3');
		document.setExternalName('Prices.xls', 'Rate', 'Rates!A2', { sheet: 'List' });
		document.setExternalCells('Prices.xls', 'List', [1, 2, 4].map((value, row) => ({ row, col: 1, value })));
		document.setExternalCells('Prices.xls', 'Rates', [{ row: 1, col: 0, value: 0.5 }]);
		const formulas: [string, string, number][] = [
			['SUM(Prices.xls!Total)', 'SUM(Prices.xls!Total)', 7],
			["SUM('C:\\data\\Prices.xls'!total)*2", 'SUM(Prices.xls!Total)*2', 14],
			['[Prices.xls]List!Rate+1', '[Prices.xls]List!Rate+1', 1.5],
		];
		formulas.forEach(([formula], i) => sheet.setFormula(40 + i, 5, formula));
		const check = (item: XlsDocument): void => {
			expect(item.recalculate().uncalculated.filter(({ row }) => row >= 40)).toEqual([]);
			const cells = formulas.map((_, i) => item.sheets[0]!.cell(40 + i, 5));
			expect(cells.map(({ formula, value }) => [formula, value])).toEqual(formulas.map(([, text, value]) => [text, value]));
			expect(item.workbook.externalBooks![0]!.names).toEqual([
				{ name: 'Total', refersTo: { sheet: 'List', range: { firstRow: 0, lastRow: 2, firstCol: 1, lastCol: 1 } } },
				{ name: 'Rate', sheet: 'List', refersTo: { sheet: 'Rates', range: { firstRow: 1, lastRow: 1, firstCol: 0, lastCol: 0 } } },
			]);
		};
		check(document);
		const next = reopen(document);
		check(next);
		// The text of a formula can be written back.
		next.sheets[0]!.setFormula(50, 5, next.sheets[0]!.cell(42, 5).formula!);
		next.setExternalName('Prices.xls', 'total', 'List!B1:B2');
		next.recalculate();
		expect(next.sheets[0]!.cell(40, 5).value).toBe(3);
		expect(reopen(next).workbook.externalBooks![0]!.names).toHaveLength(2);
		const before = next.serialize();
		for (const [name, target] of [['A1', 'List!B1'], ['x', 'B1'], ['x', '1+1'], ['x', 'A:B!C1'], ['x', '[a.xls]S!B1']] as const)
			expect(() => next.setExternalName('Prices.xls', name, target)).toThrow();
		expect(next.serialize()).toEqual(before);
	});

	it('refuses what it cannot store', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		const before = document.serialize();
		for (const formula of ["'[a.xls]'!A1", '[a.xls]S!Name', "'..\\[a.xls]S'!A1", '[a.xls', "'[a]b[c]S'!A1"])
			expect(() => sheet.setFormula(0, 0, formula)).toThrow();
		for (const [path, name, cells] of [
			['a.xls', '', []],
			['a.xls', 'a:b', []],
			['a.xls', 'S', [{ row: 70000, col: 0, value: 1 }]],
			['a.xls', 'S', [{ row: 0, col: 0, value: NaN }]],
			['a.xls', 'S', [{ row: 0, col: 0, value: 'x'.repeat(256) }]],
		] as const)
			expect(() => document.setExternalCells(path, name, cells)).toThrow();
		expect(document.serialize()).toEqual(before);
	});
});

it('runs the example of the Excel guide', () => {
	const document = load();
	const sheet = document.sheets[0]!;
	sheet.setFormula(0, 0, "'[Prices.xls]List'!B2*2");
	document.setExternalCells('Prices.xls', 'List', [{ row: 1, col: 1, value: 2.5 }]);
	document.setExternalName('Prices.xls', 'Rate', 'List!$B$2');
	sheet.setFormula(6, 0, 'Prices.xls!Rate*2');
	for (const col of [1, 2, 3]) sheet.setFormulaR1C1(9, col, 'SUM(R1C:R[-1]C)');
	expect([sheet.cell(9, 1).formulaR1C1, sheet.cell(9, 1).formula]).toEqual(['SUM(R1C:R[-1]C)', 'SUM(B$1:B9)']);
	document.recalculate();
	expect([sheet.cell(0, 0).value, sheet.cell(6, 0).value]).toEqual([5, 5]);
});
