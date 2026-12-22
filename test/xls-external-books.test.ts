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
			"'[Prices.xls]Second'!A1&\"x\"",
			"COUNTIF('[Prices.xls]Price list'!B1:B3,1)",
		];
		const text = (formula: string) => formula.replace('C:\\data\\', '');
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
	document.recalculate();
	expect(sheet.cell(0, 0).value).toBe(5);
});
