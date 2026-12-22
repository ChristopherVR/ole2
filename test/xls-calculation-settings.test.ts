import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsCellValue } from '../src/index.js';
import { displayedValue } from '../src/legacy-excel-calc-format.js';

const load = (name: string) =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-${name}.xls`, import.meta.url))));
const results = (document: ReturnType<typeof load>) =>
	document.workbook.sheets.map((sheet) =>
		Object.fromEntries(
			sheet.cells
				.filter((cell) => cell.formula !== undefined || cell.value !== null)
				.map((cell) => [`${cell.row},${cell.col}`, cell.value]),
		),
	);

/** Both sides, to 14 digits. */
function same(ours: XlsCellValue | undefined, excel: XlsCellValue): boolean {
	if (typeof ours === 'number' && typeof excel === 'number') return Math.abs(ours - excel) <= 1e-14 * Math.abs(excel);
	return JSON.stringify(ours) === JSON.stringify(excel);
}

describe('data tables', () => {
	it('calculates them like Excel, with other values in the input cells', () => {
		const document = load('data-tables');
		const excel = results(document);
		const sheet = document.sheets[0]!;
		sheet.setCell(0, 0, 11);
		sheet.setCell(1, 0, 1);
		expect(document.recalculate().uncalculated).toEqual([]);
		// The first two tables only depend on the other input.
		expect(sheet.cell(1, 4).value).toBe(2);
		expect(sheet.cell(1, 10).value).toBe(132);
		sheet.setCell(0, 0, 3);
		sheet.setCell(1, 0, 4);
		document.recalculate();
		const ours = results(document);
		for (const [key, value] of Object.entries(excel[0]!)) expect([key, same(ours[0]![key], value)]).toEqual([key, true]);
	});

	it('uses a blank input cell and reports tables that depend on themselves', () => {
		const document = load('data-tables');
		const sheet = document.sheets[0]!;
		sheet.setCell(0, 0, null);
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(sheet.cell(1, 4).value).toBe(5);
		sheet.setFormula(0, 4, 'E2+1');
		const { uncalculated } = document.recalculate();
		expect(uncalculated.some((item) => item.row === 1 && item.col === 4)).toBe(true);
		expect(sheet.cell(10, 4).value).toBe(17);
	});
});

describe('precision as displayed', () => {
	it('rounds every result to what its cell shows', () => {
		const document = load('precision');
		expect(document.workbook.calculation.precisionAsDisplayed).toBe(true);
		const excel = results(document);
		const sheet = document.sheets[0]!;
		sheet.setCell(0, 26, 1);
		document.recalculate();
		expect(sheet.cell(0, 1).value).toBe(1235);
		sheet.setCell(0, 26, null);
		sheet.setCell(30, 0, 100);
		document.recalculate();
		expect(sheet.cell(31, 0).value).toBe(99.9);
		sheet.setCell(30, 0, 10);
		expect(document.recalculate().uncalculated).toEqual([]);
		const ours = results(document);
		for (const [key, value] of Object.entries(excel[0]!)) expect([key, same(ours[0]![key], value)]).toEqual([key, true]);
	});

	it('ignores the conditions of a format', () => {
		expect(displayedValue(0.5, '[>100]0;[<1]0.000;0.0')).toBe(1);
		expect(displayedValue(-0.0567, '[>100]0;[<1]0.000;0.0')).toBe(-0.057);
	});
});

describe('circular references', () => {
	/** Values Excel 16 has after opening such a file with this number of iterations. */
	const cases: [formulas: [sheet: number, row: number, col: number, formula: string][], Record<number, XlsCellValue[]>][] = [
		// Cells are calculated in row order, whatever they depend on.
		[
			[[0, 0, 3, 'A2+1'], [0, 1, 0, 'D1+1'], [0, 1, 1, 'D1*10+A2'], [0, 0, 0, 'B2']],
			{ 1: [1, 2, 12, 0], 3: [5, 6, 56, 34], 100: [199, 200, 2190, 2168] },
		],
		// Sheets are calculated in the order of their names.
		[
			[[1, 0, 0, 'Zed!A1+1'], [0, 0, 0, 'Alpha!A1+1'], [0, 0, 1, 'A1*100'], [1, 0, 1, 'A1*100']],
			{ 1: [1, 2, 200, 100], 100: [199, 200, 20000, 19900] },
		],
		// It stops when no number changes by 0.001.
		[[[0, 0, 0, 'A1*0.5+1']], { 1: [1], 3: [1.75], 100: [1.9990234375] }],
		[[[0, 0, 0, 'IF(A1<5,A1+1,A1)'], [0, 0, 1, 'IF(B1=TRUE,FALSE,TRUE)']], { 100: [5, false] }],
		[[[0, 0, 0, '(A2+9/A2)/2'], [0, 1, 0, 'IF(A1=0,1,A1)']], { 100: [{ error: '#DIV/0!' }, { error: '#DIV/0!' }] }],
	];
	it.each(cases.map((item, i) => [i, ...item] as const))('iterates like Excel: case %i', (_, formulas, expected) => {
		for (const [count, values] of Object.entries(expected)) {
			const document = createXls({ sheets: ['Zed', 'Alpha'] });
			for (const [sheet, row, col, formula] of formulas) document.sheets[sheet]!.setFormula(row, col, formula);
			document.setIteration({ iterate: true, maxIterations: Number(count) });
			expect(document.recalculate().uncalculated).toEqual([]);
			expect(formulas.map(([sheet, row, col]) => document.sheets[sheet]!.cell(row, col).value)).toEqual(values);
		}
	});

	it('leaves out what it cannot calculate and continues from stored results', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setFormula(0, 0, 'A2+1');
		sheet.setFormula(1, 0, 'A1');
		sheet.setFormula(2, 0, 'A3+CUBEVALUE("x")', 4);
		sheet.setFormula(3, 0, 'A3+A1', 9);
		document.setIteration({ iterate: true, maxIterations: 10, maxChange: 0.5 });
		for (const expected of [10, 20]) {
			expect(document.recalculate().uncalculated.map((item) => item.row)).toEqual([2, 3]);
			expect([0, 2, 3].map((row) => sheet.cell(row, 0).value)).toEqual([expected, 4, 9]);
		}
		const { calculation } = parseXls(document.serialize()).workbook;
		expect(calculation).toEqual({ iterate: true, maxIterations: 10, maxChange: 0.5, precisionAsDisplayed: false });
		document.setIteration({ iterate: false });
		expect(document.recalculate().uncalculated[0]!.reason).toBe('circular-reference');
		for (const bad of [{ maxIterations: 0 }, { maxChange: -1 }, { iterate: 1 as unknown as boolean }])
			expect(() => document.setIteration(bad)).toThrow('invalid-calculation-options');
	});
});
