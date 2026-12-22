import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsCellValue } from '../src/index.js';
import { CASES, calculationWorkbook } from './helpers/calculation-workbook.js';

const load = (name: string) =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}.xls`, import.meta.url))));

/**
 * Excel stops its search for this yield early. At 29 of the 67 recorded yields the price, by the rules that
 * give all recorded ODDFPRICE results, is off by more than 1e-10, up to 7.2e-8. Ours solves for the price exactly.
 */
const searched = (formula: string): number => (formula.startsWith('ODDFYIELD(') ? 1.2e-10 : 1e-15);

/** Equal, allowing for the last digits of a double. */
function matches(ours: XlsCellValue | undefined, excel: XlsCellValue, least = 1e-15): boolean {
	if (typeof ours === 'number' && typeof excel === 'number')
		return Math.abs(ours - excel) <= Math.max(least, 1e-9 * Math.max(Math.abs(ours), Math.abs(excel)));
	if (excel === null) return ours === '' || ours === null || ours === undefined;
	return JSON.stringify(ours) === JSON.stringify(excel);
}

describe('formula results recorded from Excel 16', () => {
	// Every array formula is an edit of its own, so few of them go in one part.
	const parts: [from: number, to: number][] = [];
	let arrays = 0;
	CASES.forEach(([, , array], i) => {
		if (!parts.length || i - parts.at(-1)![0] >= 400 || arrays >= 40) {
			parts.push([i, i]);
			arrays = 0;
		}
		if (array) arrays++;
		parts.at(-1)![1] = i + 1;
	});
	it.each(parts)('calculates like Excel: formulas %i to %i', (from, to) => {
		const { document, sheet } = calculationWorkbook();
		// Below the data, where no single column range crosses a formula's row.
		let row = 100;
		const placed = CASES.slice(from, to).map(([formula, result, array]) => {
			const rows = array ? (result as XlsCellValue[][]) : [[result as XlsCellValue]];
			const item = { formula, rows, array, row };
			row += rows.length;
			return item;
		});
		sheet.setCells(placed.filter((item) => !item.array).map((item) => ({ row: item.row, col: 0, formula: item.formula })));
		for (const { formula, rows, array, row: firstRow } of placed) {
			if (!array) continue;
			const range = { firstRow, lastRow: firstRow + rows.length - 1, firstCol: 0, lastCol: rows[0]!.length - 1 };
			sheet.setArrayFormula(range, formula);
		}
		const result = document.recalculate();
		expect(result.uncalculated).toEqual([]);
		expect(document.recalculationRequired).toBe(false);
		const values = new Map(sheet.snapshot.cells.map((cell) => [cell.row * 256 + cell.col, cell.value]));
		const wrong = placed.flatMap(({ formula, rows, row: first }) =>
			rows.flatMap((line, r) =>
				line.flatMap((excel, c) => {
					const ours = values.get((first + r) * 256 + c);
					return matches(ours, excel, searched(formula)) ? [] : [{ formula, r, c, ours, excel }];
				}),
			),
		);
		expect(wrong).toEqual([]);
	});
});

describe('document.recalculate', () => {
	it('runs the example of the Excel guide', () => {
		const { document } = calculationWorkbook();
		const sheet = document.sheets[0]!;
		sheet.setCells([
			{ row: 0, col: 0, value: 1200 },
			{ row: 0, col: 1, formula: 'ROUND(A1*1.21,2)' },
			{ row: 1, col: 1, formula: 'TEXT(TODAY(),"d mmm yyyy")' },
		]);
		expect(document.recalculate({ now: new Date(2026, 0, 5) }).uncalculated).toEqual([]);
		expect(sheet.cell(0, 1).value).toBe(1452);
		expect(sheet.cell(1, 1).value).toBe('5 Jan 2026');
	});

	it('counts days from 1904 where the workbook does', () => {
		const document = load('workbook-1904');
		const sheet = document.addSheet('Dates');
		// Results of Excel 16 in the same workbook.
		const cases = [
			['DATE(2020,1,5)', 42373],
			['DATE(1900,3,1)', { error: '#NUM!' }],
			['YEARFRAC(43555,43889)', 0.9138888888888889],
			['ISOWEEKNUM(1)', 53],
			['TEXT(-1,"yyyy-mm-dd")', '-1904-01-02'],
		] as const;
		sheet.setCells(cases.map(([formula], row) => ({ row, col: 0, formula })));
		document.recalculate();
		expect(cases.map((_, row) => sheet.cell(row, 0).value)).toEqual(cases.map(([, value]) => value));
	});

	it('takes the current time and random numbers from the caller', () => {
		const { document, sheet } = calculationWorkbook();
		sheet.setCells([
			{ row: 0, col: 0, formula: 'TEXT(NOW(),"yyyy-mm-dd hh:mm:ss")' },
			{ row: 1, col: 0, formula: 'TODAY()' },
			{ row: 2, col: 0, formula: 'RAND()*8' },
			{ row: 3, col: 0, formula: 'VALUE("5/1/2020")' },
		]);
		const now = new Date(2020, 0, 5, 14, 30, 15);
		expect(document.recalculate({ now, random: () => 0.25 }).uncalculated).toEqual([
			{ sheet: sheet.index, row: 3, col: 0, reason: 'date-text-depends-on-region' },
		]);
		expect([0, 1, 2].map((row) => sheet.cell(row, 0).value)).toEqual(['2020-01-05 14:30:15', 43835, 2]);
		expect(document.recalculate({ now, dateOrder: 'mdy' }).uncalculated).toEqual([]);
		expect(sheet.cell(3, 0).value).toBe(43952);
	});

	it('follows dependencies in any order, over long chains', { timeout: 30_000 }, () => {
		const { document, sheet } = calculationWorkbook();
		const last = 20000;
		sheet.setCells([
			...Array.from({ length: last }, (_, row) => ({ row, col: 0, formula: `A${row + 2}+1` })),
			{ row: last, col: 0, value: 5 },
			...Array.from({ length: 2000 }, (_, row) => ({ row, col: 1, formula: row ? `SUM(B$1:B${row})` : '1' })),
		]);
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(sheet.cell(0, 0).value).toBe(last + 5);
		expect(sheet.cell(10, 1).value).toBe(512);
	});

	it('keeps the stored result of what it cannot calculate, and of its dependents', () => {
		const { document, sheet } = calculationWorkbook();
		sheet.setCells([
			{ row: 0, col: 0, formula: 'CUBEVALUE("x")', value: 7 },
			{ row: 1, col: 0, formula: 'A1+1', value: 8 },
			{ row: 2, col: 0, formula: 'B3', value: 1 },
			{ row: 2, col: 1, formula: 'A3', value: 2 },
			{ row: 3, col: 0, formula: '2*3' },
		]);
		const result = document.recalculate();
		const tab = sheet.index;
		expect(result.uncalculated).toEqual([
			{ sheet: tab, row: 0, col: 0, reason: 'function-not-supported: CUBEVALUE' },
			{ sheet: tab, row: 1, col: 0, reason: 'depends-on-uncalculated-cell' },
			{ sheet: tab, row: 2, col: 0, reason: 'circular-reference' },
			{ sheet: tab, row: 2, col: 1, reason: 'circular-reference' },
		]);
		expect([0, 1, 2, 3].map((row) => sheet.cell(row, 0).value)).toEqual([7, 8, 1, 6]);
		expect(document.recalculationRequired).toBe(true);
	});

	it('takes its random source from the caller', () => {
		const { document, sheet } = calculationWorkbook();
		sheet.setCells([
			{ row: 0, col: 0, formula: 'RAND()' },
			{ row: 1, col: 0, formula: 'RANDBETWEEN(1,10)' },
		]);
		document.recalculate({ random: () => 0.25 });
		expect([0, 1].map((row) => sheet.cell(row, 0).value)).toEqual([0.25, 3]);
		const bytes = document.serialize();
		expect(() => document.recalculate({ random: () => 2 })).toThrow('invalid-calculation-options');
		expect(document.serialize()).toEqual(bytes);
	});

	it('leaves a file alone whose results are already right', () => {
		const document = load('workbook-editing');
		const result = document.recalculate();
		expect(result.calculated).toBeGreaterThan(0);
		document.recalculate();
		const revision = document.revision;
		expect(document.recalculate().changed).toBe(0);
		expect(document.revision).toBe(revision);
	});

	it('keeps shared formulas, styles and properties', () => {
		const document = load('workbook-features');
		const before = document.workbook;
		document.documentProperties.setBuiltIn('title', 'Kept');
		document.recalculate();
		const after = parseXls(document.serialize());
		expect(after.documentProperties.builtIn.title).toBe('Kept');
		after.workbook.sheets.forEach((sheet, i) =>
			expect(sheet.cells.map((cell) => [cell.formula, cell.xf])).toEqual(
				before.sheets[i]!.cells.map((cell) => [cell.formula, cell.xf]),
			),
		);
	});
});
