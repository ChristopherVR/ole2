import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import type { XlsCellValue } from '../src/legacy-excel-workbook-types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const bytes = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}`, import.meta.url)));
const recorded = JSON.parse(new TextDecoder().decode(bytes('workbook-links.json'))) as Record<'formulas' | 'before' | 'after' | 'paths', string[]>;

/** What a cell shows with the format General. */
const shown = (value: XlsCellValue): string => {
	if (value && typeof value === 'object') return value.error;
	if (typeof value === 'boolean') return String(value).toUpperCase();
	return typeof value === 'number' ? String(Number(value.toPrecision(6))) : (value ?? '0');
};
const excel = (text: string): string => (/^\$/.test(text) ? text.slice(1).trim() : text);
const results = (document: XlsDocument): string[] =>
	recorded.formulas.map((formula, row) => {
		const { value } = document.sheets[0]!.cell(row, 0);
		return formula.includes('NPV') && typeof value === 'number' ? value.toFixed(2) : shown(value);
	});
const rounded = (list: readonly string[]): string[] =>
	list.map(excel).map((text) => (/^-?\d+\.\d{4,}$/.test(text) ? String(Number(Number(text).toPrecision(6))) : text));

describe('values of other workbooks', () => {
	it('calculates with the kept values as Excel does while the other workbook is closed', () => {
		const document = parseXls(bytes('workbook-links.xls'));
		const { externalBooks } = document.workbook;
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(results(document)).toEqual(
			// The file holds 255 characters of a text; Excel still had all of it when this was recorded.
			rounded(recorded.before).map((text) => (text === '300' ? '255' : text)),
		);
		expect(document.workbook.externalBooks).toEqual(externalBooks);
		expect(document.recalculationRequired).toBe(false);
	});

	it('updates the kept values from workbooks the caller supplies', () => {
		const document = parseXls(bytes('workbook-links.xls'));
		const source = parseXls(bytes('workbook-links-source.xls')).workbook;
		const asked: string[] = [];
		const { uncalculated } = document.recalculate({
			externalWorkbook: (path) => {
				asked.push(path);
				return source;
			},
		});
		expect(asked).toEqual(['workbook-links-source.xls']);
		expect(uncalculated).toEqual([]);
		expect(results(document)).toEqual(rounded(recorded.after));
		const [book] = document.workbook.externalBooks!;
		// The cells Excel keeps: every one in a range that a formula names.
		expect(book!.sheets.map(({ name, cells }) => [name, cells!.map(({ row, col }) => [row, col])])).toEqual([
			['Price list', [[0, 0], [0, 1], [0, 2], [1, 0], [1, 1], [1, 2], [2, 0], [2, 1], [2, 2], [3, 0], [3, 1], [4, 1], [4, 2], [5, 0], [5, 1], [5, 2], [6, 1], [8, 3]]],
			['Other', [[0, 0], [1, 1]]],
		]);
		expect(book!.names).toEqual([
			{ name: 'Local', sheet: 'Other', refersTo: { sheet: 'Other', range: { firstRow: 1, lastRow: 1, firstCol: 1, lastCol: 1 } } },
			{ name: 'Prices', refersTo: { sheet: 'Price list', range: { firstRow: 4, lastRow: 5, firstCol: 0, lastCol: 2 } } },
			{ name: 'Rate', lost: true },
		]);
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(document.workbook);
		// Without the other workbook the new values stay.
		expect(document.recalculate().changed).toBe(1);
		expect(document.sheets[0]!.cell(recorded.formulas.findIndex((text) => text.includes('LEN')), 0).value).toBe(255);
	});

	it('takes cells of any source and leaves formulas of unknown sheets alone', () => {
		const document = parseXls(bytes('workbook-links.xls'));
		const before = document.workbook.externalBooks;
		document.recalculate({ externalWorkbook: () => undefined });
		expect(document.workbook.externalBooks).toEqual(before);
		const { uncalculated } = document.recalculate({
			externalWorkbook: () => ({ sheets: [{ name: 'PRICE LIST', cells: [{ row: 1, col: 0, value: 21 }] }] }),
		});
		const other = recorded.formulas.flatMap((text, row) => (text.includes('Other') ? [row] : []));
		expect(uncalculated).toEqual(other.map((row) => ({ sheet: 0, row, col: 0, reason: 'external-workbook' })));
		expect(document.sheets[0]!.cell(1, 0).value).toBe(42);
		expect(document.sheets[0]!.cell(16, 0).value).toBe(12);
		expect(document.workbook.externalBooks![0]!.sheets).toEqual([
			{ name: 'Price list', cells: [{ row: 1, col: 0, value: 21 }] },
			before![0]!.sheets[1],
		]);
		expect(() => document.recalculate({ externalWorkbook: () => ({}) as never })).toThrow('invalid-calculation-options');
	});

	it('shows folders in formula text when asked', () => {
		const at = recorded.formulas.flatMap((formula, i) => (recorded.paths.length && [0, 13, 15].includes(i) ? [formula] : [])).map((text) => recorded.formulas.indexOf(text));
		const text = (document: XlsDocument): string[] => at.map((row) => `=${document.sheets[0]!.cell(row, 0).formula}`);
		const input = bytes('workbook-links.xls');
		for (const folder of ['C:\\data', 'C:\\data\\']) {
			const document = parseXls(input, { externalPaths: folder });
			expect(text(document)).toEqual(recorded.paths);
			// The text can be written back, and it stays the same after other edits.
			document.sheets[0]!.setFormula(80, 1, "'D:\\new\\[Rates.xls]One'!A1");
			expect(document.sheets[0]!.cell(80, 1).formula).toBe("'D:\\new\\[Rates.xls]One'!A1");
			expect(text(document)).toEqual(recorded.paths);
		}
		const short = ["='[workbook-links-source.xls]Price list'!A1", "=SUM('workbook-links-source.xls'!Prices)", "='[workbook-links-source.xls]Other'!Local"];
		expect(text(parseXls(input))).toEqual(short);
		// The file only says that the other workbook is beside it.
		expect(text(parseXls(input, { externalPaths: true }))).toEqual(short);
	});
});
