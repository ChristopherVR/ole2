import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readPivotTables } from '../src/legacy-excel-pivots.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument =>
	parseXls(
		new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivots.xls', import.meta.url))),
	);
const area = (lastRow: number, lastCol = 3) => ({ firstRow: 0, lastRow, firstCol: 0, lastCol });

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

describe('pivot tables', () => {
	it('reads their definition', () => {
		const { sheets } = load().workbook;
		expect(sheets[0]!.pivotTables).toBeUndefined();
		expect(sheets[1]!.pivotTables).toEqual([
			{
				name: 'Sales',
				range: { firstRow: 2, lastRow: 11, firstCol: 0, lastCol: 4 },
				source: { type: 'range', sheet: 'Data', range: area(4) },
				refreshOnLoad: false,
				fields: [
					{ name: 'Region', caption: 'Area', used: true },
					{ name: 'Item', used: true },
					{ name: 'Units', used: true },
					{ name: 'Price', used: true },
				],
				rows: ['Region'],
				columns: ['Item'],
				pages: [],
				values: [
					{ name: 'Sum of Units', field: 'Units', function: 'sum' },
					{ name: 'Avg', field: 'Price', function: 'average' },
				],
				valuesAxis: 'rows',
			},
		]);
		expect(sheets[2]!.pivotTables).toMatchObject([
			{
				name: 'ByName',
				source: { type: 'name', name: 'Src' },
				rows: ['Item'],
				columns: [],
				pages: ['Region'],
				values: [{ name: 'N', field: 'Units', function: 'count' }],
			},
		]);
	});

	it('changes the source and the refresh setting', () => {
		const document = load();
		const [data, pivot, named] = document.sheets;
		const others = (input: Uint8Array) => readCompoundFileStream(input, ['_SX_DB_CUR', '0002']);
		const cells = structuredClone(document.workbook.sheets[1]!.cells);
		const cache = others(document.serialize());
		pivot!.updatePivotTable('sales', { source: { sheet: 'data', range: area(6) } });
		const table = () => document.workbook.sheets[1]!.pivotTables![0]!;
		expect(table()).toMatchObject({
			source: { type: 'range', sheet: 'Data', range: area(6) },
			refreshOnLoad: true,
		});
		expect(document.workbook.sheets[1]!.cells).toEqual(cells);
		expect(others(document.serialize())).toEqual(cache);
		pivot!.updatePivotTable('Sales', { source: { name: 'src' }, refreshOnLoad: false });
		expect(table()).toMatchObject({ source: { type: 'name', name: 'Src' }, refreshOnLoad: false });
		pivot!.updatePivotTable('Sales', { source: { sheet: 'Data', range: area(5) } });
		pivot!.updatePivotTable('Sales', { refreshOnLoad: false });
		expect(table().refreshOnLoad).toBe(false);
		named!.updatePivotTable('ByName', { refreshOnLoad: true });
		expect(reopen(document).workbook.sheets[2]!.pivotTables![0]!.refreshOnLoad).toBe(true);
		data!.name = 'Ünits 日';
		expect(table().source).toEqual({ type: 'range', sheet: 'Ünits 日', range: area(5) });
		pivot!.updatePivotTable('Sales', { source: { sheet: 'Ünits 日', range: area(3) } });
		reopen(document);
	});

	it('accepts other columns as long as the fields in use are there', () => {
		const document = load();
		document.addSheet('Other');
		const other = document.sheets.at(-1)!;
		['price', 'Colour', 'Region', 'Units', 'Item'].forEach((text, col) => other.setCell(0, col, text));
		const change = { source: { sheet: 'Other', range: area(3, 4) } };
		document.sheets[1]!.updatePivotTable('Sales', change);
		other.setCell(0, 2, 'Country');
		expect(() => document.sheets[1]!.updatePivotTable('Sales', change)).toThrow(
			'pivot-field-not-in-source',
		);
		reopen(document);
	});

	it('refuses sources Excel could not refresh from', () => {
		const document = load();
		const before = document.serialize();
		const pivot = document.sheets[1]!;
		for (const [name, source, reason] of [
			['Nope', { name: 'Src' }, 'pivot-table-not-found'],
			['Sales', { name: 'Nope' }, 'name-not-found'],
			['Sales', { sheet: 'Nope', range: area(3) }, 'sheet-not-found'],
			['Sales', { sheet: 'Data', range: area(0) }, 'invalid-range'],
			['Sales', { sheet: 'Data', range: area(70000) }, 'invalid-range'],
			['Sales', { sheet: 'Data', range: area(3, 4) }, 'pivot-header-missing'],
			['Sales', { sheet: 'Data', range: area(3, 2) }, 'pivot-field-not-in-source'],
		] as const)
			expect(() => pivot.updatePivotTable(name, { source })).toThrow(reason);
		expect(document.serialize()).toEqual(before);
		expect(document.dirty).toBe(false);
	});

	it('runs the example of the Excel guide', () => {
		const document = load();
		const sheet = document.sheets[1]!;
		for (const table of document.workbook.sheets[1]!.pivotTables ?? []) {
			if (table.source.type !== 'range') continue;
			const { sheet: name, range } = table.source;
			sheet.updatePivotTable(table.name, {
				source: { sheet: name, range: { ...range, lastRow: range.lastRow + 2 } },
			});
		}
		expect(document.workbook.sheets[1]!.pivotTables![0]!.source).toMatchObject({ range: area(6) });
	});

	it('survives damaged records', () => {
		const words = (...values: number[]) =>
			new Uint8Array(Uint16Array.from(values).buffer);
		const view = words(...Array.from({ length: 23 }, () => 0xffff));
		for (const size of [0, 10, 45, 46])
			for (const op of [0x00b1, 0x00b4, 0x00b6, 0x00c5])
				readPivotTables(
					[{ op: 0x00d5, data: words(1) }, { op: 0x00e3, data: words(1) }, { op: 0x0051, data: words(1) }],
					[[{ op: 0x00b0, data: view.subarray(0, size) }, { op, data: view.subarray(0, 3) }]],
					() => Uint8Array.of(0xc6, 0, 0xff, 0xff, 1),
				);
	});
});
