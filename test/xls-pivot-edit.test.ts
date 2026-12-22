import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsCellValue } from '../src/index.js';
import type { XlsDocument, XlsNewPivotTableInput } from '../src/xls-document.js';
import { readPivotCache, writePivotCache } from '../src/legacy-excel-pivot-cache.js';
import { readPivotView, viewRanges, writePivotView } from '../src/legacy-excel-pivot-view.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivots.xls', import.meta.url))));

/** Values of a sheet by row, blank cells as empty text. */
function grid(document: XlsDocument, sheet: number, firstRow = 0, firstCol = 0): XlsCellValue[][] {
	const rows: XlsCellValue[][] = [];
	for (const { row, col, value } of document.sheets[sheet]!.snapshot.cells)
		if (row >= firstRow && col >= firstCol) (rows[row - firstRow] ??= [])[col - firstCol] = (value as XlsCellValue) ?? '';
	return Array.from(rows, (row) => Array.from(row ?? [], (value) => value ?? ''));
}

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

const DATA: XlsCellValue[][] = [
	['Month', 'Kind', 'Qty', 'Price'],
	['Feb', 'a', 1, 10],
	['Jan', 'b', 2, 20],
	['Mar', 'a', 4, 30],
	['Jan', 'a', 8, 40],
	['Feb', 'b', null, 50],
];

function create(input: Partial<XlsNewPivotTableInput>, rows = DATA): XlsDocument {
	const document = createXls();
	const sheet = document.sheets[0]!;
	sheet.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
	const range = { firstRow: 0, lastRow: rows.length - 1, firstCol: 0, lastCol: rows[0]!.length - 1 };
	document.addSheet('Report').addPivotTable({
		name: 'Totals',
		row: 4,
		col: 0,
		source: { sheet: sheet.name, range },
		values: [{ field: 'Qty' }],
		...input,
	});
	return document;
}

describe('pivot tables that Excel wrote', () => {
	it('are encoded again byte for byte', () => {
		const bytes = load().serialize();
		const stream = parseXlsStream(readCompoundFileStream(bytes, ['Workbook'])!);
		for (const { records } of stream.substreams)
			for (const { start, end } of viewRanges(records)) {
				const own = records.slice(start, end);
				expect(writePivotView(readPivotView(own))).toEqual(own.map(({ op, data }) => ({ op, data })));
			}
		for (const id of [1, 2]) {
			const cache = readCompoundFileStream(bytes, ['_SX_DB_CUR', `000${id}`])!;
			const time = new DataView(cache.buffer, cache.byteOffset + 4 + cache[2]! + 4).getFloat64(0, true);
			expect(writePivotCache(readPivotCache(cache), id, time)).toEqual(cache);
		}
	});

	it('stay the same after a refresh with unchanged cells', () => {
		const document = load();
		const before = structuredClone(document.workbook.sheets);
		document.sheets[1]!.refreshPivotTable('sales');
		document.sheets[2]!.refreshPivotTable('ByName');
		expect(document.workbook.sheets).toEqual(before);
		reopen(document);
	});

	it('take new cells, items and columns when refreshed', () => {
		const document = load();
		const [data, sales] = document.sheets;
		data!.setCell(1, 2, 10);
		data!.setCell(2, 1, 'Rice');
		sales!.refreshPivotTable('Sales');
		expect(grid(document, 1, 2)).toEqual([
			['', '', 'Item', '', '', ''],
			['Area', 'Data', 'Milk', 'Tea', 'Rice', 'Grand Total'],
			['East', 'Sum of Units', '', 3, '', 3],
			['', 'Avg', '', 4.5, '', 4.5],
			['North', 'Sum of Units', 4, 10, '', 14],
			['', 'Avg', 6, 1.5, '', 3.75],
			['South', 'Sum of Units', '', '', 2, 2],
			['', 'Avg', '', '', 3, 3],
			['Total Sum of Units', '', 4, 13, 2, 19],
			['Total Avg', '', 6, 3, 3, 3.75],
		]);
		reopen(document);
		data!.setCell(0, 3, 'Cost');
		expect(() => sales!.refreshPivotTable('Sales')).toThrow('pivot-field-not-in-source');
	});
});

describe('changes to pivot tables', () => {
	it('lay fields out on other axes, with subtotals', () => {
		const document = create({ rows: ['Month', 'Kind'], values: [{ field: 'Qty' }, { field: 'Price', function: 'max', name: 'Top' }] });
		// Month names are sorted as months.
		expect(grid(document, 1, 4)).toEqual([
			['Month', 'Kind', 'Data', 'Total'],
			...[
				['Jan', 'a', 8, 40],
				['', 'b', 2, 20],
				['Feb', 'a', 1, 10],
				['', 'b', '', 50],
				['Mar', 'a', 4, 30],
			].flatMap(([month, kind, qty, price], i, all) => [
				[month, kind, 'Sum of Qty', qty],
				['', '', 'Top', price],
				...(all[i + 1]?.[0]
					? [[`${i < 2 ? 'Jan' : 'Feb'} Sum of Qty`, '', '', i < 2 ? 10 : 1], [`${i < 2 ? 'Jan' : 'Feb'} Top`, '', '', i < 2 ? 40 : 50]]
					: []),
			]),
			['Mar Sum of Qty', '', '', 4],
			['Mar Top', '', '', 30],
			['Total Sum of Qty', '', '', 15],
			['Total Top', '', '', 50],
		]);
		const report = document.sheets[1]!;
		report.updatePivotTable('Totals', { rows: ['Month'], columns: ['Kind'], values: [{ field: 'Qty' }] });
		const expected = [
			['Sum of Qty', 'Kind', '', ''],
			['Month', 'a', 'b', 'Grand Total'],
			['Jan', 8, 2, 10],
			['Feb', 1, '', 1],
			['Mar', 4, '', 4],
			['Grand Total', 13, 2, 15],
		];
		expect(grid(document, 1, 4)).toEqual(expected);
		expect(grid(reopen(document), 1, 4)).toEqual(expected);
		report.updatePivotTable('Totals', { grandTotals: { rows: false, columns: false }, fields: { Month: { caption: 'When' } } });
		expect(grid(document, 1, 4)).toEqual([['Sum of Qty', 'Kind', ''], ['When', 'a', 'b'], ...expected.slice(2, 5).map((row) => row.slice(0, 3))]);
		expect(document.workbook.sheets[1]!.pivotTables![0]).toMatchObject({ grandTotals: { rows: false, columns: false } });
	});

	it('show the totals of rows and of columns on their own', () => {
		// `ColumnGrand` of Excel, the last row, is the first bit of the flags in the files it saves.
		const document = createXls();
		const data = document.sheets[0]!;
		data.setCells([['A', 'B', 'Q'], ['x', 'p', 1], ['y', 'q', 2]].flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const report = document.addSheet('Report');
		const range = { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 2 };
		report.addPivotTable({ name: 'T', row: 0, col: 0, source: { sheet: data.name, range }, rows: ['A'], columns: ['B'], values: [{ field: 'Q' }] });
		for (const [rows, columns, bits] of [[true, false, 2], [false, true, 1]] as const) {
			report.updatePivotTable('T', { grandTotals: { rows, columns } });
			const cells = document.workbook.sheets[1]!.cells.filter(({ value }) => value === 'Grand Total');
			expect(cells.map(({ row, col }) => [row, col])).toEqual([rows ? [1, 3] : [4, 0]]);
			const { records } = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!).substreams[1]!;
			const [{ start, end }] = viewRanges(records) as [{ start: number; end: number }];
			expect(readPivotView(records.slice(start, end)).flags & 3).toBe(bits);
			expect(document.workbook.sheets[1]!.pivotTables![0]!.grandTotals).toEqual({ rows, columns });
		}
	});

	it('sort, filter and format', () => {
		const document = create({ rows: ['Month'], pages: ['Kind'] });
		const report = document.sheets[1]!;
		const lines = (): XlsCellValue[][] => grid(document, 1, 6).map((row) => row.slice(0, 2));
		expect(grid(document, 1, 2)[0]).toEqual(['Kind', '(All)']);
		expect(lines()).toEqual([['Jan', 10], ['Feb', 1], ['Mar', 4], ['Grand Total', 15]]);
		report.updatePivotTable('Totals', { fields: { Month: { sort: { order: 'ascending', by: 'Sum of Qty' } } } });
		expect(lines()).toEqual([['Feb', 1], ['Mar', 4], ['Jan', 10], ['Grand Total', 15]]);
		report.updatePivotTable('Totals', { fields: { Month: { order: ['Mar'], top: { count: 2, by: 'Sum of Qty' } } } });
		expect(lines()).toEqual([['Mar', 4], ['Jan', 10], ['Grand Total', 14]]);
		report.updatePivotTable('Totals', { pages: [{ field: 'Kind', item: 'a' }], fields: { Month: { sort: 'descending', top: null, hidden: ['Feb'] } } });
		expect(grid(document, 1, 2)[0]).toEqual(['Kind', 'a']);
		expect(lines()).toEqual([['Mar', 4], ['Jan', 8], ['Grand Total', 12]]);
		report.updatePivotTable('Totals', { values: [{ field: 'Qty', numFmt: '0.00' }, { field: 'Qty', name: 'Share', numFmt: '0%', showAs: { type: 'percentOfColumn' } }], valuesAxis: 'columns' });
		expect(grid(document, 1, 6)).toEqual([['Mar', 4, 4 / 12], ['Jan', 8, 8 / 12], ['Grand Total', 12, 1]]);
		const format = (col: number) => document.workbook.xfs[report.cell(6, col).xf]!.numFmt;
		expect([format(1), format(2)]).toEqual(['0.00', '0%']);
		const next = reopen(document);
		expect(next.workbook.sheets[1]!.pivotTables![0]).toMatchObject({
			pageItems: { Kind: 'a' },
			fields: [{ name: 'Month', sort: { order: 'descending' }, hidden: ['Feb'] }, {}, {}, {}],
			values: [{ numFmt: '0.00' }, { name: 'Share', numFmt: '0%', showAs: { type: 'percentOfColumn' } }],
		});
		// Page fields have a drop-down, a drawing object that goes with them.
		const objects = (item: XlsDocument): number =>
			parseXlsStream(readCompoundFileStream(item.serialize(), ['Workbook'])!).substreams[1]!.records.filter(({ op }) => op === 0x005d).length;
		expect(objects(next)).toBe(1);
		next.sheets[1]!.updatePivotTable('Totals', { pages: [] });
		expect(objects(next)).toBe(0);
		expect(next.sheets[1]!.snapshot.cells.some(({ row }) => row < 4)).toBe(false);
	});

	it('compare results with other items', () => {
		const show = (showAs: XlsNewPivotTableInput['values'][number]['showAs']): XlsCellValue[] =>
			grid(create({ rows: ['Month'], values: [{ field: 'Price', name: 'P', showAs }] }), 1, 6).map((row) => row[1]!);
		expect(show(null)).toEqual([60, 60, 30, 150]);
		expect(show({ type: 'difference', field: 'Month', item: 'Mar' })).toEqual([30, 30, '', '']);
		expect(show({ type: 'percentOf', field: 'Month', item: { relative: 'previous' } })).toEqual([1, 1, 0.5, '']);
		// Excel's own results for combinations without data.
		const sparse: XlsCellValue[][] = [['R', 'C', 'N'], ['p', 'a', 1], ['p', 'c', 3], ['q', 'b', 4], ['r', 'b', 0], ['r', 'a', 7]];
		const table = create({ rows: ['R'], columns: ['C'], values: [{ field: 'N', name: 'P', showAs: { type: 'percentOf', field: 'C', item: 'b' } }] }, sparse);
		const [none, zero] = [{ error: '#NULL!' }, { error: '#DIV/0!' }];
		expect(grid(table, 1, 6)).toEqual([
			['p', '', '', '', ''],
			['q', none, 1, none, ''],
			['r', zero, zero, none, ''],
			['Grand Total', 2, 1, 0.75, ''],
		]);
		expect(show({ type: 'percentDifference', field: 'Month', item: { relative: 'next' } })).toEqual([0, 1, '', '']);
		expect(show({ type: 'runningTotal', field: 'Month' })).toEqual([60, 120, 150, '']);
		expect(show({ type: 'percentOfTotal' })).toEqual([0.4, 0.4, 0.2, 1]);
		expect(show({ type: 'index' })).toEqual([1, 1, 1, 1]);
	});

	it('summarize every kind of value', () => {
		const rows: XlsCellValue[][] = [['K', 'V'], ['x', 1], ['x', 3], ['y', 'text'], ['y', 5], ['z', null], ['e', { error: '#N/A' }]];
		const run = (fn: XlsNewPivotTableInput['values'][number]['function']): XlsCellValue[] =>
			grid(create({ rows: ['K'], values: [{ field: 'V', function: fn }] }, rows), 1, 6).map((row) => row[1]!);
		const error = { error: '#N/A' };
		expect(run('sum')).toEqual([error, 4, 5, '', error]);
		expect(run('count')).toEqual([1, 2, 2, '', 5]);
		expect(run('countNumbers')).toEqual([0, 2, 1, '', 3]);
		expect(run('average')).toEqual([error, 2, 5, '', error]);
		expect(run('var')).toEqual([error, 2, { error: '#DIV/0!' }, '', error]);
		expect(run('stdDevP')).toEqual([error, 1, 0, '', error]);
		expect(run('product')).toEqual([error, 3, 5, '', error]);
	});

	it('keep dates, numbers and blanks as items', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		const items: XlsCellValue[] = [45000, 7, true, 'b', null, 45000];
		sheet.setCells([['When', 'Qty'], ...items.map((item) => [item, 1])].flatMap((line, row) => line.map((value, col) => ({ row, col, value: value as XlsCellValue }))));
		for (const row of [1, 6]) sheet.cell(row, 0).setStyle({ numFmt: 'yyyy-mm-dd' });
		document.addSheet('Report').addPivotTable({ name: 'T', row: 0, col: 0, source: { sheet: sheet.name, range: { firstRow: 0, lastRow: 6, firstCol: 0, lastCol: 1 } }, rows: ['When'], values: [{ field: 'Qty' }] });
		expect(grid(document, 1, 2)).toEqual([[7, 1], [45000, 2], ['b', 1], [true, 1], ['(blank)', 1], ['Grand Total', 6]]);
		expect(document.workbook.xfs[document.sheets[1]!.cell(3, 0).xf]!.numFmt).toMatch(/d/);
		reopen(document);
	});
});

describe('creating and removing pivot tables', () => {
	it('runs the example of the Excel guide', () => {
		const document = createXls();
		const data = document.sheets[0]!;
		const rows = [['Region', 'Item', 'Units'], ['North', 'Tea', 10], ['South', 'Tea', 20], ['North', 'Milk', 5]];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const report = document.addSheet('Report');
		report.addPivotTable({
			name: 'Units',
			row: 3,
			col: 0,
			source: { sheet: data.name, range: { firstRow: 0, lastRow: 3, firstCol: 0, lastCol: 2 } },
			rows: ['Region'],
			columns: ['Item'],
			values: [{ field: 'Units', function: 'sum', numFmt: '#,##0' }],
		});
		data.setCell(3, 2, 7);
		report.refreshPivotTable('Units');
		report.updatePivotTable('Units', { fields: { Region: { sort: 'descending' } } });
		expect(grid(document, 1, 5)).toEqual([['South', '', 20, 20], ['North', 7, 10, 17], ['Grand Total', 7, 30, 37]]);
		report.removePivotTable('Units');
		expect(report.snapshot.cells).toEqual([]);
	});

	it('survives a protected save, a copy of the sheet and removal in any order', () => {
		const document = load();
		const report = document.addSheet('Report');
		const source = { sheet: 'Data', range: { firstRow: 0, lastRow: 6, firstCol: 0, lastCol: 3 } };
		report.addPivotTable({ name: 'One', row: 3, col: 0, source, rows: ['Region'], pages: ['Item'], values: [{ field: 'Units' }] });
		report.addPivotTable({ name: 'Two', row: 3, col: 5, source: { name: 'Src' }, columns: ['Region'], values: [{ field: 'Units' }] });
		const opened = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.workbook.sheets).toEqual(document.workbook.sheets);
		const next = parseXls(opened.serialize({ password: null }));
		next.sheets[3]!.refreshPivotTable('One');
		expect(next.workbook.sheets).toEqual(document.workbook.sheets);
		next.sheets[3]!.copy('Copy');
		next.sheets[1]!.removePivotTable('Sales');
		expect(readCompoundFileStream(next.serialize(), ['_SX_DB_CUR', '0001'])).toBeUndefined();
		expect(next.workbook.sheets.map((sheet) => sheet.pivotTables?.map((table) => table.name))).toEqual([undefined, undefined, ['ByName'], ['One', 'Two'], ['One', 'Two']]);
		next.sheets[4]!.refreshPivotTable('Two');
		reopen(next);
		for (const [index, name] of [[4, 'Two'], [3, 'One'], [2, 'ByName'], [3, 'Two'], [4, 'One']] as const) next.sheets[index]!.removePivotTable(name);
		expect(next.workbook.sheets.every((sheet) => !sheet.pivotTables)).toBe(true);
		expect(readCompoundFileStream(next.serialize(), ['_SX_DB_CUR', '0002'])).toBeUndefined();
		reopen(next);
	});

	it('changes nothing when it refuses', () => {
		const document = create({ rows: ['Month'] });
		const [data, report] = document.sheets;
		report!.setCell(3, 0, 'note');
		report!.setCell(5, 6, 'note');
		const before = document.serialize();
		const source = document.workbook.sheets[1]!.pivotTables![0]!.source as XlsNewPivotTableInput['source'];
		const add = { name: 'New', row: 20, col: 0, source, rows: ['Kind'], values: [{ field: 'Qty' }] };
		for (const [reason, run] of [
			['pivot-field-not-found', () => report!.updatePivotTable('Totals', { rows: ['x'] })],
			['pivot-field-used-twice', () => report!.updatePivotTable('Totals', { columns: ['Month'] })],
			['pivot-page-fields-need-rows', () => report!.addPivotTable({ ...add, row: 1, col: 9, pages: ['Month'] })],
			['pivot-overlaps-cells', () => report!.updatePivotTable('Totals', { columns: ['Kind', 'Price'] })],
			['pivot-needs-value', () => report!.updatePivotTable('Totals', { values: [] })],
			['pivot-value-name-in-use', () => report!.updatePivotTable('Totals', { values: [{ field: 'Qty', name: 'Kind' }] })],
			['pivot-item-not-found', () => report!.updatePivotTable('Totals', { fields: { Month: { hidden: ['May'] } } })],
			['pivot-needs-visible-item', () => report!.updatePivotTable('Totals', { fields: { Month: { hidden: ['Jan', 'Feb', 'Mar'] } } })],
			['pivot-field-not-on-axis', () => report!.updatePivotTable('Totals', { values: [{ field: 'Qty', showAs: { type: 'runningTotal', field: 'Kind' } }] })],
			['invalid-pivot-function', () => report!.updatePivotTable('Totals', { values: [{ field: 'Qty', function: 'median' as never }] })],
			['pivot-table-name-in-use', () => report!.addPivotTable({ ...add, name: 'totals' })],
			['pivot-table-overlap', () => report!.addPivotTable({ ...add, row: 7 })],
			['pivot-overlaps-cells', () => data!.addPivotTable({ ...add, row: 2 })],
			['pivot-table-not-found', () => report!.removePivotTable('x')],
			['pivot-table-not-found', () => data!.refreshPivotTable('Totals')],
		] as const) {
			let message = '';
			try {
				run();
			} catch (error) {
				message = (error as Error).message;
			}
			expect([reason, message]).toEqual([reason, expect.stringContaining(reason)]);
		}
		expect(document.serialize()).toEqual(before);
	});

	it('handles many items', { timeout: 30_000 }, () => {
		const rows: XlsCellValue[][] = [['Id', 'Group', 'Qty'], ...Array.from({ length: 3000 }, (_, i) => [`id ${i}`, i % 7, 1])];
		const document = create({ rows: ['Id'], columns: ['Group'] }, rows);
		expect(document.sheets[1]!.cell(3006, 8).value).toBe(3000);
		reopen(document);
	});
});
