import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsCellValue } from '../src/index.js';
import { readPivotCache, writePivotCache } from '../src/legacy-excel-pivot-cache.js';
import { readPivotView, viewRanges, writePivotView } from '../src/legacy-excel-pivot-view.js';
import { parseXlsStream, rec, serializeXlsStream } from '../src/legacy-excel-stream-model.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { resizeCompoundFileStream } from '../src/ole2-stream-resize.js';
import type { XlsDocument, XlsNewPivotTableInput } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name: string): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-pivot-${name}.xls`, import.meta.url))));

function grid(document: XlsDocument, sheet: number, firstRow = 0): XlsCellValue[][] {
	const rows: XlsCellValue[][] = [];
	for (const { row, col, value } of document.sheets[sheet]!.snapshot.cells)
		if (row >= firstRow) (rows[row - firstRow] ??= [])[col] = value ?? '';
	return Array.from(rows, (row) => Array.from(row ?? [], (value) => value ?? ''));
}
/** Values by position, without the blank cells that differ in borders only. */
const values = (document: XlsDocument, sheet: number): string[] =>
	document.sheets[sheet]!.snapshot.cells
		.filter(({ value }) => value !== null)
		.map(({ row, col, value }) => `${row},${col}=${JSON.stringify(value)}`)
		.sort();

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

const DAY = 43831; // 1 January 2020
const DATA: XlsCellValue[][] = [
	['Day', 'Kind', 'Qty', 'Unit cost'],
	[DAY, 'a', 1, 10],
	[DAY + 40, 'b', 12, 20],
	[DAY + 100, 'c', 25, 30],
	[DAY + 370, 'a', 30, 40],
];
function create(input: Partial<XlsNewPivotTableInput>, rows = DATA): XlsDocument {
	const document = createXls();
	const sheet = document.sheets[0]!;
	sheet.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
	for (let row = 1; row < rows.length; row++) sheet.cell(row, 0)!.setStyle({ numFmt: 'm/d/yyyy' });
	document.addSheet('Report').addPivotTable({
		name: 'P',
		row: 3,
		col: 0,
		source: { sheet: sheet.name, range: { firstRow: 0, lastRow: rows.length - 1, firstCol: 0, lastCol: 3 } },
		values: [{ field: 'Qty' }],
		...input,
	});
	return document;
}

describe('grouped and calculated pivot fields of Excel', () => {
	it.each(['groups', 'outline', 'consolidated'])('are encoded again byte for byte (%s)', (name) => {
		const bytes = load(name).serialize();
		for (const { records } of parseXlsStream(readCompoundFileStream(bytes, ['Workbook'])!).substreams)
			for (const { start, end } of viewRanges(records)) {
				const own = records.slice(start, end);
				// Excel repeats old items in the unused places of subtotal lines.
				expect(readPivotView(writePivotView(readPivotView(own)))).toEqual(readPivotView(own));
			}
		for (let id = 1; id <= 6; id++) {
			const cache = readCompoundFileStream(bytes, ['_SX_DB_CUR', `000${id}`]);
			if (!cache) continue;
			// The upper 11 bits of `SXRng` are undefined ([MS-XLS] 2.4.300); Excel leaves whatever was there.
			for (let at = 0; at + 4 <= cache.length; at += 4 + cache[at + 2]! + cache[at + 3]! * 256)
				if (cache[at] === 0xd8 && !cache[at + 1]) cache.set([cache[at + 4]! & 0x1f, 0], at + 4);
			const time = new DataView(cache.buffer, cache.byteOffset + 4 + cache[2]! + 4).getFloat64(0, true);
			expect(writePivotCache(readPivotCache(cache), id, time)).toEqual(cache);
		}
	});

	it('are described', () => {
		const tables = load('groups').workbook.sheets.flatMap((sheet) => sheet.pivotTables ?? []);
		const field = (table: number, name: string) => tables[table]!.fields.find((item) => item.name === name);
		expect(tables[0]!.rows).toEqual(['Years (Day)', 'Quarters (Day)', 'Months (Day)']);
		expect(field(0, 'Months (Day)')).toMatchObject({ group: { field: 'Day', period: 'months' } });
		expect(field(1, 'Qty')).toMatchObject({ group: { field: 'Qty', every: 10, start: 0, end: 40 } });
		expect(field(2, 'Item2')).toMatchObject({ group: { field: 'Item', groups: { Group1: ['Ink', 'Cap'] } } });
		expect(field(3, 'Margin')).toMatchObject({ formula: 'Qty*2-Cost' });
		expect(field(4, 'Item')).toMatchObject({ calculatedItems: { Both: 'Pen+Ink*2' } });
		expect(field(5, 'Item')).toMatchObject({ blankLines: true });
		const outline = load('outline').workbook.sheets[1]!.pivotTables!.find((table) => table.name === 'Top')!;
		expect(outline.fields[0]).toMatchObject({ layout: 'outline', subtotalsAtTop: true });
	});

	it('keep their cells when they are refreshed', () => {
		for (const [name, sheets] of [
			['groups', [1, 2, 3, 4, 5, 6]],
			['outline', [1]],
			['consolidated', [1, 3, 4]],
		] as const) {
			const document = load(name);
			for (const index of sheets) {
				const before = values(document, index);
				for (const table of document.workbook.sheets[index]!.pivotTables!)
					document.sheets[index]!.refreshPivotTable(table.name);
				// The captions of the limits, which no line shows, are the only text that can change.
				expect(values(document, index)).toEqual(before);
			}
			reopen(document);
		}
	});
});

describe('new pivot groups', () => {
	it('make a file usable again that Excel saved and cannot open', () => {
		const document = load('unopenable');
		const before = grid(document, 1);
		expect(before.slice(3)).toEqual([['Months (Day)', 'Total'], ['Jan', 1], ['Feb', 2], ['Mar', 3], ['Apr', 4], ['Jun', 5], ['Jul', 6], ['Grand Total', 21]]);
		document.sheets[1]!.refreshPivotTable('Table');
		expect(grid(document, 1)).toEqual(before);
		reopen(document);
	});
	it('take captions from the regional settings and keep those of the file', () => {
		const document = create({
			fields: { Day: { group: { periods: ['years', 'months'] } } },
			rows: ['Years (Day)', 'Months (Day)'],
			locale: 'pl-PL',
		});
		const months = (file: XlsDocument): XlsCellValue[] => grid(file, 1, 5).flatMap((line) => (line[1] ? [line[1]] : []));
		const limits = (file: XlsDocument): string[] => [...new Set(new TextDecoder('windows-1252').decode(readCompoundFileStream(file.serialize(), ['_SX_DB_CUR', '0001'])!).match(/<[\d./]+/g))];
		expect(months(document)).toEqual(['sty', 'lut', 'kwi', 'sty']);
		expect(limits(document)).toEqual(['<1.01.2020']);
		const next = reopen(document);
		next.sheets[1]!.refreshPivotTable('P');
		expect(months(next)).toEqual(['sty', 'lut', 'kwi', 'sty']);
		expect(limits(next)).toEqual(['<1.01.2020']);
		next.sheets[1]!.refreshPivotTable('P', { locale: 'en-US' });
		expect(months(next)).toEqual(['Jan', 'Feb', 'Apr', 'Jan']);
		expect(limits(next)).toEqual(['<1/1/2020']);
	});

	it('take dates by period', () => {
		const document = create({
			fields: { Day: { group: { periods: ['years', 'months'] } } },
			rows: ['Years (Day)', 'Months (Day)'],
		});
		expect(grid(document, 1, 5)).toEqual([
			['2020', 'Jan', 1],
			['', 'Feb', 12],
			['', 'Apr', 25],
			['2020 Total', '', 38],
			['2021', 'Jan', 30],
			['2021 Total', '', 30],
			['Grand Total', '', 68],
		]);
		const next = reopen(document);
		// Later dates move the limits.
		next.sheets[0]!.setCell(4, 0, DAY + 800);
		next.sheets[1]!.refreshPivotTable('P');
		expect(grid(next, 1, 5).slice(-3)).toEqual([['2022', 'Mar', 30], ['2022 Total', '', 30], ['Grand Total', '', 68]]);
		next.sheets[1]!.updatePivotTable('P', { fields: { Day: { group: null } } });
		expect(next.workbook.sheets[1]!.pivotTables![0]!.rows).toEqual(['Day']);
		expect(next.workbook.sheets[1]!.pivotTables![0]!.fields).toHaveLength(4);
		reopen(next);
	});

	it('take numbers by interval and items by hand', () => {
		const document = create({ rows: ['Qty'], fields: { Qty: { group: { every: 10, start: 0, end: 30 } } } });
		expect(grid(document, 1, 5)).toEqual([['0-9', 1], ['10-19', 12], ['20-30', 55], ['Grand Total', 68]]);
		const report = document.sheets[1]!;
		report.updatePivotTable('P', {
			fields: { Qty: { group: null }, Kind: { group: { groups: { Both: ['a', 'c'] }, name: 'Set' } } },
			rows: ['Set', 'Kind'],
		});
		expect(grid(document, 1, 5)).toEqual([
			['b', 'b', 12],
			['b Total', '', 12],
			['Both', 'a', 31],
			['', 'c', 25],
			['Both Total', '', 56],
			['Grand Total', '', 68],
		]);
		document.sheets[0]!.setCell(2, 1, 'new');
		report.refreshPivotTable('P');
		expect(document.workbook.sheets[1]!.pivotTables![0]!.fields.at(-1)!.group).toEqual({ field: 'Kind', groups: { Both: ['a', 'c'] } });
		const opened = parseXls(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.workbook.sheets).toEqual(document.workbook.sheets);
	});

	it('calculate fields and lay rows out as an outline', () => {
		const document = create({
			calculatedFields: { Margin: "=IF('Unit cost'>30,Qty*2,Qty)-1", Twice: 'Margin*2' },
			rows: ['Kind', 'Qty'],
			values: [{ field: 'Twice' }],
			fields: { Kind: { layout: 'outline', blankLines: true } },
		});
		expect(grid(document, 1, 5)).toEqual([
			['a', '', 122],
			['', 1, 0],
			['', 30, 118],
			['', '', ''],
			['b', '', 22],
			['', 12, 22],
			['', '', ''],
			['c', '', 48],
			['', 25, 48],
			['', '', ''],
			['Grand Total', '', 270],
		]);
		const next = reopen(document);
		expect(next.workbook.sheets[1]!.pivotTables![0]!.fields.slice(-2)).toMatchObject([
			{ name: 'Margin', formula: "IF('Unit cost'>30,Qty*2,Qty)-1" },
			{ name: 'Twice', formula: 'Margin*2' },
		]);
		next.sheets[1]!.updatePivotTable('P', { calculatedFields: { Twice: null }, values: [{ field: 'Margin' }] });
		expect(grid(next, 1, 5).at(-1)).toEqual(['Grand Total', '', 135]);
	});

	it('calculate items as Excel does', () => {
		// The results are those of Excel 16 for the same tables.
		const document = createXls();
		const data = document.sheets[0]!;
		const rows = [['A', 'B', 'C', 'Q'], ['x', 'p', 1, 2], ['x', 'p', 1, 3], ['x', 'p', 2, 5], ['y', 'p', 1, 7], ['y', 'p', 2, 11], ['x', 'q', 1, 13], ['y', 'q', 1, 17], ['y', 'q', 3, 19], ['z', 'q', 1, 23]];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const report = document.addSheet('Report');
		const range = { firstRow: 0, lastRow: 9, firstCol: 0, lastCol: 3 };
		const show = (input: Partial<XlsNewPivotTableInput>): XlsCellValue[][] => {
			report.updatePivotTable('T', { rows: ['A'], columns: [], values: [{ field: 'Q' }], ...input });
			return grid(document, 1, 2);
		};
		report.addPivotTable({ name: 'T', row: 0, col: 0, source: { sheet: data.name, range }, values: [{ field: 'Q' }] });
		expect(show({ fields: { A: { calculatedItems: { m: '=x*y', n: '=A[m]+z+1' }, order: ['x', 'y', 'z', 'm', 'n'] } } })).toEqual([['x', 23], ['y', 54], ['z', 23], ['m', 1242], ['n', 1266], ['Grand Total', 2608]]);
		expect(show({ columns: ['B'] }).slice(3)).toEqual([['m', 180, 468, 648], ['n', 181, 492, 673], ['Grand Total', 389, 1032, 1421]]);
		expect(show({ columns: ['B'], values: [{ field: 'Q', function: 'count' }] }).slice(3)).toEqual([['m', 6, 2, 8], ['n', 7, 4, 11], ['Grand Total', 18, 10, 28]]);
		expect(show({ columns: ['B'], values: [{ field: 'Q', function: 'max' }] }).slice(3)).toEqual([['m', 55, 247, 247], ['n', 56, 271, 271], ['Grand Total', 56, 271, 271]]);
		expect(show({ rows: ['B'] })).toEqual([['p', 28], ['q', 72], ['Grand Total', 100]]);
		expect(show({ rows: ['A', 'C'] }).slice(-9)).toEqual([['m', 1, 432], ['', 2, 55], ['', 3, 0], ['m Total', '', 487], ['n', 1, 456], ['', 2, 56], ['', 3, 1], ['n Total', '', 513], ['Grand Total', '', 1100]]);
		expect(show({ columns: ['B'], fields: { A: { calculatedItems: { n: null }, hidden: ['x'] } } }).slice(-2)).toEqual([['m', 180, 468, 648], ['Grand Total', 198, 527, 725]]);
		const field = { calculatedFields: { K: 'Q*2+1' }, values: [{ field: 'K' }], fields: { A: { hidden: [] } } };
		expect(show({ columns: ['B'], ...field }).slice(3)).toEqual([['m', 361, 937, 1297], ['Grand Total', 417, 1081, 1497]]);
		data.setCell(1, 3, 12);
		report.refreshPivotTable('T');
		expect(grid(document, 1, 5)[0]).toEqual(['m', 721, 937, 1657]);
		reopen(document);
	});

	it('name the last interval by its full length', () => {
		// Excel 16 stores these items for the same limits.
		const document = create({ rows: ['Qty'], fields: { Qty: { group: { every: 7, start: 5, end: 27 } } } });
		expect(grid(document, 1, 5)).toEqual([['<5', 1], ['12-18', 12], ['19-25', 25], ['>33', 30], ['Grand Total', 68]]);
		reopen(document);
	});

	it('calculate fields for combinations without data, as Excel does', () => {
		const document = create({ rows: ['Kind'], columns: ['Unit cost'], calculatedFields: { K: 'Qty*2+1' }, values: [{ field: 'K' }] });
		expect(grid(document, 1, 5)).toEqual([['a', 3, 1, 1, 61, 63], ['b', 1, 25, 1, 1, 25], ['c', 1, 1, 51, 1, 51], ['Grand Total', 3, 25, 51, 61, 137]]);
		reopen(document);
	});

	it('list the calculated items of a field that is on no axis', () => {
		// Excel does not open the file without them.
		const document = create({ rows: ['Kind'], fields: { Kind: { calculatedItems: { m: '=a+b' } } } });
		document.sheets[1]!.updatePivotTable('P', { rows: ['Unit cost'] });
		const { records } = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!).substreams[1]!;
		const [{ start, end }] = viewRanges(records) as [{ start: number; end: number }];
		expect(readPivotView(records.slice(start, end)).fields[1]!.items!.map(({ cache, calculated }) => [cache, calculated === true])).toEqual([[0, false], [1, false], [2, false], [3, true]]);
		document.sheets[1]!.updatePivotTable('P', { rows: ['Kind'] });
		expect(grid(document, 1, 5)).toEqual([['a', 31], ['b', 12], ['c', 25], ['m', 43], ['Grand Total', 111]]);
		reopen(document);
	});

	it('run the example of the Excel guide', () => {
		const document = createXls();
		const data = document.sheets[0]!;
		const rows = [
			['Day', 'Item', 'Units', 'Unit price', 'Cost'],
			[DAY, 'Tea', 10, 2, 5],
			[DAY + 40, 'Milk', 20, 1, 8],
			[DAY + 400, 'Bread', 5, 3, 4],
		];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		for (let row = 1; row < 4; row++) data.cell(row, 0)!.setStyle({ numFmt: 'm/d/yyyy' });
		const report = document.addSheet('Report');
		const range = { firstRow: 0, lastRow: 3, firstCol: 0, lastCol: 4 };
		report.addPivotTable({ name: 'Sales', row: 0, col: 0, source: { sheet: data.name, range }, values: [{ field: 'Cost' }] });
		report.updatePivotTable('Sales', {
			fields: { Day: { group: { periods: ['years', 'months'] } } },
			calculatedFields: { Margin: "=Units*'Unit price'-Cost" },
			rows: ['Years (Day)', 'Months (Day)'],
			values: [{ field: 'Margin' }],
		});
		// 35 units at a summed price of 6, less 17.
		expect(grid(document, 1).at(-1)).toEqual(['Grand Total', '', 193]);
		report.updatePivotTable('Sales', {
			fields: {
				Units: { group: { every: 10, start: 0, end: 100 } },
				Item: { group: { groups: { Drinks: ['Tea', 'Milk'] } } },
				Day: { group: null },
			},
			calculatedFields: { Margin: null },
			rows: ['Item2', 'Item'],
			values: [{ field: 'Cost' }],
		});
		expect(grid(document, 1, 2)).toEqual([
			['Bread', 'Bread', 4],
			['Bread Total', '', 4],
			['Drinks', 'Milk', 8],
			['', 'Tea', 5],
			['Drinks Total', '', 13],
			['Grand Total', '', 17],
		]);
		report.updatePivotTable('Sales', {
			fields: { Units: { group: null }, Item: { group: null, calculatedItems: { Hot: '=Tea*2+Item[Milk]' } } },
			rows: ['Item'],
		});
		expect(grid(document, 1, 2)).toEqual([['Bread', 4], ['Milk', 8], ['Tea', 5], ['Hot', 18], ['Grand Total', 35]]);
		reopen(document);
	});

	it('change nothing when they are refused', () => {
		const document = create({ rows: ['Kind'] });
		const report = document.sheets[1]!;
		const before = document.serialize();
		for (const [reason, change] of [
			['pivot-group-needs-dates', { fields: { Qty: { group: { periods: ['months'] } } } }],
			['pivot-group-needs-values', { fields: { Kind: { group: { every: 5 } } } }],
			['invalid-pivot-group', { fields: { Qty: { group: { every: 0 } } } }],
			['invalid-pivot-group', { fields: { Day: { group: { periods: ['weeks' as never] } } } }],
			['pivot-item-limit', { fields: { Qty: { group: { every: 0.0001 } } } }],
			['pivot-item-not-found', { fields: { Kind: { group: { groups: { x: ['z'] } } } } }],
			['pivot-item-used-twice', { fields: { Kind: { group: { groups: { x: ['a'], y: ['a'] } } } } }],
			['pivot-field-name-in-use', { calculatedFields: { Kind: 'Qty' } }],
			['pivot-field-not-found', { calculatedFields: { M: 'Nope+1' } }],
			['pivot-formula-not-supported', { calculatedFields: { M: 'A1+Qty' } }],
			['pivot-formula-not-supported', { calculatedFields: { M: 'Qty*RAND()' } }],
			['invalid-pivot-formula', { calculatedFields: { M: 'Qty*' } }],
			['pivot-item-not-found', { fields: { Kind: { calculatedItems: { m: 'a+zz' } } } }],
			['pivot-item-name-in-use', { fields: { Kind: { calculatedItems: { A: 'a+b' } } } }],
			['pivot-formula-circular', { fields: { Kind: { calculatedItems: { m: 'n', n: 'm' } } } }],
			['pivot-field-is-grouped', { fields: { Kind: { group: { groups: { x: ['a'] } }, calculatedItems: { m: 'a' } } } }],
			// Excel: "This PivotTable report field is grouped. You cannot add a calculated item to a grouped field."
			['pivot-field-is-grouped', { fields: { Kind: { calculatedItems: { m: 'a' } }, Qty: { group: { every: 10 } } } }],
			['pivot-calculated-item-on-page', { rows: [], pages: ['Kind'], fields: { Kind: { calculatedItems: { m: 'a' } } } }],
			['invalid-pivot-function', { values: [{ field: 'Qty', function: 'average' }], fields: { Kind: { calculatedItems: { m: 'a' } } } }],
			['pivot-formula-circular', { calculatedFields: { M: 'N+1', N: 'M+1' }, values: [{ field: 'M' }] }],
			['pivot-calculated-field-on-axis', { calculatedFields: { M: 'Qty+1' }, rows: ['M'] }],
		] as const) {
			let message = '';
			try {
				report.updatePivotTable('P', change);
			} catch (error) {
				message = String(error);
			}
			expect([reason, message]).toEqual([reason, expect.stringContaining(reason)]);
		}
		expect(document.serialize()).toEqual(before);
	});
});

describe('calculated items in several pivot fields', () => {
	/** `=x*y` in A and then `=B[p]+B[q]` in B, as Excel shows them. */
	const EXCEL = [
		['x', 10, 13, 23, 46],
		['y', 18, 36, 54, 108],
		['z', '', 23, 23, 46],
		['m', 180, 468, 648, 1296],
		['Grand Total', 208, 540, 748, 1496],
	];

	it('are read with their formulas and kept by a refresh', () => {
		const document = load('consolidated');
		const { fields } = document.workbook.sheets[1]!.pivotTables![0]!;
		expect(fields[0]).toMatchObject({ calculatedItems: { m: 'x*y' } });
		expect(fields[1]).toMatchObject({ calculatedItems: { w: 'p+q' } });
		document.sheets[1]!.refreshPivotTable('TTwo');
		expect(grid(document, 1, 5)).toEqual(EXCEL);
	});

	it('use the formula that was added last where they meet', () => {
		const document = createXls();
		const data = document.sheets[0]!;
		const rows = [['A', 'B', 'C', 'Q'], ['x', 'p', 1, 2], ['x', 'p', 1, 3], ['x', 'p', 2, 5], ['y', 'p', 1, 7], ['y', 'p', 2, 11], ['x', 'q', 1, 13], ['y', 'q', 1, 17], ['y', 'q', 3, 19], ['z', 'q', 1, 23]];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const report = document.addSheet('Report');
		const source = { sheet: data.name, range: { firstRow: 0, lastRow: 9, firstCol: 0, lastCol: 3 } };
		report.addPivotTable({ name: 'T', row: 3, col: 0, source, rows: ['A'], columns: ['B'], values: [{ field: 'Q' }] });
		report.updatePivotTable('T', { fields: { A: { calculatedItems: { m: '=x*y' } } } });
		report.updatePivotTable('T', { fields: { B: { calculatedItems: { w: '=B[p]+B[q]' } } } });
		expect(grid(document, 1, 5)).toEqual(EXCEL);
		reopen(document).sheets[1]!.refreshPivotTable('T');
		// In the other order the product applies: 23 * 54.
		report.updatePivotTable('T', { fields: { A: { calculatedItems: { m: null } } } });
		report.updatePivotTable('T', { fields: { A: { calculatedItems: { m: '=x*y' } } } });
		expect(grid(document, 1, 8)[0]).toEqual(['m', 180, 468, 1242, 1890]);
	});
});

describe('pivot tables on consolidated ranges', () => {
	const RANGES = [
		{ sheet: 'Data', range: { firstRow: 0, lastRow: 4, firstCol: 5, lastCol: 7 } },
		{ sheet: 'Data', range: { firstRow: 7, lastRow: 8, firstCol: 5, lastCol: 7 } },
	];

	it('are described and refreshed', () => {
		const document = load('consolidated');
		const report = document.sheets[3]!;
		expect(report.snapshot.pivotTables![0]).toMatchObject({
			source: { type: 'consolidation', ranges: [{ ...RANGES[0], items: ['Item1'] }, { ...RANGES[1], items: ['Item2'] }] },
			rows: ['Row'],
			columns: ['Column'],
			pages: ['Page1'],
		});
		report.updatePivotTable('TCons', { values: [{ field: 'Value' }] });
		expect(grid(document, 3, 5)).toEqual([['a', 6, 8, '', 14], ['b', 3, 10, 20, 33], ['(blank)', 7, 0, '', 7], ['Grand Total', 16, 18, 20, 54]]);
		document.sheets[0]!.setCell(8, 7, 25);
		report.refreshPivotTable('TCons');
		expect(grid(document, 3, 8)[0]).toEqual(['Grand Total', 16, 18, 25, 59]);
		reopen(document);
	});

	it('are made with page fields of their own, and take other ranges', () => {
		const document = load('consolidated');
		const report = document.addSheet('New');
		const [first, second] = RANGES as [(typeof RANGES)[0], (typeof RANGES)[0]];
		const at = document.sheets.length - 1;
		report.addPivotTable({
			name: 'N',
			row: 5,
			col: 0,
			source: { ranges: [{ ...first, items: ['North', '2024'] }, { ...second, items: ['South', null] }] },
			rows: ['Page1', 'Row'],
			pages: [{ field: 'Page2', item: '2024' }],
			values: [{ field: 'Value' }],
		});
		expect(grid(document, at, 7)).toEqual([['North', 'a', 14], ['', 'b', 3], ['', '(blank)', 7], ['North Total', '', 24], ['Grand Total', '', 24]]);
		expect(report.snapshot.pivotTables![0]!.source).toEqual({
			type: 'consolidation',
			ranges: [{ ...first, items: ['North', '2024'] }, { ...second, items: ['South', null] }],
		});
		report.updatePivotTable('N', { source: { ranges: [{ ...second, items: ['South', '2024'] }] } });
		expect(grid(document, at, 7)).toEqual([['South', 'b', 30], ['South Total', '', 30], ['Grand Total', '', 30]]);
		document.sheets[0]!.name = 'Input';
		report.refreshPivotTable('N');
		const next = reopen(document);
		next.sheets[at]!.removePivotTable('N');
		reopen(next);
		const before = document.serialize();
		for (const ranges of [[], [{ ...first, items: ['a'] }, second], [{ ...first, items: ['a', 'b', 'c', 'd', 'e'] }], [{ sheet: 'Input', range: { firstRow: 0, lastRow: 4, firstCol: 5, lastCol: 5 } }]])
			expect(() => report.updatePivotTable('N', { source: { ranges } })).toThrow(/invalid-(pivot-source|range)/);
		expect(document.serialize()).toEqual(before);
	});

	it('run the example of the Excel guide', () => {
		const document = createXls();
		const quarter = (name: string, values: number[][]): string => {
			const sheet = document.addSheet(name);
			const rows = [['', 'Tea', 'Milk'], ['North', ...values[0]!], ['South', ...values[1]!]];
			sheet.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value: value === '' ? null : value }))));
			return sheet.name;
		};
		quarter('Q1', [[1, 2], [3, 4]]);
		quarter('Q2', [[10, 20], [30, 40]]);
		const report = document.sheets[0]!;
		const range = { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 2 };
		report.addPivotTable({
			name: 'Year',
			row: 3,
			col: 0,
			source: {
				ranges: [
					{ sheet: 'Q1', range, items: ['First quarter'] },
					{ sheet: 'Q2', range, items: ['Second quarter'] },
				],
			},
			rows: ['Row'],
			columns: ['Column'],
			pages: ['Page1'],
			values: [{ field: 'Value' }],
		});
		expect(grid(document, 0, 5)).toEqual([['North', 22, 11, 33], ['South', 44, 33, 77], ['Grand Total', 66, 44, 110]]);
	});
});

describe('pivot charts', () => {
	const cache = (document: XlsDocument, sheet: number) =>
		document.workbook.sheets[sheet]!.charts[0]!.series.map(({ values, categories }) => [categories?.cache, values?.cache]);

	it('follow their table when it is refreshed, renamed and copied', () => {
		const document = load('consolidated');
		const report = document.sheets[4]!;
		expect(document.workbook.sheets[4]!.charts[0]!.unsupported).toContain('pivot chart');
		report.name = "Bob's charts";
		document.sheets[0]!.setCell(1, 3, 102);
		report.refreshPivotTable('TCh');
		const names = ['x', 'y', 'z', 'Grand Total'];
		expect(cache(document, 4)).toEqual([[names, [110, 18, null, 128]], [names, [13, 36, 23, 72]]]);
		report.updatePivotTable('TCh', { columns: [] });
		expect(cache(document, 4)).toEqual([[names, [123, 54, 23, 200]]]);
		const copy = report.copy('Copy');
		copy.removePivotTable('TCh');
		const kinds = document.workbook.sheets.filter(({ charts }) => charts.length).map(({ name, charts }) => [name, charts[0]!.unsupported.includes('pivot chart')]);
		expect(kinds).toEqual([["Bob's charts", true], ['Copy', false]]);
		// Excel shows no point for the total row, so the plain chart that it leaves behind has none.
		expect(cache(document, 5)).toEqual([[names.slice(0, 3), [123, 54, 23]]]);
		reopen(document);
	});

	it.each([['pivot-consolidated', 'Ch', 'TCh'], ['chart-drawings', 'Pivot', 'Table']])('get the points and names that Excel stored in %s', (file, sheet, table) => {
		const document = parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-${file}.xls`, import.meta.url))));
		const tab = document.workbook.sheets.findIndex(({ name }) => name === sheet);
		const series = () => document.workbook.sheets[tab]!.charts[0]!.series.map(({ name, categories, values }) => [name, categories, values]);
		const stored = series();
		document.sheets[tab]!.refreshPivotTable(table);
		expect(series()).toEqual(stored);
		// Without a total row there is no such point.
		document.sheets[tab]!.updatePivotTable(table, { grandTotals: { rows: true, columns: false } });
		expect(series()[0]![1]).toEqual({ cache: (stored[0]![1] as { cache: string[] }).cache.slice(0, -1) });
		reopen(document);
	});

	it('become plain charts with the names and points that Excel shows', () => {
		const plain = [['p', ['x', 'y', 'z'], [10, 18, null]], ['q', ['x', 'y', 'z'], [13, 36, 23]]];
		const shown = (document: XlsDocument) => {
			const chart = document.workbook.sheets.flatMap(({ name, charts }) => (name === 'Ch' ? charts : []))[0]!;
			expect(chart.unsupported).toEqual([]);
			return chart.series.map(({ name, categories, values }) => [(name as { text: string }).text, categories?.cache, values?.cache]);
		};
		const document = load('consolidated');
		document.sheets[4]!.removePivotTable('TCh');
		expect(shown(document)).toEqual(plain);
		reopen(document);
	});

	it('leave no data behind when their sheets are removed', () => {
		const document = load('consolidated');
		const stream = (name: string): boolean => readCompoundFileStream(document.serialize(), ['_SX_DB_CUR', name]) !== undefined;
		expect(['0001', '0002', '0003', '0004'].map(stream)).toEqual([true, true, true, true]);
		document.sheets[2]!.remove();
		document.sheets[1]!.remove();
		expect(['0001', '0002', '0003', '0004'].map(stream)).toEqual([false, false, true, true]);
		// Their positions among the caches have changed.
		document.sheets[1]!.refreshPivotTable('TCons');
		document.sheets[2]!.refreshPivotTable('TCh');
		reopen(document);
	});
});

describe('pivot sources and versions', () => {
	it('take a name that belongs to a sheet, which cannot be removed meanwhile', () => {
		const document = create({ rows: ['Kind'] });
		const [data, report] = document.sheets;
		document.defineName('Src', `'${data!.name}'!$A$1:$D$5`, { sheet: 0 });
		report!.updatePivotTable('P', { source: { sheet: data!.name, name: 'Src' }, rows: ['Kind'] });
		expect(() => document.removeName('Src', { sheet: 0 })).toThrow('name-in-use');
		report!.removePivotTable('P');
		document.removeName('Src', { sheet: 0 });
		reopen(document);
	});

	it('reads the cells of a calculated name again at each refresh', () => {
		const document = create({ rows: ['Kind'] });
		const [data, report] = document.sheets;
		document.defineName('Rows', `OFFSET('${data!.name}'!$A$1,0,0,COUNTA('${data!.name}'!$A:$A),4)`);
		report!.updatePivotTable('P', { source: { name: 'Rows' } });
		expect(grid(document, 1).at(-1)).toEqual(['Grand Total', 68]);
		data!.setCells([DAY, 'd', 100, 1].map((value, col) => ({ row: 5, col, value })));
		data!.cell(5, 0)!.setStyle({ numFmt: 'm/d/yyyy' });
		report!.refreshPivotTable('P');
		expect(grid(document, 1).at(-1)).toEqual(['Grand Total', 168]);
		reopen(document);
	});

	it('lays a table out again from its stored data when the source is another workbook', () => {
		const bytes = create({ rows: ['Kind'] }).serialize();
		const stream = parseXlsStream(readCompoundFileStream(bytes, ['Workbook'])!);
		const source = stream.globals.find(({ op }) => op === 0x0051)!;
		const file = new TextEncoder().encode('\u0001[b.xls]Data');
		source.data = Uint8Array.of(...source.data.slice(0, 6), file.length, 0, 0, ...file);
		const moved = resizeCompoundFileStream(bytes, ['Workbook'], serializeXlsStream(stream));
		if (!moved.ok) throw new Error('fixture');
		const document = parseXls(moved.bytes);
		document.sheets[0]!.setCell(1, 2, 500);
		const report = document.sheets[1]!;
		expect(() => report.refreshPivotTable('P')).toThrow('pivot-source-not-supported');
		report.updatePivotTable('P', { rows: ['Kind'], values: [{ field: 'Unit cost', function: 'max' }] });
		expect(grid(document, 1, 5)).toEqual([['a', 40], ['b', 20], ['c', 30], ['Grand Total', 40]]);
		report.updatePivotTable('P', { values: [{ field: 'Qty' }] });
		expect(grid(document, 1, 5).at(-1)).toEqual(['Grand Total', 68]);
		reopen(document);
	});

	it('gives up the settings of Excel 2007 only when asked', () => {
		const bytes = create({ rows: ['Kind'] }).serialize();
		const stream = parseXlsStream(readCompoundFileStream(bytes, ['Workbook'])!);
		const { records } = stream.substreams[1]!;
		const { end } = viewRanges(records)[0]!;
		// `SXAddl_SXCView_SXDVer12Info`, which only newer versions write.
		records.splice(end - 1, 0, rec(0x0864, Uint8Array.of(0x64, 8, 0, 0, 0, 2, 3, 0x41, 0, 0, 0, 0)));
		const resized = resizeCompoundFileStream(bytes, ['Workbook'], serializeXlsStream(stream));
		if (!resized.ok) throw new Error('fixture');
		// They also clear the flag that lets older versions refresh the table.
		const cacheOf = (file: Uint8Array): Uint8Array => new Uint8Array(readCompoundFileStream(file, ['_SX_DB_CUR', '0001'])!);
		const stored = cacheOf(resized.bytes);
		expect(stored[10]! & 0x20).toBe(0x20);
		stored[10]! &= ~0x20;
		const newer = resizeCompoundFileStream(resized.bytes, ['_SX_DB_CUR', '0001'], stored);
		const document = parseXls(newer.bytes);
		const report = document.sheets[1]!;
		expect(() => report.refreshPivotTable('P')).toThrow('pivot-version-not-supported');
		expect(document.dirty).toBe(false);
		report.updatePivotTable('P', { classic: true, rows: ['Kind', 'Qty'] });
		// Without it Excel answers a refresh with an error.
		expect(cacheOf(document.serialize())[10]! & 0x20).toBe(0x20);
		report.refreshPivotTable('P');
		reopen(document);
	});
});
