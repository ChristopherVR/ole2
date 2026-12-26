import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsConditionalRuleInput, type XlsConditionValue, type XlsDocument, type XlsFilter, type XlsSheetNode } from '../src/index.js';
import { readList } from '../src/legacy-excel-list-codec.js';
import { isListRecord, joinList } from '../src/legacy-excel-list-record.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-lists.xls', import.meta.url))));
const sheetOf = (document: XlsDocument, name: string): XlsSheetNode => document.sheets.find((sheet) => sheet.name === name)!;
const hidden = (sheet: XlsSheetNode): number[] => sheet.document.workbook.sheets[sheet.index]!.rows.filter((row) => row.hidden).map(({ row }) => row);
const ROWS = [
	['Item', 'Price', 'Qty', 'Flag'], ['Tea', 4, 3, true], ['Milk', 5, 2, false], ['Salt', 6, 1, true], [null, 7, 5, false], ['Toast', 8, 4, true],
];
const AREA = { firstRow: 1, lastRow: 6, firstCol: 1, lastCol: 4 };
function filled(): { document: XlsDocument; sheet: XlsSheetNode } {
	const document = createXls();
	const sheet = document.sheets[0]!;
	sheet.setCells(ROWS.flatMap((row, i) => row.flatMap((value, j) => (value === null ? [] : [{ row: i + 1, col: j + 1, value }]))));
	return { document, sheet };
}
function reopened(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	return parseXls(bytes);
}

describe('XLS lists', () => {
	it('reads what Excel stores for a table', () => {
		const document = load();
		expect(sheetOf(document, 'Totals').lists).toMatchObject([
			{
				name: 'Goods', headerRow: true, totalRow: true, filterButtons: true, style: { name: 'TableStyleLight9', firstColumn: true, rowStripes: true },
				fields: [{ name: 'Item', total: 'none' }, { name: 'Price', total: 'average' }, { name: 'Qty', total: 'sum' }, { name: 'Flag', total: 'custom' }],
			},
		]);
		expect(sheetOf(document, 'Filters').lists[0]!.fields).toMatchObject([
			{ filter: { type: 'values', values: ['Milk', 'Salt', 'Tea'] } },
			{ filter: { type: 'custom', criteria: [{ operator: '>', value: 4 }, { operator: '<=', value: 6 }], join: 'and' } }, {}, {},
		]);
		expect(sheetOf(document, 'Colour').lists[0]!.fields![1]!.filter).toEqual({ type: 'color', of: 'fill', rgb: 'FF0000' });
		expect(sheetOf(document, 'Bare').lists[0]).toMatchObject({ headerRow: false, filterButtons: false, style: { columnStripes: true } });
		expect(sheetOf(document, 'Bare').lists[0]!.style!.name).toBeUndefined();
	});

	it('hides the rows that Excel hides', () => {
		const excel = load();
		for (const name of ['Filters', 'Colour']) {
			const sheet = sheetOf(excel, name);
			const before = hidden(sheet);
			const list = sheet.lists[0]!;
			const filters = Object.fromEntries(list.fields!.map(({ name: column, filter }) => [column, { filter: filter ?? null }]));
			sheet.updateList(list.name, { columns: Object.fromEntries(list.columns.map((column) => [column, { filter: null }])) });
			expect(hidden(sheet)).toEqual([]);
			sheet.updateList(list.name, { columns: filters });
			expect(hidden(sheet)).toEqual(before);
		}
		reopened(excel);
	});

	it('makes, changes and removes lists', () => {
		const { document, sheet } = filled();
		sheet.addList({ range: AREA, columns: { Price: { total: 'average' } }, totalRow: true });
		expect(sheet.lists[0]).toMatchObject({ name: 'Table1', range: { ...AREA, lastRow: 7 }, columns: ['Item', 'Price', 'Qty', 'Flag'] });
		expect(sheet.cell(7, 1).value).toBe('Total');
		expect(sheet.cell(7, 2).formula).toBe('SUBTOTAL(101,C3:C7)');
		sheet.updateList('table1', { name: 'Stock', style: { lastColumn: true }, columns: { Flag: { name: 'Ready' }, Qty: { total: 'max' } } });
		expect(sheet.lists[0]).toMatchObject({ name: 'Stock', columns: ['Item', 'Price', 'Qty', 'Ready'], style: { name: 'TableStyleMedium2', lastColumn: true } });
		expect(sheet.cell(1, 4).value).toBe('Ready');
		sheet.updateList('Stock', { totalRow: false, range: { ...AREA, lastRow: 7 } }) ;
		expect(sheet.lists[0]).toMatchObject({ totalRow: false });
		expect(sheet.cell(7, 2).formula).toBeUndefined();
		sheet.updateList('Stock', { headerRow: false });
		expect(sheet.lists[0]).toMatchObject({ headerRow: false, filterButtons: false, range: { firstRow: 2 } });
		expect(sheet.cell(1, 1).value).toBeNull();
		sheet.updateList('Stock', { headerRow: true });
		expect(sheet.cell(1, 4).value).toBe('Ready');
		const again = reopened(document);
		again.sheets[0]!.removeList('Stock');
		expect(again.sheets[0]!.lists).toEqual([]);
		expect(again.sheets[0]!.cell(2, 1).value).toBe('Tea');
		again.sheets[0]!.addList({ range: AREA, name: 'Next' });
		again.sheets[0]!.removeList('Next', { clear: true });
		expect(again.sheets[0]!.cell(2, 1).value).toBeNull();
		reopened(again);
	});

	it('names columns that have no usable header', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells([{ row: 0, col: 0, value: 'A' }, { row: 0, col: 1, value: 'a' }, { row: 0, col: 2, value: 42 }]);
		sheet.addList({ range: { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 3 } });
		expect(sheet.lists[0]!.columns).toEqual(['A', 'a2', '42', 'Column4']);
		expect([0, 1, 2, 3].map((col) => sheet.cell(0, col).value)).toEqual(['A', 'a2', '42', 'Column4']);
		sheet.cell(0, 1).value = 'B';
		expect(sheet.lists[0]!.columns).toEqual(['A', 'B', '42', 'Column4']);
		sheet.setCell(0, 3, 'D');
		expect(sheet.lists[0]!.columns).toEqual(['A', 'B', '42', 'D']);
	});

	it('refuses lists that Excel does not allow', () => {
		const { document, sheet } = filled();
		sheet.addList({ range: AREA });
		const before = document.serialize();
		const { lastCol } = AREA;
		expect(() => sheet.addList({ range: { firstRow: 5, lastRow: 9, firstCol: lastCol, lastCol } })).toThrow('list-overlap');
		expect(() => sheet.addList({ range: { firstRow: 0, lastRow: 3, firstCol: 6, lastCol: 7 }, name: 'table1' })).toThrow('name-in-use');
		expect(() => sheet.addList({ range: { firstRow: 0, lastRow: 0, firstCol: 6, lastCol: 7 } })).toThrow('list-needs-data-row');
		expect(() => sheet.updateList('Other', {})).toThrow('list-not-found');
		expect(() => sheet.updateList('Table1', { columns: { None: {} } })).toThrow('list-column-not-found');
		expect(() => sheet.updateList('Table1', { columns: { Price: { name: 'item' } } })).toThrow('invalid-list-column');
		expect(() => sheet.updateList('Table1', { columns: { Price: { total: 'sum' } } })).toThrow('list-has-no-total');
		expect(() => sheet.setAutoFilter(AREA)).toThrow('list-overlap');
		expect(document.serialize()).toEqual(before);
	});
});

describe('structured references', () => {
	it('stores the references that Excel stores', () => {
		const document = load();
		const sheet = sheetOf(document, 'Refs');
		// Column H shows each formula as text and G has what Excel made of it.
		const rows = [2, 3, 4, 5, 6, 7, 8, 9, 10];
		for (const row of rows) {
			const written = sheet.cell(row, 7).value as string;
			const stored = sheet.cell(row, 6).formula;
			sheet.setFormula(row, 9, written, 0);
			expect(sheet.cell(row, 9).formula, written).toBe(stored);
		}
		document.recalculate();
		for (const row of rows) expect(sheet.cell(row, 9).value).toEqual(sheet.cell(row, 6).value);
		reopened(document);
	});

	it('works from other sheets and in names, and refuses unknown parts', () => {
		const { document, sheet } = filled();
		document.addSheet('Other');
		sheet.addList({ range: AREA, name: 'T' });
		const other = document.sheets[1]!;
		other.setFormula(0, 0, 'SUM(T[Price])', 0);
		document.defineName('Prices', 'T[Price]');
		expect(document.workbook.names.at(-1)!.formula).toMatch(/\$C\$3:\$C\$7$/);
		expect(() => other.setFormula(1, 0, 'SUM(T[None])', 0)).toThrow();
		expect(() => other.setFormula(1, 0, 'SUM(U[Price])', 0)).toThrow();
		document.recalculate();
		expect(other.cell(0, 0).value).toBe(30);
	});
});

describe('sheet filters', () => {
	it('reads the filters of Excel and hides the same rows', () => {
		const document = load();
		for (const name of ['Values', 'Dynamic']) {
			const sheet = sheetOf(document, name);
			const { range, columns } = sheet.autoFilter!;
			const before = hidden(sheet);
			expect(before.length).toBeGreaterThan(0);
			const filters = Object.fromEntries(columns.flatMap(({ col, filter }) => (filter ? [[col, filter]] : [])));
			sheet.setAutoFilter(null);
			expect(sheet.autoFilter).toBeUndefined();
			expect(hidden(sheet)).toEqual([]);
			sheet.setAutoFilter(range, { filters });
			expect(hidden(sheet)).toEqual(before);
			expect(sheet.autoFilter).toEqual({ range, columns });
		}
		reopened(document);
	});

	it('keeps one filter for each sheet and refuses what has no place', () => {
		const { document, sheet } = filled();
		expect(() => sheet.setAutoFilter(null)).toThrow('filter-not-found');
		sheet.setAutoFilter(AREA, { filters: { 2: { type: 'custom', criteria: [{ operator: '>', value: 6 }] } } });
		expect(hidden(sheet)).toEqual([2, 3, 4]);
		sheet.setAutoFilter({ ...AREA, lastCol: 2 });
		expect(hidden(sheet)).toEqual([]);
		expect(sheet.autoFilter!.columns).toHaveLength(2);
		expect(() => sheet.setAutoFilter(AREA, { filters: { 9: { type: 'top', count: 1 } } })).toThrow('invalid-filter');
		reopened(document);
	});
});

describe('query tables', () => {
	const rows = { columns: ['Item', 'Price'], rows: [['Salt', 6], ['Tea', 4], ['Milk', 5]] };

	it('reads sources and refreshes with the rows of the caller', () => {
		const document = load();
		const text = sheetOf(document, 'Text query');
		expect(text.queryTables).toEqual([
			{
				name: 'Items', range: { firstRow: 1, lastRow: 3, firstCol: 1, lastCol: 2 }, headerRow: true, rowNumbers: false, refreshOnOpen: false,
				source: { type: 'text', path: 'C:\\Data\\items.csv', delimiters: { comma: true }, qualifier: '"', codePage: 1252, startLine: 2, decimal: '.', thousands: ',' },
			},
		]);
		text.refreshQueryTable('Items', rows);
		expect(text.queryTables[0]!.range).toEqual({ firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 2 });
		expect(text.cell(4, 1).value).toBe('Milk');
		const list = sheetOf(document, 'List query');
		expect(list.queryTables).toMatchObject([{ list: 'Fetched', source: { type: 'odbc', command: 'select * from items.csv' } }]);
		list.refreshQueryTable('ExternalData_1', { columns: ['Item', 'Stock'], rows: [['Tea', 1]] });
		expect(list.lists[0]).toMatchObject({ range: { lastRow: 2 }, columns: ['Item', 'Stock'], source: 'query' });
		expect(() => list.cell(3, 1)).toThrow('cell-not-found');
		expect(() => list.removeList('Fetched')).toThrow('list-is-query');
		reopened(document);
	});

	it('adds and removes each kind', () => {
		const sources = [
			{ type: 'text', path: 'C:\\Data\\items.csv', delimiters: { semicolon: true }, qualifier: '', codePage: 65001 },
			{ type: 'web', url: 'https://example.com/items' },
			{ type: 'odbc', connection: `DSN=Items;${'Note=x;'.repeat(60)}`, command: 'select * from items' },
			{ type: 'oledb', connection: 'Provider=Example;Data Source=items', command: 'select * from items' },
		] as const;
		const document = createXls({ sheets: sources.map(({ type }) => type) });
		sources.forEach((source, i) => {
			const sheet = document.sheets[i]!;
			sheet.addQueryTable({ row: 2, col: 1, source, ...rows, ...(i > 1 ? { list: { name: `List${i}` } } : {}) });
			expect(sheet.queryTables).toMatchObject([{ name: 'ExternalData_1', source, range: { firstRow: 2, lastRow: 5, firstCol: 1, lastCol: 2 } }]);
		});
		const again = reopened(document);
		again.sheets.forEach((sheet, i) => {
			expect(sheet.lists).toHaveLength(i > 1 ? 1 : 0);
			sheet.removeQueryTable('ExternalData_1', { clear: i % 2 === 1 });
			expect(sheet.queryTables).toEqual([]);
			expect(sheet.cell(3, 1).value).toBe(i % 2 ? null : 'Salt');
		});
		expect(again.workbook.names).toEqual([]);
		reopened(again);
	});

	it('filters by dates and icons as Excel does', () => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-filters.xls', import.meta.url))));
		const filters = document.sheets.map((sheet) => sheet.autoFilter!.columns[0]!.filter!);
		expect(filters).toEqual([
			{ type: 'values', values: ['text'], dates: [{ year: 2021 }, { year: 2020, month: 1, day: 1, hour: 18 }, { year: 2020, month: 2 }] },
			{ type: 'icon', icons: '3Arrows', icon: 1 },
			{ type: 'icon', icons: '3Flags', icon: 0 },
			{ type: 'icon', icons: '5Arrows', icon: 1 },
			{ type: 'icon' },
		]);
		document.sheets.forEach((sheet, i) => {
			const { range } = sheet.autoFilter!;
			const before = hidden(sheet);
			expect(before.length).toBeGreaterThan(0);
			sheet.setAutoFilter(range, {});
			expect(hidden(sheet)).toEqual([]);
			sheet.setAutoFilter(range, { filters: { 0: filters[i]! } });
			expect(hidden(sheet)).toEqual(before);
		});
		expect(reopened(document).sheets.map((sheet) => sheet.autoFilter!.columns[0]!.filter)).toEqual(filters);
		const sheet = document.sheets[1]!;
		const { range } = sheet.autoFilter!;
		for (const filter of [
			{ type: 'icon', icons: '3Arrows', icon: 3 }, { type: 'icon', icon: 1 },
			{ type: 'values', values: [], dates: [{ year: 2020, day: 1 }] }, { type: 'values', values: [], dates: [{ year: 2020, month: 13 }] },
		] as XlsFilter[])
			expect(() => sheet.setAutoFilter(range, { filters: { 0: filter } })).toThrow('invalid-filter');
		// A rule above the icons that stops the others has to be calculated, which this one cannot be.
		sheet.removeConditionalFormat(0);
		sheet.addConditionalFormat([{ firstRow: 1, lastRow: 13, firstCol: 0, lastCol: 0 }], [
			{ type: 'expression', formula1: 'INFO("directory")<>""', style: {}, stopIfTrue: true }, { type: 'iconSet', iconSet: { icons: '3Arrows' } },
		]);
		expect(() => sheet.setAutoFilter(range, { filters: { 0: filters[1]! } })).toThrow('filter-not-supported');
	});

	it('filters by icons that start at results or have rules above them that stop', () => {
		const values = [3, 8, 1, 12, 5, 'text', 7, 2, null, 10, 6, true, 4, 11, 9];
		const cells = [
			{ row: 0, col: 0, value: 'Head' }, ...values.map((value, i) => ({ row: i + 1, col: 0, value })),
			...[3, 4, 'word', 33, 67, 0.5, 9].map((value, i) => ({ row: i + 1, col: 2, value })),
		];
		const range = { firstRow: 0, lastRow: 15, firstCol: 0, lastCol: 0 };
		// Where the icons start, the rules above, and the rows that Excel 16 leaves for each icon and for none.
		const cases: [XlsConditionValue[] | undefined, Partial<XlsConditionalRuleInput>[], string[]][] = [
			[[{ type: 'number', formula: '=$C$2+1' }, { type: 'number', formula: '=$C$3*2' }], [], ['2,4,9', '6,8,12,14', '3,5,11,15,16', '7,10,13']],
			[[{ type: 'number', formula: '=$C$4' }, { type: 'number', value: 8 }], [], ['', '', '', '2,3,4,5,6,7,8,9,10,11,12,13,14,15,16']],
			[[{ type: 'number', formula: '=$C$9' }, { type: 'number', value: 8 }], [], ['', '2,4,6,8,9,12,14', '3,5,11,15,16', '7,10,13']],
			[[{ type: 'number', formula: '=1/0' }, { type: 'number', value: 8 }], [], ['', '', '', '2,3,4,5,6,7,8,9,10,11,12,13,14,15,16']],
			[[{ type: 'formula', formula: '=AVERAGE($A$2:$A$16)' }, { type: 'formula', formula: '=MAX($A$2:$A$16)-1' }], [], ['2,4,6,9,12,14', '3,8,11,16', '5,15', '7,10,13']],
			[[{ type: 'percent', formula: '=$C$2*10' }, { type: 'percent', formula: '=$C$3*20' }], [], ['2,4,9,14', '3,6,8,12,16', '5,11,15', '7,10,13']],
			[[{ type: 'percentile', formula: '=33' }, { type: 'percentile', formula: '=67' }], [], ['', '', '2,3,4,5,6,8,9,11,12,14,15,16', '7,10,13']],
			[[{ type: 'percentile', formula: '=$C$5' }, { type: 'percentile', formula: '=$C$6' }], [], ['2,4,9,14', '3,6,8,12', '5,11,15,16', '7,10,13']],
			[[{ type: 'number', formula: '=$C$3*2' }, { type: 'number', formula: '=$C$2+1' }], [], ['2,4,9', '', '3,5,6,8,11,12,14,15,16', '7,10,13']],
			[undefined, [{ type: 'expression', formula1: '$A2>9', stopIfTrue: true }], ['2,4,9,14', '3,6,8,12', '16', '5,7,10,11,13,15']],
			[undefined, [{ type: 'expression', formula1: 'MOD($A2,2)=0', stopIfTrue: true }], ['2,4', '6,8', '15,16', '3,5,7,9,10,11,12,13,14']],
			[undefined, [{ type: 'expression', formula1: '1/($A2-5)>0', stopIfTrue: true }], ['2,4,9,14', '6', '', '3,5,7,8,10,11,12,13,15,16']],
			[undefined, [{ type: 'expression', formula1: 'IF($A2>6,"yes",0)', stopIfTrue: true }], ['2,4,9,14', '3,6,8,12', '5,11,15,16', '7,10,13']],
			[undefined, [{ type: 'cellIs', formula1: '$C$3', stopIfTrue: true, operator: 'greaterThan' }], ['2,4,9,14', '', '', '3,5,6,7,8,10,11,12,13,15,16']],
			[undefined, [{ type: 'cellIs', formula1: '8', stopIfTrue: true, operator: 'between', formula2: '$C$3' }], ['2,4,9', '', '5,11,15,16', '3,6,7,8,10,12,13,14']],
			[undefined, [{ type: 'cellIs', formula1: '8', stopIfTrue: true, operator: 'notBetween', formula2: '$C$3' }], ['14', '3,6,8,12', '', '2,4,5,7,9,10,11,13,15,16']],
			[undefined, [{ type: 'top10', top10: { rank: 3 }, stopIfTrue: true }], ['2,4,9,14', '3,6,8,12', '16', '5,7,10,11,13,15']],
			[undefined, [{ type: 'top10', top10: { rank: 40, percent: true, bottom: true }, stopIfTrue: true }], ['', '3,6,8,12', '5,11,15,16', '2,4,7,9,10,13,14']],
			[undefined, [{ type: 'top10', top10: { rank: 1, percent: true }, stopIfTrue: true }], ['2,4,9,14', '3,6,8,12', '11,15,16', '5,7,10,13']],
			[undefined, [{ type: 'expression', preset: 'aboveAverage', stopIfTrue: true }], ['2,4,9,14', '6,12', '', '3,5,7,8,10,11,13,15,16']],
			[undefined, [{ type: 'expression', formula1: '$A2>10', stopIfTrue: true }, { type: 'expression', formula1: '$A2<3', stopIfTrue: true }], ['2,14', '3,6,8,12', '11,16', '4,5,7,9,10,13,15']],
			[undefined, [{ type: 'expression', formula1: '$A2>9', stopIfTrue: false }], ['2,4,9,14', '3,6,8,12', '5,11,15,16', '7,10,13']],
		];
		for (const [starts, above, shown] of cases) {
			const sheet = createXls().sheets[0]!;
			sheet.setCells(cells);
			sheet.addConditionalFormat([{ ...range, firstRow: 1 }], [
				...above.map((rule) => ({ style: {}, ...rule }) as XlsConditionalRuleInput),
				{ type: 'iconSet', iconSet: { icons: '3Arrows', ...(starts ? { thresholds: starts.map((at) => ({ at })) } : {}) } },
			]);
			const rows = [0, 1, 2, undefined].map((icon) => {
				sheet.setAutoFilter(range, { filters: { 0: icon === undefined ? { type: 'icon' } : { type: 'icon', icons: '3Arrows', icon } } });
				const gone = new Set(hidden(sheet));
				return values.flatMap((_, i) => (gone.has(i + 1) ? [] : [i + 2])).join(',');
			});
			expect({ starts, above, rows }).toEqual({ starts, above, rows: shown });
		}
	});

	it('changes the columns of a list of an XML map as Excel does', () => {
		const tables = (): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-tables.xls', import.meta.url))));
		const range = { firstRow: 0, lastRow: 5, firstCol: 0, lastCol: 2 };
		const stored = (document: XlsDocument) => {
			const { records } = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!).substreams[document.sheets.findIndex(({ name }) => name === 'Mapped')]!;
			const list = readList(joinList(records, records.findIndex(({ op }) => isListRecord(op))))!;
			return { source: list.source, next: list.nextField, fields: list.fields.map(({ id, xmlType, flags, source, xml }) => [id, xmlType, flags, source, xml.length]) };
		};
		const wider = tables();
		sheetOf(wider, 'Mapped').updateList('Rows', { range });
		expect(stored(wider)).toEqual({ source: 2, next: 4, fields: [[1, 0x2125, 5, 'A', 24], [2, 0x210a, 5, 'B', 24], [3, 0, 1, '3', 0]] });
		const narrower = tables();
		sheetOf(narrower, 'Mapped').updateList('Rows', { range: { ...range, lastRow: 3, lastCol: 0 } });
		expect(stored(narrower)).toEqual({ source: 2, next: 3, fields: [[1, 0x2125, 5, 'A', 24]] });
		const plain = tables();
		sheetOf(plain, 'Mapped').updateList('Rows', { source: 'range' });
		expect(stored(plain)).toMatchObject({ source: 0, fields: [[1, 0, 1, 'A', 0], [2, 0, 1, 'B', 0]] });
		reopened(plain);
	});

	it('keeps merged cells out of lists', () => {
		const sheet = createXls().sheets[0]!;
		sheet.addList({ range: { firstRow: 0, lastRow: 3, firstCol: 0, lastCol: 1 } });
		expect(() => sheet.mergeCells({ firstRow: 3, lastRow: 3, firstCol: 1, lastCol: 2 })).toThrow('list-overlap');
		sheet.mergeCells({ firstRow: 6, lastRow: 6, firstCol: 0, lastCol: 1 });
		expect(() => sheet.addList({ range: { firstRow: 6, lastRow: 8, firstCol: 0, lastCol: 1 } })).toThrow('merged-cell');
	});

	it('writes over other cells only when told to', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.addQueryTable({ row: 0, col: 0, source: { type: 'web', url: 'https://example.com/' }, columns: ['A'], rows: [['x']] });
		sheet.setCell(2, 0, 'below');
		sheet.refreshQueryTable('ExternalData_1', { columns: ['A'], rows: [['x'], ['y']] });
		expect([sheet.cell(2, 0).value, sheet.cell(3, 0).value]).toEqual(['y', 'below']);
		sheet.refreshQueryTable('ExternalData_1', { columns: ['A'], rows: [['x'], ['y'], ['z']], overwrite: true });
		expect(sheet.cell(3, 0).value).toBe('z');
		expect(() => sheet.refreshQueryTable('ExternalData_1', { columns: ['A'], rows: [['x', 1]] })).toThrow('invalid-query-rows');
		expect(() => sheet.addQueryTable({ row: 9, col: 0, source: { type: 'web', url: 'https://example.com/' }, columns: ['A'], rows: [['x']], list: true })).toThrow('query-list-needs-database');
	});
});
