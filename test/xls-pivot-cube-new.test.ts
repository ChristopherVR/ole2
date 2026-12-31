import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError } from '../src/ole2-document-error.js';
import { createXls, parseXls } from '../src/index.js';
import { mergedOrder } from '../src/legacy-excel-pivot-cube.js';
import type { XlsPivotCube, XlsPivotCubeMember, XlsPivotCubeSource } from '../src/xls-document.js';
import type { XlsWorkbook } from '../src/types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

type Member = [name: string, caption: string];
interface Made {
	name: string;
	rows: string[];
	columns: string[];
	values: string[];
	pages?: Record<string, Member>;
	calculated?: boolean;
	cells: [Record<string, Member[]>, Record<string, number>][];
}
const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-pivot-cube-new.${name}`, import.meta.url)));
const asked = JSON.parse(new TextDecoder().decode(file('json'))) as { source: XlsPivotCubeSource; formats: Record<string, string>; properties: Record<string, Record<string, string>>; tables: Made[] };
const excel = parseXls(file('xls')).workbook;
const { source } = asked;

const member = ([name, caption]: Member): XlsPivotCubeMember => ({ name, caption, ...(asked.properties[name] ? { properties: asked.properties[name] } : {}) });
const results = (table: Made): XlsPivotCube => ({
	cells: table.cells.map(([at, values]) => ({ at: Object.fromEntries(Object.entries(at).map(([name, path]) => [name, path.map(member)])), values })),
	pages: Object.fromEntries(Object.entries(table.pages ?? {}).map(([name, one]) => [name, member(one)])),
	formats: asked.formats,
	...(table.calculated ? { calculatedMembers: true } : {}),
});
/** A table forgets the levels of a hierarchy that it does not show. */
const levels = Object.fromEntries(source.hierarchies.flatMap(({ name, levels: own }) => (own ? [[name, own]] : [])));
const settings = (table: Made) => ({
	rows: table.rows,
	columns: table.columns,
	pages: Object.keys(table.pages ?? {}),
	values: table.values.map((field) => ({ field })),
	cube: results(table),
});
const add = (sheet: ReturnType<typeof parseXls>['sheets'][number], table: Made, at: { row: number; col: number } = { row: 7, col: 1 }): void =>
	sheet.addPivotTable({ name: table.name, ...at, source, ...settings(table) });
const known = (name: string): Made => asked.tables.find((table) => table.name === name)!;

const cells = (workbook: XlsWorkbook, name: string): string[] =>
	workbook.sheets
		.find((sheet) => sheet.name === name)!
		.cells.map(({ row, col, value, xf }) => `${String(row).padStart(3)},${col} ${JSON.stringify(typeof value === 'number' ? Number(value.toPrecision(12)) : value)} ${workbook.xfs[xf]!.numFmt}`)
		.sort();
const model = (workbook: XlsWorkbook, name: string) => {
	const [table] = workbook.sheets.find((sheet) => sheet.name === name)!.pivotTables!;
	return { ...table, cube: { ...table!.cube, connection: undefined } };
};
const reason = (run: () => void): string => {
	try {
		run();
	} catch (error) {
		if (error instanceof UnsupportedOle2EditError) return error.reason;
		throw error;
	}
	return 'none';
};
const fresh = () => {
	const document = createXls();
	return { document, sheet: document.sheets[0]! };
};

describe('new pivot tables on OLAP cubes', () => {
	it('are the same as those of Excel, in every cell and in what the file says about the cube', () => {
		const document = createXls();
		for (const table of asked.tables) add(document.addSheet(table.name), table);
		const saved = document.serialize();
		checkXlsPointers(saved);
		const { workbook } = parseXls(saved);
		for (const { name } of asked.tables) {
			expect(cells(workbook, name), name).toEqual(cells(excel, name));
			expect(model(workbook, name), name).toEqual(model(excel, name));
		}
	});

	it('can be made from what another table says about its cube', () => {
		const { document, sheet } = fresh();
		const { cube, source: from } = excel.sheets.find(({ name }) => name === 'Twice')!.pivotTables![0]!;
		expect(from).toEqual({ type: 'query', query: 'Sales' });
		expect(cube!.connection).toContain('MSOLAP');
		sheet.addPivotTable({ name: 'Twice', row: 7, col: 1, source: { ...cube!, cube: 'Sales', connection: cube!.connection! }, ...settings(known('Twice')) });
		expect(cells(document.workbook, sheet.name)).toEqual(cells(excel, 'Twice'));
		expect(document.workbook.sheets[0]!.pivotTables![0]!.cube).toEqual(cube);
	});

	it('are refreshed, laid out again and removed like others', () => {
		const { document, sheet } = fresh();
		add(sheet, known('Growth'));
		sheet.updatePivotTable('Growth', { ...settings(known('Twice')), cube: { ...results(known('Twice')), levels } });
		expect(cells(document.workbook, sheet.name)).toEqual(cells(excel, 'Twice'));
		const again = parseXls(document.serialize());
		again.sheets[0]!.refreshPivotTable('Growth', { cube: results(known('Twice')) });
		expect(cells(again.workbook, sheet.name)).toEqual(cells(excel, 'Twice'));
		again.sheets[0]!.removePivotTable('Growth');
		checkXlsPointers(again.serialize());
		expect(parseXls(again.serialize()).workbook.sheets[0]!.pivotTables ?? []).toEqual([]);
		expect(again.getBytes().length).toBeLessThan(document.serialize().length);
	});

	it('have data of their own, also on a copied sheet', () => {
		const { document, sheet } = fresh();
		add(sheet, known('Set'));
		add(sheet, { ...known('Growth'), name: 'Second' }, { row: 40, col: 1 });
		const copy = sheet.copy('Copy');
		expect(cells(document.workbook, 'Copy')).toEqual(cells(document.workbook, sheet.name));
		copy.updatePivotTable('Set', { ...settings(known('Pairs')), cube: { ...results(known('Pairs')), levels } });
		sheet.refreshPivotTable('Set', { cube: results(known('Set')) });
		const name = (sheets: XlsWorkbook, at: number): string[] => sheets.sheets[at]!.pivotTables!.map(({ rows, fields }) => fields[rows[0]! as unknown as number]?.name ?? String(rows[0]));
		expect(name(document.workbook, 0)[0]).not.toBe(name(document.workbook, 1)[0]);
		document.removeSheet(0);
		const saved = document.serialize();
		checkXlsPointers(saved);
		const left = parseXls(saved);
		expect(left.workbook.sheets[0]!.pivotTables).toHaveLength(2);
		left.sheets[0]!.refreshPivotTable('Second', { cube: results(known('Growth')) });
		checkXlsPointers(left.serialize());
	});

	it('are sorted by captions, and members stay open where the sort puts them', () => {
		const { document, sheet } = fresh();
		sheet.addPivotTable({ name: 'Twice', row: 7, col: 1, source, ...settings(known('Twice')), fields: { '[Place].[Geo].[Country Level]': { sort: 'descending' } } });
		const labels = (): unknown[] => document.workbook.sheets[0]!.cells.filter(({ row, col, value }) => col === 1 && row > 8 && value !== null).map(({ value }) => value);
		expect(labels()).toEqual(['Sudland', 'Norland', 'North', 'West', 'Grand Total']);
		sheet.refreshPivotTable('Twice', { cube: results(known('Twice')) });
		expect(labels()).toEqual(['Sudland', 'Norland', 'North', 'West', 'Grand Total']);
	});

	it('takes the order of members from the levels, or from the parts that the cells show', () => {
		const [a, b, c, d] = ['a', 'b', 'c', 'd'].map((name) => ({ name })) as [{ name: string }, { name: string }, { name: string }, { name: string }];
		const names = (steps: ({ name: string } | undefined)[]): string => mergedOrder(steps).map(({ name }) => name).join('');
		expect(names([b, d, undefined, a, b, c, d])).toBe('abcd');
		expect(names([a, c, undefined, b, c, undefined, c, d])).toBe('abcd');
		expect(names([b, undefined, a, b])).toBe('ab');
		expect(names([c, a, c, b])).toBe('cab');
		const { document, sheet } = fresh();
		const order = { '[Goods].[Item]': [{ name: '[Goods].[Item].[Item]', caption: 'Item', members: [{ name: '[Goods].[Item].&[Tea]', caption: 'Tea' }, { name: '[Goods].[Item].&[Salt]', caption: 'Salt' }] }] };
		const hot = settings(known('Hot'));
		sheet.addPivotTable({ name: 'Hot', row: 7, col: 1, source, ...hot, cube: { ...hot.cube, levels: order } });
		const items = document.workbook.sheets[0]!.cells.filter(({ row, col }) => col === 1 && row > 7).map(({ value }) => value);
		expect(items.indexOf('Tea')).toBeLessThan(items.indexOf('Salt'));
		expect(items).toHaveLength(known('Hot').cells.length);
	});

	it('refuses what a cube cannot do, with the reason', () => {
		const { sheet } = fresh();
		const make = (change: object, of: object = {}) => reason(() => sheet.addPivotTable({ name: 'No', row: 7, col: 1, ...settings(known('Set')), source: { ...source, ...of }, ...change }));
		expect(make({ cube: undefined })).toBe('pivot-cube-needs-cells');
		expect(make({ pages: ['[Big Towns]'], rows: [] })).toBe('pivot-cube-cannot-filter-by-set');
		expect(make({ rows: ['Growth'] })).toBe('pivot-cube-key-indicator-needs-measures');
		expect(make({ rows: ['[Nowhere]'] })).toBe('pivot-field-not-found');
		expect(make({}, { cube: '' })).toBe('invalid-pivot-source');
		expect(make({}, { connection: undefined })).toBe('invalid-pivot-source');
		expect(make({}, { hierarchies: [] })).toBe('invalid-pivot-source');
		expect(make({}, { hierarchies: [...source.hierarchies, source.hierarchies[0]!] })).toBe('invalid-pivot-source');
		expect(make({}, { hierarchies: source.hierarchies.map(({ all: _, ...item }) => item) })).toBe('pivot-cube-needs-member-for-all');
		expect(make({ rows: ['[Pairs]'] }, { hierarchies: source.hierarchies.map(({ levels: _, ...item }) => item) })).toBe('pivot-cube-needs-levels');
		expect(make({ calculatedFields: { Twice: '=Units*2' } })).toBe('invalid-pivot-cube');
		expect(make({ fields: { '[Time].[Yr].[Yr]': { subtotals: ['average'] } } })).toBe('pivot-cube-subtotal-function');
		expect(sheet.document.workbook.sheets[0]!.pivotTables ?? []).toEqual([]);
	});

	it('writes levels with thousands of members in time', () => {
		const { document, sheet } = fresh();
		const [town, units] = ['[Shop].[Town]', '[Measures].[Units]'];
		const count = 6000;
		const list = Array.from({ length: count }, (_, i) => ({ at: { [town]: { name: `${town}.&[${i}]`, caption: `T${i}` } }, values: { [units]: i } }));
		const cube = { cells: [{ values: { [units]: 1 } }, ...list] };
		const small: XlsPivotCubeSource = {
			cube: 'Big',
			connection: 'OLEDB;Provider=MSOLAP;Data Source=server;Initial Catalog=Shop',
			hierarchies: [{ name: town, caption: 'Town', kind: 'attribute', all: `${town}.[All]` }, { name: units, caption: 'Units', kind: 'measure' }],
		};
		sheet.addPivotTable({ name: 'Big', row: 3, col: 0, source: small, rows: [town], values: [{ field: units }], cube });
		const again = parseXls(document.serialize());
		again.sheets[0]!.refreshPivotTable('Big', { cube });
		expect(again.workbook.sheets[0]!.pivotTables![0]!.range.lastRow).toBe(3 + count + 1);
		checkXlsPointers(again.serialize());
	}, 20000);
});
