import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const bytes = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}`, import.meta.url)));
interface Shown {
	address: string;
	text: string[][];
}
const recorded = JSON.parse(new TextDecoder().decode(bytes('workbook-pivot-outside.json'))) as Record<'before' | 'after', Record<string, Shown>>;
const source = parseXls(bytes('workbook-pivot-source.xls')).workbook;
const path = 'workbook-pivot-source.xls';

/** What the cells of a table show, with numbers as Excel writes them in columns of this width. */
function shown(document: XlsDocument, tab: number, { text }: Shown): string[][] {
	return text.map((line, row) =>
		line.map((_, col) => {
			const { value } = document.sheets[tab]!.cell(3 + row, 1 + col);
			return value === null ? '' : typeof value === 'number' ? String(Number(value.toFixed(6))) : String(value);
		}),
	);
}
const rounded = ({ text }: Shown): string[][] => text.map((line) => line.map((item) => (/^-?\d+\.\d{6,}$/.test(item) ? String(Number(Number(item).toFixed(6))) : item)));

/** The rows a query on the other workbook gives. */
const rows = (): (string | number | Date | null)[][] =>
	Array.from({ length: 13 }, (_, row) =>
		Array.from({ length: 4 }, (_, col) => {
			const value = source.sheets[0]!.cells.find((cell) => cell.row === row && cell.col === col)?.value ?? null;
			if (col === 1 && row) return new Date(1899, 11, 30 + (value as number));
			return value as string | number | null;
		}),
	);

function reopen(document: XlsDocument): XlsDocument {
	const written = document.serialize();
	checkXlsPointers(written);
	return parseXls(written);
}

describe('pivot tables on data outside the workbook', () => {
	it('tells where the data is', () => {
		const sources = parseXls(bytes('workbook-pivot-outside.xls')).workbook.sheets.flatMap(({ pivotTables = [] }) => pivotTables.map((table) => table.source));
		const query = `SELECT * FROM \`Data set$\` WHERE Units > 0 AND ${Array.from({ length: 13 }, (_, i) => `Units <> ${-i - 1}`).join(' AND ')}`;
		expect(sources).toEqual([
			{ type: 'other', workbook: path, sheet: 'Data set', range: { firstRow: 0, lastRow: 12, firstCol: 0, lastCol: 3 } },
			{ type: 'other', workbook: path, name: 'Rows' },
			{ type: 'query', query, connection: expect.stringMatching(/^DBQ=C:\\Users\\Public\\ole2-fixture\\.*;PageTimeout=5;$/) },
		]);
	});

	it('refreshes them from a workbook or from rows as Excel does', () => {
		const document = parseXls(bytes('workbook-pivot-outside.xls'));
		const names = ['PRange', 'PName', 'PQuery'];
		names.forEach((name, i) => expect(shown(document, i + 1, recorded.before[name]!)).toEqual(rounded(recorded.before[name]!)));
		const asked: string[] = [];
		const externalWorkbook = (name: string) => (asked.push(name), source);
		document.sheets[1]!.refreshPivotTable('PRange', { externalWorkbook });
		document.sheets[2]!.refreshPivotTable('PName', { externalWorkbook });
		document.sheets[3]!.refreshPivotTable('PQuery', { data: rows() });
		expect(asked).toEqual([path, path]);
		const again = reopen(document);
		names.forEach((name, i) => expect(shown(again, i + 1, recorded.after[name]!)).toEqual(rounded(recorded.after[name]!)));
		// The rows serve for a range of another workbook too.
		const other = parseXls(bytes('workbook-pivot-outside.xls'));
		other.sheets[1]!.refreshPivotTable('PRange', { data: rows() });
		expect(shown(other, 1, recorded.after.PRange!)).toEqual(rounded(recorded.after.PRange!));
	});

	it('refuses what it cannot know', () => {
		const document = parseXls(bytes('workbook-pivot-outside.xls'));
		const [, range, , query] = document.sheets;
		expect(() => range!.refreshPivotTable('PRange')).toThrow('pivot-source-not-supported');
		expect(() => query!.refreshPivotTable('PQuery', { externalWorkbook: () => source })).toThrow('pivot-source-not-supported');
		expect(() => range!.refreshPivotTable('PRange', { externalWorkbook: () => ({ sheets: [] }) })).toThrow('sheet-not-found');
		for (const data of [[], [['Kind']], [['Kind', 'Day'], ['a']], [['Kind'], [Number.NaN]], [['Kind'], [{ error: 'nope' }]]])
			expect(() => query!.refreshPivotTable('PQuery', { data: data as never })).toThrow('invalid-pivot-data');
		expect(() => query!.refreshPivotTable('PQuery', { data: [['Other'], [1]] })).toThrow('pivot-field-not-in-source');
		expect(document.dirty).toBe(false);
		// Cells of the workbook itself are always read.
		query!.addPivotTable({ name: 'Own', source: { sheet: 'Query', range: { firstRow: 3, lastRow: 6, firstCol: 1, lastCol: 3 } }, row: 20, col: 1, rows: ['Kind'], values: [{ field: 'Total' }] });
		expect(() => query!.refreshPivotTable('Own', { data: rows() })).toThrow('invalid-pivot-source');
	});

	it('creates them and moves a table to another source', () => {
		const document = parseXls(bytes('workbook-pivot-outside.xls'));
		const externalWorkbook = () => source;
		const query = { query: 'SELECT * FROM `Data set$`', connection: 'ODBC;DSN=Units;' };
		const values = [{ field: 'Units' }];
		const sheet = document.sheets[3]!;
		const place = { row: 3, rows: ['Kind'], values };
		sheet.addPivotTable({ ...place, name: 'A', source: { workbook: 'C:\\data\\Units.xls', name: 'Rows' }, col: 6, externalWorkbook });
		sheet.addPivotTable({ ...place, name: 'B', source: query, col: 9, data: rows() });
		expect(() => sheet.addPivotTable({ ...place, name: 'C', source: query, col: 12 })).toThrow('pivot-source-not-supported');
		// The table on a range now has a query, and the one on a query a range.
		document.sheets[1]!.updatePivotTable('PRange', { source: query, data: rows() });
		sheet.updatePivotTable('PQuery', { source: { workbook: path, sheet: 'Data set', range: { firstRow: 0, lastRow: 12, firstCol: 0, lastCol: 3 } }, externalWorkbook });
		const again = reopen(document);
		const tables = again.workbook.sheets.flatMap(({ pivotTables = [] }) => pivotTables);
		const { source: found } = tables.find(({ name }) => name === 'B')!;
		expect(found).toEqual({ type: 'query', query: query.query, connection: 'DSN=Units;' });
		expect(tables.find(({ name }) => name === 'A')!.source).toEqual({ type: 'other', workbook: 'C:\\data\\Units.xls', name: 'Rows' });
		expect(tables.find(({ name }) => name === 'PRange')!.source).toEqual(found);
		expect(tables.find(({ name }) => name === 'PQuery')!.source).toMatchObject({ workbook: path, sheet: 'Data set' });
		expect(shown(again, 1, recorded.after.PRange!)).toEqual(rounded(recorded.after.PRange!));
		expect([7, 10].map((col) => again.sheets[3]!.cell(8, col).value)).toEqual([198 + 12, 198 + 12]);
	});
});
