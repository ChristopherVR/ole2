import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError } from '../src/ole2-document-error.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsPivotTableInput, XlsRange, XlsWorkbook } from '../src/types.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const input = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-pivot-rules.xls', import.meta.url)));
const original = parseXls(input).workbook;
const position = (name: string): number => original.sheets.findIndex((sheet) => sheet.name === name);

const cells = ({ sheets }: XlsWorkbook, tab: number): string[] =>
	sheets[tab]!.cells
		.map(({ row, col, value }) => ({ at: row * 256 + col, text: `${row},${col} ${JSON.stringify(typeof value === 'number' ? Number(value.toPrecision(12)) : value)}` }))
		.sort((a, b) => a.at - b.at)
		.map(({ text }) => text);
/** The cells of each conditional format, whatever ranges hold them. */
const areas = ({ sheets }: XlsWorkbook, tab: number): string[] =>
	sheets[tab]!.conditionalFormats.map(({ ranges }) => {
		const covered = new Set<number>();
		for (const { firstRow, lastRow, firstCol, lastCol } of ranges as XlsRange[])
			for (let row = firstRow; row <= lastRow; row++) for (let col = firstCol; col <= lastCol; col++) covered.add(row * 256 + col);
		return [...covered].sort((a, b) => a - b).join();
	});

describe('rules of pivot tables that name cells by their items', () => {
	it('refreshes sorted tables and their conditional formats as Excel did', () => {
		const document = parseXls(input);
		original.sheets.forEach(({ pivotTables }, i) => pivotTables?.[0] && document.sheets[i]!.refreshPivotTable(pivotTables[0].name));
		const after = document.workbook;
		original.sheets.forEach((sheet, i) => {
			expect(cells(after, i), sheet.name).toEqual(cells(original, i));
			expect(areas(after, i), sheet.name).toEqual(areas(original, i));
			expect(after.sheets[i]!.pivotTables, sheet.name).toEqual(sheet.pivotTables);
		});
		const saved = document.serialize();
		checkXlsPointers(saved);
		expect(parseXls(saved).workbook).toEqual(after);
	}, 60_000);

	const more: XlsPivotTableInput = { rows: ['Item', 'Size'] };
	const less: XlsPivotTableInput = { columns: [] };
	it.each<[string, XlsPivotTableInput]>([
		['sort', less],
		['sort kept', more],
		['cell more', more],
		['cell less', less],
		['all more', more],
		['all less', less],
		['level more', more],
		['level less', less],
	])('changes the table of "%s" as Excel did', (name, change) => {
		const document = parseXls(input);
		const [at, wanted] = [position(name), position(`${name} after`)];
		document.sheets[at]!.updatePivotTable(original.sheets[at]!.pivotTables![0]!.name, change);
		const { workbook } = document;
		expect(cells(workbook, at)).toEqual(cells(original, wanted));
		expect(areas(workbook, at)).toEqual(areas(original, wanted));
		const sorts = ({ sheets }: XlsWorkbook, tab: number) => sheets[tab]!.pivotTables![0]!.fields.map(({ sort }) => sort);
		expect(sorts(workbook, at)).toEqual(sorts(original, wanted));
	});

	it('reads, sets and removes the row or column that sorts a field', () => {
		const at = position('sort');
		const { name } = original.sheets[at]!.pivotTables![0]!;
		const document = parseXls(input);
		const sort = () => document.workbook.sheets[at]!.pivotTables![0]!.fields.find((field) => field.name === 'Item')!.sort;
		const labels = () => document.workbook.sheets[at]!.cells.filter(({ row, col }) => col === 1 && row > 4).map(({ value }) => value);
		expect(sort()).toEqual({ order: 'descending', by: 'V0', at: { Region: 'North' } });
		document.sheets[at]!.updatePivotTable(name, { fields: { Item: { sort: { order: 'ascending', by: 'V0', at: { Region: 'North' } } } } });
		expect(sort()).toEqual({ order: 'ascending', by: 'V0', at: { Region: 'North' } });
		const { cells: all } = document.workbook.sheets[at]!;
		const column = all.find(({ row, value }) => row === 4 && value === 'North')!.col;
		const results = all.filter(({ row, col, value }) => col === column && row > 4 && row < 8 && typeof value === 'number').map(({ value }) => value as number);
		expect(results).toEqual([...results].sort((a, b) => a - b));
		document.sheets[at]!.updatePivotTable(name, { fields: { Item: { sort: 'ascending' } } });
		expect(sort()).toEqual({ order: 'ascending' });
		expect(labels().slice(0, 3)).toEqual(['Milk', 'Rice', 'Tea']);
		const refused = (sortBy: object) => () => document.sheets[at]!.updatePivotTable(name, { fields: { Item: { sort: sortBy as never } } });
		expect(refused({ order: 'ascending', at: { Region: 'North' } })).toThrow('invalid-pivot-sort');
		expect(refused({ order: 'ascending', by: 'V0', at: { Size: 'L' } })).toThrow('pivot-field-not-on-axis');
		expect(refused({ order: 'ascending', by: 'V0', at: { Region: 'West' } })).toThrow('pivot-item-not-found');
	});

	it('takes the conditional formats of a table away with it', () => {
		const document = parseXls(input);
		const at = position('level more');
		expect(document.workbook.sheets[at]!.conditionalFormats).toHaveLength(1);
		document.sheets[at]!.removePivotTable(original.sheets[at]!.pivotTables![0]!.name);
		expect(document.workbook.sheets[at]!.conditionalFormats).toHaveLength(0);
	});

	it('refuses damaged rules or follows them, and never fails in another way', () => {
		const spots: number[] = [];
		for (let i = 0; i + 40 < input.length; i++)
			if (input[i] === 0x64 && input[i + 1] === 8 && input[i + 4] === 0x64 && input[i + 5] === 8 && [0x0c, 0x0d, 0x12, 0x1a, 0x1b].includes(input[i + 8]!)) spots.push(i);
		expect(spots.length).toBeGreaterThan(100);
		let seed = 17;
		const random = (below: number): number => (seed = (seed * 48271) % 2147483647) % below;
		const outcome = { refused: 0, done: 0 };
		for (let run = 0; run < 60; run++) {
			const bytes = new Uint8Array(input);
			const spot = spots[random(spots.length)]!;
			bytes[spot + 4 + random(2 + bytes[spot + 2]!)] = random(256);
			const document = parseXls(bytes);
			try {
				document.sheets[1]!.refreshPivotTable(original.sheets[1]!.pivotTables![0]!.name);
				outcome.done++;
			} catch (error) {
				expect(error).toBeInstanceOf(UnsupportedOle2EditError);
				outcome.refused++;
			}
		}
		expect(outcome.refused).toBeGreaterThan(10);
		expect(outcome.done).toBeGreaterThan(5);
	}, 60_000);
});
