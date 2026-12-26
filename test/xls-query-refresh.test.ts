import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument, type XlsSheetNode } from '../src/index.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name: string): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-query-${name}.xls`, import.meta.url))));
const items = (count: number) => ({ columns: ['H1', 'H2'], rows: Array.from({ length: count }, (_, i) => [(i + 1) * 10 + 1, (i + 1) * 10 + 2]) });
const reopened = (document: XlsDocument): XlsDocument => {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	return parseXls(bytes);
};
/** What a sheet holds, without what the order of edits decides. */
function content(sheet: XlsSheetNode) {
	const { workbook } = sheet.document;
	const model = workbook.sheets[sheet.index]!;
	const fill = (xf: number) => workbook.xfs[xf]?.fill;
	const cells = model.cells.filter(({ value, formula }) => value !== null || formula !== undefined);
	return {
		cells: Object.fromEntries(cells.map(({ row, col, value, formula }) => [`${row},${col}`, formula ?? value])),
		fills: model.cells.filter(({ xf, row }) => row < 9 && fill(xf)?.pattern === 'solid').map(({ row, col }) => `${row},${col}`),
		merges: model.merges,
		validations: model.dataValidations?.map(({ ranges, formula1 }) => ({ ranges, formula1 })),
		formats: model.conditionalFormats?.map(({ ranges, rules }) => ({ ranges, formulas: rules.map(({ formula1 }) => formula1) })),
		notes: model.comments.map(({ row, col }) => [row, col]),
		links: model.hyperlinks.map(({ range }) => range),
		lists: model.lists?.map(({ name, range, totalRow, columns }) => ({ name, range, totalRow, columns })),
		queries: model.queries?.map(({ range }) => range),
		shapes: sheet.shapes.map(({ anchor }) => [anchor?.from.row, anchor?.from.col, anchor?.to.row, anchor?.to.col]),
	};
}
const SIZES = { More: 6, Less: 2, Rows: 7, One: 3, List: 6, Short: 1 };

describe('refreshing a query table with more or fewer rows', () => {
	it('moves the cells below as Excel does', () => {
		const document = load('before');
		const excel = load('after');
		for (const [name, count] of Object.entries(SIZES)) {
			const sheet = document.sheets.find((item) => item.name === name)!;
			sheet.refreshQueryTable(sheet.queryTables[0]!.name, items(count));
		}
		const saved = reopened(document);
		saved.sheets.forEach((sheet, i) => expect({ name: sheet.name, ...content(sheet) }).toEqual({ name: sheet.name, ...content(excel.sheets[i]!) }));
		const below = (item: XlsDocument) => item.workbook.names.find(({ name }) => name === 'Below')!.formula;
		expect(below(saved)).toBe(below(excel));
	});

	function table(count: number) {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.addQueryTable({ row: 1, col: 1, source: { type: 'web', url: 'https://example.com/' }, name: 'Q', ...items(count) });
		return { document, sheet };
	}

	it('changes nothing when cells below cannot move', () => {
		const { document, sheet } = table(2);
		sheet.setArrayFormula({ firstRow: 7, lastRow: 7, firstCol: 2, lastCol: 4 }, '1+1');
		sheet.setCell(9, 1, 'below');
		const before = document.serialize();
		expect(() => sheet.refreshQueryTable('Q', items(4))).toThrow('array-formula-range');
		expect(document.serialize()).toEqual(before);
		expect(sheet.cell(9, 1).value).toBe('below');
		// Rows that fit are no reason to move anything.
		sheet.refreshQueryTable('Q', { ...items(4), overwrite: true });
		expect(sheet.cell(9, 1).value).toBe('below');
	});

	it('does not push cells off the sheet', () => {
		const { document, sheet } = table(2);
		sheet.setCell(65535, 2, 'last');
		const before = document.serialize();
		expect(() => sheet.refreshQueryTable('Q', items(3))).toThrow('cells-pushed-off-sheet');
		expect(document.serialize()).toEqual(before);
		expect(() => sheet.refreshQueryTable('Q', { ...items(1), columns: [] })).toThrow('invalid-query-rows');
	});

	it('makes room for more columns', () => {
		const { document, sheet } = table(2);
		sheet.setCell(1, 3, 'right');
		sheet.setCell(20, 3, 'far');
		sheet.setFormula(0, 0, 'D2&D21');
		sheet.refreshQueryTable('Q', { columns: ['H1', 'H2', 'H3'], rows: [[1, 2, 3], [4, 5, 6]] });
		const next = reopened(document).sheets[0]!;
		expect([next.cell(1, 4).value, next.cell(20, 4).value, next.cell(1, 3).value, next.cell(0, 0).formula]).toEqual(['right', 'far', 'H3', 'E2&E21']);
	});

	it('empties the columns that a smaller result no longer has', () => {
		for (const [before, after] of [[4, 1], [4, 0], [2, 5]] as const) {
			const { document, sheet } = table(before);
			sheet.setCell(before + 3, 2, 'below');
			sheet.refreshQueryTable('Q', { columns: ['H1'], rows: Array.from({ length: after }, (_, i) => [i]) });
			const next = reopened(document).sheets[0]!;
			const column = document.workbook.sheets[0]!.cells.filter(({ col, value }) => col === 2 && value !== null);
			expect(column.map(({ row, value }) => [row, value])).toEqual([[before + 3, 'below']]);
			expect(next.queryTables[0]!.range).toEqual({ firstRow: 1, lastRow: 1 + after, firstCol: 1, lastCol: 1 });
		}
	});

	it('keeps every other cell through random sizes', () => {
		let seed = 7;
		const random = (max: number): number => (seed = (seed * 48271) % 2147483647) % max;
		for (let round = 0; round < 12; round++) {
			let size = 1 + random(5);
			const { document, sheet } = table(size);
			const others = new Map<string, [number, number]>();
			for (let i = 0; i < 12; i++) {
				const at: [number, number] = [size + 3 + random(20), random(5)];
				if (others.has(at.join())) continue;
				others.set(at.join(), at);
				sheet.setCell(...at, `v${at.join()}`);
			}
			const list = [...others.values()];
			list.forEach(([row, col], i) => sheet.setFormula(100 + i, 8, `${'ABCDE'[col]}${row + 1}`));
			let moved = 0;
			for (let i = 0; i < 4; i++) {
				const next = random(9);
				sheet.refreshQueryTable('Q', items(next));
				moved += next - size;
				size = next;
			}
			const [result] = reopened(document).sheets;
			list.forEach(([row, col], i) => {
				const now = col === 1 || col === 2 ? row + moved : row;
				expect(result!.cell(now, col).value).toBe(`v${row},${col}`);
				expect(result!.cell(100 + i, 8).formula).toBe(`${'ABCDE'[col]}${now + 1}`);
			});
			expect(result!.queryTables[0]!.range).toMatchObject({ firstRow: 1, lastRow: 1 + size });
		}
	});
});
