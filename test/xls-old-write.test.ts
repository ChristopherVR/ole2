import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readXlsWorkbook } from '../src/legacy-excel-workbook.js';
import type { XlsWorkbook } from '../src/legacy-excel-workbook-types.js';
import { UnsupportedOle2EditError } from '../src/ole2-document-base.js';
import { parseXls } from '../src/ole2-document.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import type { XlsDocument } from '../src/xls-document.js';

const folder = new URL('./fixtures/xls/', import.meta.url);
const open = (name: string): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL(`${name}.xls`, folder))));
const VERSIONS = [2, 3, 4] as const;
type Cell = XlsWorkbook['sheets'][number]['cells'][number];
const cellsOf = (workbook: XlsWorkbook, sheet = 0): Map<string, Cell> => new Map(workbook.sheets[sheet]!.cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
/** Formulas of the sheet whose text differs, as `row: old -> new`. */
const changed = (from: XlsWorkbook, to: XlsWorkbook, sheet = 0, target = sheet): string[] => {
	const next = cellsOf(to, target);
	return [...cellsOf(from, sheet)].flatMap(([at, { formula }]) => (formula !== undefined && next.get(at)?.formula !== formula ? [`${formula} -> ${next.get(at)?.formula}`] : []));
};

it('names a damaged string table instead of failing on it', () => {
	const bytes = new Uint8Array(readFileSync(new URL('workbook-older-formats.xls', folder)));
	const { nodes, options } = listCompoundFile(bytes);
	const damaged = (op: number, change: (data: Uint8Array) => Uint8Array): XlsDocument => {
		const book = nodes.find((node) => node.path.at(-1) === 'Workbook')!;
		const data = new Uint8Array(book.data!), view = new DataView(data.buffer);
		let at = 0;
		while (view.getUint16(at, true) !== op) at += 4 + view.getUint16(at + 2, true);
		data.set(change(data.slice(at + 4, at + 4 + view.getUint16(at + 2, true))), at + 4);
		return parseXls(buildCompoundFile(nodes.map((node) => (node === book ? { ...node, data } : node)), options));
	};
	const strings = damaged(0xfc, (data) => ((data[10] = 0xf0), data));
	expect(() => strings.compact()).toThrow(UnsupportedOle2EditError);
});

describe('XlsDocument.toBiff', () => {
	const source = open('workbook-older-formats');
	/** Functions and arguments of later versions, and references to several sheets. */
	const never = ['VLOOKUP(5,A1:B12,2,FALSE)', 'SUMIF(B1:B12,">3")', 'COUNTIF(B1:B12,3)', 'CONCATENATE("a","b")', 'SUM(Main:Third!A1)', 'WEEKDAY(A1,2)', 'VLOOKUP("name 3",Names,2,0)'];
	const alone = [...never, "'Second one'!B4+1", "SUM('Second one'!B1:B12)"];
	const lost = {
		2: [...alone, 'NORMDIST(1,0,1,TRUE)', 'ROUNDUP(A1,0)', 'TRUNC(A3,1)', 'FIXED(A3,1,TRUE)', 'DGET(A1:B12,2,A1:A2)'],
		3: [...alone, 'NORMDIST(1,0,1,TRUE)', 'FIXED(A3,1,TRUE)'],
		4: never,
	};

	it.each(VERSIONS)('writes cells, formulas and formats for Excel %i', (version) => {
		const { bytes, lost: losses } = source.toBiff(version);
		const next = readXlsWorkbook(bytes);
		const [before, after] = [cellsOf(source.workbook), cellsOf(next)];
		expect(after.size).toBe(before.size);
		// A result takes the place of a formula without a form there.
		for (const [at, { value }] of before) expect([at, after.get(at)!.value]).toEqual([at, value]);
		const formulas = changed(source.workbook, next);
		expect(formulas.filter((text) => text.endsWith('-> undefined')).map((text) => text.slice(0, -13)).sort()).toEqual([...lost[version]].sort());
		expect(formulas.filter((text) => !text.endsWith('-> undefined'))).toEqual([]);
		expect(losses).toContainEqual({ part: 'formulas, only their results kept', count: lost[version].length, sheet: 0 });
		expect(next.sheets.length).toBe(version === 4 ? 3 : 1);
		expect(losses.filter(({ part }) => part === 'other sheets').map(({ sheet }) => sheet)).toEqual(version === 4 ? [] : [1, 2]);

		const format = (workbook: XlsWorkbook, at: string) => workbook.xfs[cellsOf(workbook).get(at)!.xf]!;
		const font = (workbook: XlsWorkbook, at: string) => workbook.fonts[format(workbook, at).font]!;
		for (const at of ['0,10', '1,10', '3,10']) expect(format(next, at).numFmt).toBe(format(source.workbook, at).numFmt);
		expect(font(next, '0,10')).toMatchObject({ bold: true, color: { rgb: 'FF0000' } });
		expect(font(next, '1,10')).toMatchObject({ italic: true, size: 14 });
		// Excel 16 takes no colours from an Excel 4 workbook, so that the next standard one is used.
		if (version > 2) expect(format(next, '2,10').fill.fg).toMatchObject({ rgb: version === 3 ? 'FFCC99' : 'C0C0C0' });
		expect(next.sheets[0]!.comments).toMatchObject([{ row: 1, col: 0, text: 'A note here' }]);
		expect(next.names.find(({ name }) => name === 'Print_Area')).toMatchObject({ localSheet: 0 });
	});

	it('keeps the references between the sheets of an Excel 4 workbook', () => {
		const next = readXlsWorkbook(source.toBiff(4).bytes);
		expect(next.sheets.map(({ name }) => name)).toEqual(['Main', 'Second one', 'Third']);
		expect(changed(source.workbook, next, 1).map((text) => text.replace(/.* -> /, ''))).not.toContain('undefined');
		expect(changed(source.workbook, next, 2)).toEqual([]);
		// Names belong to the sheet whose cells they stand for.
		expect(next.names.filter(({ name }) => ['Names', 'Block', 'Both'].includes(name)).map(({ name, formula, localSheet }) => [name, formula, localSheet])).toEqual(
			expect.arrayContaining([['Names', "'Second one'!$A$1:$B$12", 1], ['Block', 'Main!$A$1:$B$5', 0], ['Both', 'Main!$A$1+Third!$A$1', 0]]),
		);
	});

	it('writes one worksheet of a workbook', () => {
		const { bytes, lost: losses } = source.toBiff(4, { sheet: 1 });
		const next = readXlsWorkbook(bytes);
		expect(next.sheets.length).toBe(1);
		expect(cellsOf(next).get('2,0')!.value).toBe('name 3');
		expect(losses.filter(({ part }) => part === 'other sheets').map(({ sheet }) => sheet)).toEqual([0, 2]);
		expect(() => source.toBiff(3, { sheet: 9 })).toThrow('not-a-worksheet');
		expect(() => source.toBiff(5 as 4)).toThrow(RangeError);
	});

	it('writes every workbook of the fixtures, and what it writes can be upgraded', () => {
		const names = readdirSync(folder).filter((name) => /^workbook-(?!encrypted|biff[34]).*\.xls$/.test(name)).map((name) => name.slice(0, -4));
		expect(names.length).toBeGreaterThan(35);
		for (const name of names) {
			const document = open(name);
			for (const version of VERSIONS) {
				const old = parseXls(document.toBiff(version).bytes);
				expect([name, old.workbook.biffVersion]).toEqual([name, version]);
				old.upgradeToBiff8();
				if (version === 4)
					expect(old.workbook.sheets.filter(({ kind }) => kind === 'worksheet').map(({ cells }) => cells.length)).toEqual(
						document.workbook.sheets.filter(({ kind }) => kind === 'worksheet').map(({ cells }) => cells.filter(({ row }) => row < 16384).length),
					);
			}
		}
	}, 120_000);
});
