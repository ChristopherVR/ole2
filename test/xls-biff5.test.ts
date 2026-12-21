import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import { readXlsWorkbook } from '../src/legacy-excel-workbook.js';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { buildOle2 } from '../src/ole2-parser-write.js';

const fixture = (name = 'biff5'): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-${name}.xls`, import.meta.url)));

describe('Excel 5.0/95 workbooks', () => {
	const workbook = readXlsWorkbook(fixture());
	const main = workbook.sheets[0]!;
	const cell = (row: number, col: number) =>
		main.cells.find((item) => item.row === row && item.col === col)!;

	it('reads sheets, layout, names and notes', () => {
		expect(workbook.biffVersion).toBe(5);
		expect(workbook.sheets.map((sheet) => [sheet.name, sheet.state])).toEqual([
			['Main', 'visible'],
			["It's two", 'visible'],
			['Three', 'visible'],
			['Hidden', 'hidden'],
		]);
		expect(main.dimensions).toEqual({ firstRow: 0, lastRow: 12, firstCol: 0, lastCol: 7 });
		expect(main.rows.find((row) => row.row === 11)).toMatchObject({ height: 40, customHeight: true });
		expect(main.columns.some((column) => column.firstCol === 8 && column.hidden)).toBe(true);
		expect(main.view.freeze).toEqual({ rows: 1, cols: 1, topRow: 1, leftCol: 1 });
		expect(main.comments).toEqual([
			{ row: 1, col: 1, author: '', text: 'Note é\nline two', visible: false },
		]);
		expect(workbook.names.map((name) => [name.name, name.localSheet, name.formula])).toEqual([
			['Local', 0, 'Main!$A$4'],
			['Rate', undefined, 'Three!$A$3'],
		]);
	});

	it('reads values in the code page of the file', () => {
		expect([0, 1, 2, 3, 4, 7].map((row) => cell(row, 1).value)).toEqual([
			'Grüße €',
			'plain text',
			1.2345678901,
			true,
			{ error: '#N/A' },
			2.5,
		]);
		const rich = cell(5, 1);
		expect(rich.value).toBe('Rich bold text');
		expect(rich.richText?.map((run) => [run.start, workbook.fonts[run.font]!.bold])).toEqual([
			[5, true],
			[9, false],
		]);
	});

	it('decodes formulas', () => {
		const formulas = main.cells
			.filter((item) => item.formula !== undefined && item.col === 3)
			.map((item) => [item.formula, item.value]);
		expect(formulas).toEqual([
			["'It''s two'!A1+Three!$A$2", 210],
			["SUM('It''s two:Three'!A1:A3)", 660],
			['Rate*2+Local', 604],
			['EOMONTH(40000,A1)', 40056],
			['SUM({1,2;3,4})&"ü"&INDEX({"a","b"},1,2)', '10üb'],
			["'[ole2-remote.xls]Remote sheet'!B2*2", 14],
			['IF(A1>5,"big",IF(A1=1,"one",CHOOSE(A1,1,2)))', 'one'],
			['A1/0', { error: '#DIV/0!' }],
			['A1="x"', false],
			['VLOOKUP(3,A1:C10,3,FALSE)', 7],
		]);
		expect(cell(9, 2)).toMatchObject({ formula: 'A10*2+$A$1', value: 21 });
		expect(cell(0, 4)).toMatchObject({
			formula: 'A1:A3*2',
			arrayRange: { firstRow: 0, lastRow: 2, firstCol: 4, lastCol: 4 },
		});
		expect(cell(1, 5).formula).toBe('SUM((A1:A2,A4))');
		expect(cell(2, 5).formula).toBe('A:A A3');
	});

	it('reads formats', () => {
		const style = workbook.xfs[main.cells.find((item) => item.value === 'Styled')!.xf]!;
		expect(style).toMatchObject({
			alignment: { horizontal: 'center', vertical: 'bottom', wrap: true, rotation: 90 },
			border: {
				left: { style: 'thin', color: { rgb: '0000FF' } },
				bottom: { style: 'double' },
			},
			fill: { pattern: 'solid', fg: { rgb: 'FFFF00' } },
		});
		expect(workbook.fonts[style.font]).toMatchObject({
			name: 'Aptos Narrow',
			size: 16,
			italic: true,
			color: { rgb: 'FF0000' },
		});
		expect(workbook.xfs[cell(7, 1).xf]!.numFmt).toBe('0.000" kg"');
	});

	it('opens as a read-only document', () => {
		const document = parseXls(fixture());
		expect(document.kind).toBe('xls');
		const sheet = document.sheets[0]!;
		expect(sheet.cell(0, 2).formula).toBe('A1*2+$A$1');
		for (const action of [
			() => (sheet.cell(0, 0).value = 5),
			() => sheet.setCell(0, 0, 5),
			() => sheet.createCell(50, 50, 5, 15),
			() => sheet.setRow(0, { hidden: true }),
			() => document.addSheet('New'),
			() => document.removeSheet(1),
			() => document.defineName('X', '1'),
			() => document.requestRecalculation(),
			() => sheet.mergeCells({ firstRow: 0, lastRow: 1, firstCol: 5, lastCol: 5 }),
		])
			expect(action).toThrow('biff5-read-only');
		expect(document.serialize()).toEqual(fixture());
	});

	it('prefers the newer stream of a file saved for both versions', () => {
		const file = buildOle2(
			new Map([
				['Book', unwrapXlsBytes(fixture()).workbookBytes],
				['Workbook', unwrapXlsBytes(fixture('1904')).workbookBytes],
			]),
		);
		expect(readXlsWorkbook(new Uint8Array(file)).biffVersion).toBe(8);
	});

	it('reports encryption', () => {
		const source = unwrapXlsBytes(fixture()).workbookBytes;
		const start = 4 + source[2]!;
		const bytes = new Uint8Array([
			...source.subarray(0, start),
			...[0x2f, 0, 4, 0, 1, 2, 3, 4],
			...source.subarray(start),
		]);
		expect(() => readXlsWorkbook(bytes)).toThrow(
			expect.objectContaining({ code: 'encrypted' }),
		);
	});

	it('survives damaged input', () => {
		const source = unwrapXlsBytes(fixture()).workbookBytes;
		for (let seed = 1; seed <= 200; seed++) {
			const bytes = source.slice();
			let value = seed * 7919;
			for (let i = 0; i < 40; i++) {
				value = (value * 1103515245 + 12345) & 0x7fffffff;
				bytes[8 + (value % (bytes.length - 8))] = value >>> 16;
			}
			try {
				readXlsWorkbook(bytes);
			} catch (error) {
				expect((error as Error).name).toBe('XlsReadError');
			}
		}
	});
});
