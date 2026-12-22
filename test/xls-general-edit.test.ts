import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { readRecords } from '../src/legacy-excel-biff8.js';
import { compileFormula, type FormulaScope } from '../src/legacy-excel-formula-compile.js';
import { XlsReferenceTables } from '../src/legacy-excel-reference-tables.js';
import { parseXlsStream, serializeXlsStream } from '../src/legacy-excel-stream-model.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsWorkbook } from '../src/legacy-excel-workbook-types.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}.xls`, import.meta.url)));
const FIXTURES = ['1904', 'blanks', 'cell-types', 'editing', 'features', 'mulrk', 'rich-strings', 'styles'].map(
	(name) => `workbook-${name}`,
);
const stream = (bytes: Uint8Array): Uint8Array => unwrapXlsBytes(bytes).workbookBytes;

/** Cells of every sheet except those listed as `sheet!row,col`. */
function cellsExcept(workbook: XlsWorkbook, skipped: readonly string[]): unknown[] {
	return workbook.sheets.flatMap((sheet, index) =>
		sheet.cells
			.map((cell) => ({ key: `${index}!${cell.row},${cell.col}`, cell }))
			.filter(({ key }) => !skipped.includes(key))
			.sort((a, b) => a.cell.row - b.cell.row || a.cell.col - b.cell.col),
	);
}

/** Save, check the stream addresses, and compare the reopened file with the live model. */
function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	const { revision, dirty, workbook } = document;
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect([document.revision, document.dirty]).toEqual([revision, dirty]);
	expect(document.workbook).toEqual(workbook);
}

describe('XLS stream model', () => {
	it.each(FIXTURES)('serializes %s back to the same bytes when nothing changed', (name) => {
		const source = stream(load(name));
		expect(serializeXlsStream(parseXlsStream(source))).toEqual(source);
	});
});

describe('general XLS cell editing', () => {
	it.each(FIXTURES)('sets, creates and removes cells anywhere in %s', (name) => {
		const input = load(name);
		const document = parseXls(input);
		const sheet = document.sheets[0]!;
		const other = document.workbook.sheets[0]!.cells[0]!;
		const targets: [number, number, never][] = [
			[0, 60, 'first row 日本' as never],
			[0, 61, 0.1 as never],
			[31, 0, true as never],
			[32, 200, { error: '#DIV/0!' } as never],
			[65535, 255, -7 as never],
			[40000, 3, null as never],
		];
		for (const [row, col, value] of targets) sheet.setCell(row, col, value);
		const saved = reopen(document);
		for (const [row, col, value] of targets)
			expect(saved.sheets[0]!.cell(row, col).value).toEqual(value);
		const keys = targets.map(([row, col]) => `0!${row},${col}`);
		expect(cellsExcept(saved.workbook, keys)).toEqual(cellsExcept(parseXls(input).workbook, keys));
		expect(saved.workbook.sheets[0]!.dimensions).toMatchObject({ lastRow: 65535, lastCol: 255 });
		sheet.cell(65535, 255).remove();
		expect(() => sheet.cell(65535, 255)).toThrow('cell-not-found');
		sheet.cell(other.row, other.col).remove();
		expect(() => reopen(document).sheets[0]!.cell(other.row, other.col)).toThrow('cell-not-found');
		const streams = (bytes: Uint8Array) =>
			listCompoundFile(bytes).nodes.filter((node) => node.path[0] !== 'Workbook');
		expect(streams(document.serialize())).toEqual(streams(input));
	});

	it('clears a value to a blank that keeps its format', () => {
		const document = parseXls(load('workbook-features'));
		const cell = document.sheets[0]!.cell(1, 1);
		const { xf } = cell;
		cell.value = null;
		expect([cell.value, cell.type, cell.xf]).toEqual([null, 'blank', xf]);
		cell.value = 'again';
		expect(reopen(document).sheets[0]!.cell(1, 1).snapshot).toMatchObject({ value: 'again', xf });
	});

	it('gives new cells their row or column format', () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[0]!;
		sheet.cell(1, 1).setStyle({ font: { italic: true } });
		const { xf } = sheet.cell(1, 1);
		sheet.setRow(800, { xf });
		sheet.setColumns(30, 31, { xf });
		sheet.setCells([
			{ row: 800, col: 9, value: 1 },
			{ row: 900, col: 31, value: 2 },
			{ row: 900, col: 32, value: 3 },
		]);
		expect([sheet.cell(800, 9).xf, sheet.cell(900, 31).xf]).toEqual([xf, xf]);
		expect(sheet.cell(900, 32).xf).not.toBe(xf);
		reopen(document);
	});

	it('edits legacy LABEL and RSTRING cells and reads their runs', () => {
		const input = load('workbook-features');
		const source = parseXlsStream(stream(input));
		const sheet = source.substreams.find((item) => item.kind === 0x10)!;
		const at = sheet.records.findIndex((record) => record.op === 0xfd);
		const head = sheet.records[at]!.data.slice(0, 6);
		const text = [...'Old'].map((char) => char.charCodeAt(0));
		const label = (op: number, tail: number[]) => ({
			op,
			data: Uint8Array.from([...head, 3, 0, 0, ...text, ...tail]),
		});
		const { row, col } = parseXls(input).workbook.sheets[0]!.cells[0]!;
		for (const [record, runs] of [
			[label(0x204, []), undefined],
			[label(0xd6, [1, 0, 1, 0, 5, 0]), [{ start: 1, font: 4 }]],
		] as const) {
			sheet.records[at] = record;
			const workbook = serializeXlsStream(source);
			const nodes = listCompoundFile(input).nodes.map((node) => node);
			const document = parseXls(rebuild(input, workbook, nodes));
			const cell = document.sheets[0]!.cell(row, col);
			expect(cell.value).toBe('Old');
			expect(cell.snapshot.richText).toEqual(runs);
			cell.value = 'New 日本';
			expect(reopen(document).sheets[0]!.cell(row, col).value).toBe('New 日本');
			cell.value = 4;
			expect(reopen(document).sheets[0]!.cell(row, col).value).toBe(4);
		}
	});

	it('writes a batch as one revision and nothing when one cell is invalid', { timeout: 30_000 }, () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[0]!;
		refuses(
			document,
			() =>
				sheet.setCells([
					{ row: 0, col: 50, value: 1 },
					{ row: 0, col: 256, value: 1 },
				]),
			'invalid-cell-coordinate',
		);
		refuses(document, () => sheet.setCell(0, 50, NaN), 'invalid-edit');
		refuses(document, () => sheet.setCell(0, 50, 1, 99999), 'cell-format-not-found');
		sheet.setCells([
			{ row: 0, col: 50, value: 1 },
			{ row: 0, col: 51, formula: 'AY1+1', value: 2 },
		]);
		expect(document.revision).toBe(1);
		expect(sheet.cell(0, 51).snapshot).toMatchObject({ formula: 'AY1+1', value: 2 });
		reopen(document);
	});

	it('keeps the file size bounded over many edits', { timeout: 30_000 }, () => {
		const document = parseXls(load('workbook-features'));
		const start = document.serialize().length;
		for (let i = 0; i < 25; i++) document.sheets[0]!.setCell(1000 + i, 0, `row ${i}`);
		expect(document.serialize().length).toBeLessThan(start * 2 + 300 * 1024);
		reopen(document);
	});
});

function rebuild(
	input: Uint8Array,
	workbook: Uint8Array,
	nodes: ReturnType<typeof listCompoundFile>['nodes'],
): Uint8Array {
	const { options } = listCompoundFile(input);
	return buildCompoundFile(
		nodes.map((node) => (node.path[0] === 'Workbook' ? { ...node, data: workbook } : node)),
		options,
	);
}

describe('XLS formula writing', () => {
	it.each([
		'1+2*3^2-4/5',
		'-2^2',
		'(1+2)*3',
		'A1&"x""y"&B$2&$C3&$D$4',
		'A1<>B1',
		'50%*2',
		'SUM(A1:B3,C1,5)',
		'SUM(A:A)+SUM(1:3)',
		'IF(A1>1,"big",IF(A1=0,FALSE,NA()))',
		'IFERROR(VLOOKUP(A1,B1:C9,2,FALSE),"")',
		'SUM(({1,2;3,"x"}))',
		'INDEX({1,2;3,4},2,1)',
		'SUM(Hidden!A1,\'My Formulas\'!$B$2:C3)',
		'TaxRate*2',
		'SUM((A1:A2,C1))',
		'SUM(A1:C3 B2:D4)',
		'OFFSET(A1,1,,2,2)',
		'#N/A',
		'TODAY()-NOW()',
		'NORM.DIST(1,2,3,TRUE)',
		'EDATE(A1,1)',
	])('stores %s so that it reads back unchanged', (formula) => {
		const document = parseXls(load('workbook-features'));
		document.sheets[0]!.setFormula(700, 5, formula, 1);
		const saved = reopen(document).sheets[0]!.cell(700, 5);
		expect(saved.formula).toBe(formula);
		expect(saved.value).toBe(1);
		expect(document.recalculationRequired).toBe(true);
	});

	it('writes the tokens Excel writes', () => {
		const scope: FormulaScope = new XlsReferenceTables(
			parseXlsStream(stream(load('workbook-features'))),
		);
		const hex = (formula: string, row = 0, col = 0): string =>
			Buffer.from(compileFormula(formula, scope, { kind: 'cell', row, col }).rgce).toString('hex');
		expect(hex('A1+1')).toBe('44000000c01e010003');
		expect(hex('SUM(A1:B2)')).toBe('250000010000c001c019100000');
		expect(hex('PI()*$A$1')).toBe('411300440000000005');
	});

	it.each(['1+', 'SUM(', 'NOSUCHFUNCTION(1)', 'NoSuchName+1', 'Missing!A1', 'IF()', 'A70000', '"open'])(
		'refuses %s and leaves the document alone',
		(formula) => {
			const document = parseXls(load('workbook-features'));
			refuses(document, () => document.sheets[0]!.setFormula(0, 0, formula), 'formula');
		},
	);

	it('replaces a formula with a value and a value with a formula', () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[1]!;
		const cell = sheet.cells.find((item) => item.formula)!;
		const { xf } = cell;
		cell.value = 12;
		expect(cell.snapshot).toMatchObject({ value: 12, xf, type: 'number' });
		expect(cell.formula).toBeUndefined();
		cell.setFormula('=1+1', 'text result');
		expect(reopen(document).sheets[1]!.cell(cell.row, cell.col).snapshot).toMatchObject({
			formula: '1+1',
			value: 'text result',
			xf,
		});
	});

	it('marks the file for recalculation on load', () => {
		const engine = (bytes: Uint8Array): number => {
			const source = stream(bytes);
			const record = readRecords(source, 0, source.length).find((item) => item.opcode === 0x1c1)!;
			return new DataView(source.buffer, source.byteOffset).getUint32(record.dataOffset + 4, true);
		};
		const document = parseXls(load('workbook-features'));
		expect(engine(document.serialize())).toBeGreaterThan(0);
		document.requestRecalculation();
		expect(engine(document.serialize())).toBe(0);
	});

	it('handles array formulas as a unit', () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[0]!;
		const range = { firstRow: 700, lastRow: 701, firstCol: 3, lastCol: 4 };
		sheet.setArrayFormula(range, 'B2:C3*2', [
			[1, 2],
			[3, 4],
		]);
		const saved = reopen(document).sheets[0]!;
		expect(saved.cell(700, 3).snapshot).toMatchObject({ formula: 'B2:C3*2', arrayRange: range });
		expect(saved.cell(701, 4).value).toBe(4);
		refuses(document, () => sheet.setCell(701, 4, 1), 'array-formula-range');
		refuses(document, () => sheet.cell(700, 3).remove(), 'array-formula-range');
		refuses(document, () => sheet.clearRange({ ...range, lastRow: 700 }), 'array-formula-range');
		sheet.clearRange(range);
		sheet.setCell(701, 4, 1);
		expect(reopen(document).sheets[0]!.cell(700, 3).snapshot.arrayRange).toBeUndefined();
	});

	it('keeps the other cells of a shared formula when one of them changes', () => {
		const shared = (): XlsDocument => {
			return parseXls(load('workbook-editing'));
		};
		const probe = shared();
		const index = probe.sheets.findIndex((s) => s.cells.some((c) => c.snapshot.sharedFormula));
		const members = probe.sheets[index]!.cells.filter((c) => c.snapshot.sharedFormula);
		for (const target of [members[0]!, members[1]!, members.at(-1)!]) {
			const document = shared();
			const before = document.workbook;
			document.sheets[index]!.cell(target.row, target.col).value = 'cut';
			const key = [`${index}!${target.row},${target.col}`];
			const strip = (workbook: XlsWorkbook) =>
				(cellsExcept(workbook, key) as { cell: { sharedFormula?: boolean } }[]).map((item) => ({
					...item,
					cell: { ...item.cell, sharedFormula: undefined },
				}));
			expect(strip(reopen(document).workbook)).toEqual(strip(before));
		}
	});
});

describe('XLS layout, names and formatting', () => {
	it('merges and splits ranges', () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[0]!;
		const area = { firstRow: 1, lastRow: 2, firstCol: 1, lastCol: 2 };
		const count = sheet.merges.length;
		refuses(document, () => sheet.mergeCells(area), 'merge-would-discard-cells');
		sheet.mergeCells(area, { discardValues: true });
		expect(sheet.merges).toHaveLength(count + 1);
		expect(sheet.cell(2, 2).value).toBeNull();
		refuses(document, () => sheet.setCell(2, 2, 1), 'merged-cell');
		refuses(
			document,
			() => sheet.mergeCells({ firstRow: 2, lastRow: 9, firstCol: 2, lastCol: 9 }),
			'merge-overlap',
		);
		sheet.unmergeCells(2, 2);
		expect(reopen(document).sheets[0]!.merges).toHaveLength(count);
		refuses(document, () => sheet.unmergeCells(2, 2), 'merge-not-found');
		const many = parseXls(load('workbook-features'));
		for (let i = 0; i < 3; i++)
			many.sheets[0]!.mergeCells({ firstRow: 900 + i, lastRow: 900 + i, firstCol: 0, lastCol: 3 });
		expect(reopen(many).sheets[0]!.merges).toHaveLength(count + 3);
	});

	it('changes row and column layout without touching the neighbours', () => {
		const document = parseXls(load('workbook-features'));
		const sheet = document.sheets[0]!;
		const rows = document.workbook.sheets[0]!.rows.filter((row) => ![5, 6, 7000].includes(row.row));
		sheet.setRow(5, { height: 33 });
		sheet.setRow(6, { hidden: true });
		sheet.setRow(7000, { height: 12.75, outlineLevel: 2 });
		sheet.setColumns(2, 4, { width: 17.5 });
		sheet.setColumns(3, 3, { hidden: true });
		const saved = reopen(document).workbook.sheets[0]!;
		const row = (index: number) => saved.rows.find((item) => item.row === index);
		expect(row(5)).toMatchObject({ height: 33 });
		expect(row(6)).toMatchObject({ hidden: true });
		expect(row(7000)).toMatchObject({ height: 12.75 });
		expect(saved.rows.filter((item) => ![5, 6, 7000].includes(item.row))).toEqual(rows);
		const column = (col: number) =>
			saved.columns.find((item) => item.firstCol <= col && item.lastCol >= col);
		expect([column(2)?.width, column(3)?.width, column(4)?.width]).toEqual([17.5, 17.5, 17.5]);
		expect([column(2)?.hidden, column(3)?.hidden, column(4)?.hidden].map(Boolean)).toEqual([
			false,
			true,
			false,
		]);
		sheet.setRow(6, { hidden: false });
		sheet.setRow(5, { height: null });
		reopen(document);
		refuses(document, () => sheet.setRow(1, { height: 500 }), 'invalid-row-height');
		refuses(document, () => sheet.setColumns(4, 2, { width: 1 }), 'invalid-range');
		refuses(document, () => sheet.setColumns(1, 2, { width: 256 }), 'invalid-column-width');
	});

	it('renames sheets and keeps formulas valid', { timeout: 120_000 }, () => {
		const document = parseXls(load('workbook-features'));
		const reads = document.sheets[1]!.cells.filter((cell) => cell.formula?.includes('Data!'));
		expect(reads.length).toBeGreaterThan(0);
		document.sheets[0]!.name = "Bob's 日本";
		const saved = reopen(document);
		expect(saved.sheets[0]!.name).toBe("Bob's 日本");
		for (const cell of reads) expect(cell.formula).toContain("'Bob''s 日本'!");
		for (const [name, reason] of [
			['my formulas', 'duplicate-sheet-name'],
			['a/b', 'invalid-sheet-name'],
			['', 'invalid-sheet-name'],
			['x'.repeat(32), 'invalid-sheet-name'],
		] as const)
			refuses(document, () => (document.sheets[0]!.name = name), reason);
	});

	it('changes sheet visibility and keeps one sheet visible', () => {
		const document = parseXls(load('workbook-features'));
		const [first, second, third, fourth] = document.sheets;
		first!.state = 'hidden';
		third!.state = 'visible';
		fourth!.state = 'hidden';
		expect(document.workbook.activeSheet).toBe(1);
		expect(reopen(document).sheets.map((sheet) => sheet.state)).toEqual([
			'hidden',
			'visible',
			'visible',
			'hidden',
		]);
		second!.state = 'veryHidden';
		refuses(document, () => (third!.state = 'hidden'), 'last-visible-sheet');
	});

	it('defines, redefines and removes names', { timeout: 30_000 }, () => {
		const document = parseXls(load('workbook-features'));
		const before = document.workbook.names;
		document.defineName('Limits', 'Data!$A$1:$A$3');
		document.sheets[0]!.setFormula(0, 20, 'COUNTA(Limits)');
		document.defineName('Limits', '2*3');
		document.defineName('Limits', 'Data!$B$1', { sheet: 1 });
		const names = reopen(document).workbook.names.filter((name) => name.name === 'Limits');
		expect(names.map((name) => [name.formula, name.localSheet])).toEqual([
			['2*3', undefined],
			['Data!$B$1', 1],
		]);
		refuses(document, () => document.removeName('Limits'), 'name');
		refuses(document, () => document.defineName('A1', '1'), 'name');
		document.sheets[0]!.setCell(0, 20, null);
		document.removeName('Limits', { sheet: 1 });
		document.removeName('Limits');
		expect(reopen(document).workbook.names).toEqual(before);
	});

	it('changes only the requested formatting and reuses equal formats', () => {
		const document = parseXls(load('workbook-styles'));
		const sheet = document.sheets[0]!;
		const cell = sheet.cells[0]!;
		const before = structuredClone(cell.style) as Record<string, unknown>;
		const formats = document.workbook.xfs.length;
		const patch = {
			font: { bold: true, color: { rgb: '123456' }, size: 15 },
			fill: { pattern: 'solid', fg: { rgb: 'ABCDEF' } },
			border: { bottom: { style: 'double', color: { rgb: 'FF0000' } } },
			numFmt: '0.0000',
		} as const;
		cell.setStyle(patch);
		const saved = reopen(document);
		const { style } = saved.sheets[0]!.cell(cell.row, cell.col);
		const font = saved.workbook.fonts[style!.font]!;
		expect(font).toMatchObject({ bold: true, size: 15 });
		expect(style!.numFmt).toBe('0.0000');
		expect(style!.alignment).toEqual(before['alignment']);
		expect(document.workbook.xfs).toHaveLength(formats + 1);
		sheet.setCell(500, 0, 1, cell.xf);
		sheet.cell(500, 0).setStyle(patch);
		expect(sheet.cell(500, 0).xf).toBe(cell.xf);
		refuses(document, () => cell.setStyle({ font: { size: 1000 } }), '');
		refuses(document, () => (cell.xf = 0), 'cell-format-not-found');
	});

	it('writes and reads rich text runs', () => {
		const document = parseXls(load('workbook-features'));
		const cell = document.sheets[0]!.setCell(0, 0, 'plain');
		cell.setRichText([
			{ text: 'One ' },
			{ text: 'two', font: { bold: true, size: 20 } },
			{ text: ' 日本' },
		]);
		expect(cell.value).toBe('One two 日本');
		const saved = reopen(document).sheets[0]!.cell(0, 0);
		expect(saved.richText?.map((run) => [run.text, run.font?.bold, run.font?.size])).toEqual([
			['One ', undefined, undefined],
			['two', true, 20],
			[' 日本', false, expect.any(Number)],
		]);
		refuses(document, () => cell.setRichText([]), 'invalid-rich-text');
		cell.value = 'plain';
		expect(cell.richText).toBeUndefined();
	});
});
