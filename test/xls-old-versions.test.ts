import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createCipher, XorCipher } from '../src/encryption/ciphers.js';
import { decryptOfficeDocument, encryptOfficeDocument, readOfficeEncryption } from '../src/office-encryption.js';
import { Ole2DocumentError, Ole2PasswordError } from '../src/ole2-document-error.js';
import { readRecords } from '../src/legacy-excel-biff8.js';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { UnsupportedOle2EditError } from '../src/ole2-document-base.js';
import { parseDoc, parseOle2, parseXls } from '../src/ole2-document.js';
import { buildOle2 } from '../src/ole2-parser-write.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { readXlsWorkspace } from '../src/legacy-excel-old-workspace.js';
import { readXlsWorkbook, XlsReadError } from '../src/legacy-excel-workbook.js';
import { ascii, bof, chart, drawing, EOF, oldSheet, oldWorkbook, oldWorkbookOfAll, rec, records, RESULTS, text8, tokens, u16, type Version } from './helpers/old-xls.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const VERSIONS: readonly Version[] = [2, 3, 4];
const bytes = (data: readonly number[]): Uint8Array => Uint8Array.from(data);
const sample = (version: 3 | 4): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-biff${version}-poi.xls`, import.meta.url)));
const streamRecords = (file: Uint8Array): { op: number; data: Uint8Array }[] => {
	const stream = unwrapXlsBytes(file).workbookBytes;
	return readRecords(stream, 0, stream.length).map(({ opcode, dataOffset, length }) => ({ op: opcode, data: stream.subarray(dataOffset, dataOffset + length) }));
};
const code = (run: () => unknown): string => {
	try {
		run();
	} catch (error) {
		if (error instanceof XlsReadError || error instanceof Ole2DocumentError) return error.code;
		throw error;
	}
	return 'accepted';
};

describe.each(VERSIONS)('a file of Excel %i', (version) => {
	const file = bytes(oldSheet(version));
	const document = () => parseXls(file);

	it('has values and formulas', () => {
		const { workbook } = document();
		expect(workbook.biffVersion).toBe(version);
		expect(workbook.sheets.map(({ name, kind }) => [name, kind])).toEqual([['Sheet1', 'worksheet']]);
		const cells = workbook.sheets[0]!.cells;
		const at = (row: number, col: number) => cells.find((cell) => cell.row === row && cell.col === col);
		for (const [row, col, formula, value] of RESULTS) expect(at(row, col)).toMatchObject({ formula, value });
		expect(at(0, 0)?.value).toBe('Old été');
		expect([1, 2, 3, 4].map((row) => at(row, 0)?.value)).toEqual([10, 20, 30, 40]);
		expect([at(0, 3)?.value, at(1, 3)?.value, at(3, 2)?.value]).toEqual([true, { error: '#N/A' }, 40]);
		expect(workbook.names.map(({ name, formula, localSheet }) => [name, formula, localSheet])).toEqual([
			['TOTAL', 'Sheet1!$B$1', undefined],
			['ABOVE', 'Sheet1!A65536', undefined],
			['Print_Area', 'Sheet1!$A$1:$D$8', 0],
		]);
		expect(workbook.externalBooks?.map(({ path }) => path)).toEqual(['OTHER.XLS']);
	});

	it('has formats and layout', () => {
		const { fonts, xfs, sheets: [sheet], numberFormats } = document().workbook;
		const look = (row: number, col: number) => xfs[sheet!.cells.find((cell) => cell.row === row && cell.col === col)!.xf]!;
		expect(fonts[look(2, 3).font]).toMatchObject({ name: 'Arial', size: 10, bold: true, color: { index: 10 } });
		expect(look(2, 3).numFmt).toBe('0.00');
		expect(look(3, 3).numFmtId).toBe(14);
		expect(numberFormats.get(look(4, 3).numFmtId)).toBe('0.000"kg"');
		expect(look(0, 0)).toMatchObject({ alignment: { horizontal: 'center' }, border: { left: { style: version === 2 ? 'thin' : 'medium' } }, fill: { pattern: 'gray125' } });
		expect(sheet!.columns.map(({ firstCol, width, hidden }) => [firstCol, Math.floor(width), hidden])).toEqual([
			[1, 20, false], [8, version === 2 ? 10 : 9, true],
		]);
		expect(sheet!.rows[0]).toMatchObject({ row: 0, height: 30, customHeight: true });
		expect(sheet!.view).toMatchObject({ freeze: { rows: 1, cols: 1 }, activeCell: { row: 2, col: 1 } });
		expect(sheet!.comments).toMatchObject([{ row: 0, col: 0, text: 'A note' }]);
	});

	it('is read-only and returned as it was', () => {
		const opened = document();
		expect(opened.serialize()).toEqual(file);
		expect(opened.entries).toEqual([]);
		opened.compact();
		expect(opened.dirty).toBe(false);
		expect(() => opened.sheets[0]!.setCell(0, 0, 1)).toThrow(`biff${version}-read-only`);
		expect(() => opened.documentProperties.setBuiltIn('title', 'x')).toThrow('excel-4-and-earlier-need-an-upgrade');
		expect(() => opened.serialize({ password: 'x' })).toThrow('excel-4-and-earlier-need-an-upgrade');
		expect(() => encryptOfficeDocument(file, 'x')).toThrow('excel-4-and-earlier-need-an-upgrade');
		expect(opened.documentProperties.custom).toEqual([]);
	});

	it('can be upgraded and edited', () => {
		const opened = document();
		const before = structuredClone(opened.workbook);
		expect(opened.upgradeToBiff8()).toEqual(version === 2 ? ['values of linked workbooks'] : []);
		checkXlsPointers(opened.serialize());
		const after = parseXls(opened.serialize());
		expect(after.workbook.biffVersion).toBe(8);
		expect(after.workbook.sheets[0]!.cells).toEqual(before.sheets[0]!.cells);
		expect(after.workbook.xfs).toEqual(before.xfs);
		expect(after.workbook.names).toEqual(before.names);
		after.sheets[0]!.setCell(1, 0, 12);
		after.recalculate();
		expect(after.sheets[0]!.cell(0, 1).value).toBe(102);
		expect(after.sheets[0]!.cell(6, 2).value).toBe(72);
	});

	it('can be in a compound file', () => {
		const opened = parseXls(new Uint8Array(buildOle2(new Map([['Book', file]]))));
		expect(opened.workbook.biffVersion).toBe(version);
		opened.upgradeToBiff8();
		expect(opened.sheets[0]!.cell(0, 1).value).toBe(100);
	});

	it('can be protected with a password', () => {
		const key = createCipher('secret', { scheme: 'xor', keyBits: 16, encryptsProperties: false });
		if (!(key instanceof XorCipher)) throw new Error('XOR expected');
		const pass = rec(0x2f, u16(key.key, key.verifier));
		const start = 4 + file[2]!;
		const plain = [...file.subarray(0, start), ...pass, ...file.subarray(start)];
		const secret = bytes(plain);
		for (let at = start + pass.length; at < secret.length; ) {
			const from = at + 4;
			const size = secret[at + 2]! | (secret[at + 3]! << 8);
			secret.set(key.records(secret.slice(from, from + size), (from + size) & 15, 'encrypt'), from);
			at = from + size;
		}
		expect(readOfficeEncryption(secret)).toMatchObject({ format: 'xls', scheme: 'xor' });
		expect(code(() => readXlsWorkbook(secret))).toBe('encrypted');
		expect(code(() => parseXls(secret))).toBe('password-required');
		expect(() => parseOle2(secret, { password: 'wrong' })).toThrow(Ole2PasswordError);
		expect(decryptOfficeDocument(secret, 'secret')).toEqual(file);
		const opened = parseXls(secret, { password: 'secret' });
		expect(opened.sheets[0]!.cell(0, 1).value).toBe(100);
		expect(opened.serialize()).toEqual(secret);
		expect(opened.serialize({ password: null })).toEqual(file);
	});

	it('is refused when damaged', () => {
		for (const length of [file.length - 1, file.length - 4, 200, 11]) expect(code(() => readXlsWorkbook(file.subarray(0, length)))).toBe('corrupt');
		expect(code(() => parseDoc(file))).toBe('format-mismatch');
		expect(() => parseOle2(file, { expect: 'cfb' })).toThrow();
		expect(code(() => parseXls(file.subarray(0, 300)))).toBe('unsupported-model');
		const outside = bytes([...bof(version), ...records(version).number(20000, 0, 1), ...EOF]);
		expect(code(() => readXlsWorkbook(outside))).toBe('corrupt');
	});

	it('fails cleanly for changed bytes', () => {
		let seed = 7 + version;
		const next = (limit: number): number => (seed = (seed * 48271) % 0x7fffffff) % limit;
		for (let run = 0; run < 400; run++) {
			const changed = new Uint8Array(file);
			for (let i = 0; i <= run % 3; i++) changed[8 + next(changed.length - 8)] = next(256);
			try {
				parseXls(changed).upgradeToBiff8();
			} catch (error) {
				if (!(error instanceof Ole2DocumentError || error instanceof UnsupportedOle2EditError)) {
					throw new Error(`run ${run}: ${error instanceof Error ? error.stack : String(error)}`);
				}
			}
		}
	});
});

describe('Excel 2 without cell formats of its own', () => {
	it('takes them from the cells', () => {
		const file = bytes([
			...bof(2),
			...rec(0x20, u16(2, 4), [0, 1, 0, 0, 1, 0], u16(0)),
			...rec(8, u16(2, 0, 0, 0, 0), [0], u16(0)),
			...rec(8, u16(3, 0, 0, 500, 0), [1], u16(0), [0, 1, 3], u16(0)),
			...rec(0x1e, [7, ...Array.from('General', (char) => char.charCodeAt(0))]), ...rec(0x1e, [4, 0x30, 0x2e, 0x30, 0x30]),
			...rec(3, u16(0, 0), [0, 1, 0x80 | 2], [0, 0, 0, 0, 0, 0, 0xf8, 0x3f]),
			...EOF,
		]);
		const { xfs, sheets } = parseXls(file).workbook;
		const cell = sheets[0]!.cells[0]!;
		expect(cell.value).toBe(1.5);
		expect(xfs[cell.xf]).toMatchObject({ numFmt: '0.00', alignment: { horizontal: 'center' }, fill: { pattern: 'gray125' } });
		const { rows, columns } = sheets[0]!;
		expect(rows.map(({ row, height, hidden, xf }) => [row, height, hidden, xf !== undefined && xfs[xf]!.alignment.horizontal])).toEqual([
			[0, 12.75, false, false], [2, 12.75, true, false], [3, 25, false, 'right'],
		]);
		expect(columns).toMatchObject([{ firstCol: 2, lastCol: 3, hidden: false }]);
		expect(xfs[columns[0]!.xf]).toMatchObject({ numFmt: '0.00' });
	});
});

describe('Excel 4 workbooks', () => {
	it('have several sheets', () => {
		const document = parseXls(bytes(oldWorkbookOfAll()));
		const { workbook } = document;
		expect(workbook.sheets.map(({ name, kind }) => [name, kind])).toEqual([
			['First', 'worksheet'], ['Second one', 'worksheet'], ['Orders', 'macro'], ['Picture', 'chart'],
		]);
		expect(workbook.structureLocked).toBe(true);
		expect(workbook.unsupported).toContain('charts');
		const second = workbook.sheets[1]!;
		expect(second.cells.map(({ formula, value }) => [formula, value])).toEqual([
			['First!A2', 10], ['A1+1', 11], ['SUM(First!$A$2:$A$5)', 100], ['LOCAL*2', 22],
		]);
		expect(second.cells[1]!.xf).toBe(workbook.sheets[0]!.cells.find(({ row, col }) => row === 2 && col === 3)!.xf);
		expect(workbook.names.filter(({ name }) => name === 'RATE' || name === 'LOCAL')).toMatchObject([
			{ name: 'RATE', formula: '7' }, { name: 'LOCAL', formula: "'Second one'!$A$2", localSheet: 1 },
		]);
		expect(document.upgradeToBiff8()).toEqual(['charts']); // Its chart has no records.
		const [first] = parseXls(document.serialize()).workbook.sheets;
		expect(first!.shapes.map(({ type, text }) => [type, text?.text])).toEqual([
			['rectangle', undefined], ['textBox', 'Box text'], ['line', undefined],
		]);
	});

	it('are refused when they only list files, or are a chart without records', () => {
		expect(code(() => readXlsWorkbook(bytes([...bof(4, 0x100), ...EOF])))).toBe('unsupported-version');
		expect(code(() => readXlsWorkbook(bytes([...bof(3, 0x100), ...EOF])))).toBe('unsupported-version');
		const chart = parseXls(bytes([...bof(4, 0x20), ...EOF]));
		expect(chart.workbook.sheets[0]!.kind).toBe('chart');
		expect(() => chart.upgradeToBiff8()).toThrow('chart-not-convertible');
	});

	it('get a name for a sheet without one', () => {
		const stream = oldSheet(4, { content: [] });
		const names = parseXls(bytes(oldWorkbook([{ name: '', stream }, { name: 'a/b', stream }, { name: 'A?B', stream }]))).workbook.sheets.map(({ name }) => name);
		expect(names).toEqual(['Sheet1', 'a_b', 'Sheet3']);
	});
});

describe('macros of drawings', () => {
	const file = (version: 3 | 4, ...macros: string[]) =>
		parseXls(bytes(oldSheet(version, { content: [], end: macros.flatMap((macro, i) => drawing(version, i + 1, 7, 10 + i * 4, 0, 'Push', 2, text8(macro))) })));
	const macros = (document: ReturnType<typeof parseXls>) => parseXls(document.serialize()).workbook.sheets[0]!.controls.map(({ macro }) => macro);

	it.each([3, 4] as const)('are names and cells of macro sheets in Excel %i', (version) => {
		const document = file(version, 'TOOLS.XLM!Go', 'TOOLS.XLM!go', 'Local', "'C:\\DIR\\MY TOOLS.XLM'!Go", 'TOOLS.XLM!R3C1', '[BOOK.XLW]Sheet!Go', 'TOOLS.XLM!R3C1:R4C2');
		expect(document.upgradeToBiff8()).toEqual([]);
		expect(macros(document)).toEqual([
			'TOOLS.XLM!Go', 'TOOLS.XLM!Go', 'Local', "'MY TOOLS.XLM'!Go", "'[TOOLS.XLM]TOOLS'!$A$3", "'[BOOK.XLW]Sheet'!Go", "'[TOOLS.XLM]TOOLS'!$A$3:$B$4",
		]);
		expect(document.workbook.externalBooks?.map(({ path, names }) => [path, names?.map(({ name, sheet }) => [name, sheet])])).toEqual([
			['TOOLS.XLM', [['Go', undefined]]], ['C:\\DIR\\MY TOOLS.XLM', [['Go', undefined]]], ['BOOK.XLW', [['Go', 'Sheet']]],
		]);
	});

	it('can belong to a group', () => {
		const common = [...u16(1, 0, 0, 1, 0x6011), ...u16(0, 0, 10, 0, 2, 0, 13, 0), ...u16(8, 0xff)];
		const group = rec(0x5d, common, u16(0, 0, 2), new Array<number>(16).fill(0), text8('X.XLM!G'));
		const document = parseXls(bytes(oldSheet(3, { content: [], end: [...group, ...drawing(3, 2, 7, 10, 0, 'Push', 2)] })));
		expect(document.upgradeToBiff8()).toEqual([]);
		const [found] = streamRecords(document.serialize()).filter(({ op }) => op === 0x5d);
		// After the parts of every object and of a group comes the macro: a name of another file.
		expect([...found!.data.subarray(22, 46)]).toEqual([...u16(6, 2, 0), ...u16(4, 14, 7), 0, 0, 0, 0, 0x39, ...u16(0, 1, 0), 0]);
	});

	it('are lost where Excel 16 loses them', () => {
		const document = file(4, 'TOOLS.XLM!$A$3', 'C:\\DIR\\X.XLM!Go', 'MY TOOLS.XLM!Go', '!Go', 'R3C1', 'A.XLM!R0C1', '');
		expect(document.upgradeToBiff8()).toEqual(['macros assigned to drawings']);
		expect(macros(document)).toEqual([undefined, undefined, undefined, undefined, undefined, undefined, undefined]);
		expect(parseXls(document.serialize()).workbook.sheets[0]!.controls[0]).toMatchObject({ kind: 'button', text: { text: 'Push' } });
	});
});

it('gives functions of Excel 2 the number of arguments that they are stored with later', () => {
	const r = records(2), t = tokens(2);
	// `WINDOWS`, `GET.NAME`, `ENABLE.COMMAND`, `DDB` and `TRUNC`, which Excel 16 reads in the same way.
	const list = [[91, 0], [107, 1], [154, 4], [144, 4], [197, 1]] as const;
	const document = parseXls(bytes(oldSheet(2, {
		kind: 0x40,
		content: list.flatMap(([id, count], row) => r.formula(row, 0, 1, [...Array.from({ length: count }, () => t.int(1)).flat(), ...t.func(id)])),
	})));
	document.upgradeToBiff8();
	const stream = readCompoundFileStream(document.serialize(), ['Workbook'])!;
	const found = parseXlsStream(stream).substreams[0]!.records.filter(({ op }) => op === 0x0006).map(({ data }) => [...data.slice(-4)]);
	expect(found).toEqual(list.map(([id, count]) => [0x42, count, id, 0]));
});

it('keeps the jumps of Excel 2 that have no mark', () => {
	const t = tokens(2), r = records(2);
	const [yes, no, end] = [t.int(1), t.int(2), t.funcVar(3, 1)];
	const jump = (distance: number) => [0x19, 0, distance];
	const code = [
		...t.ref(1, 0), ...t.jumpIfFalse(yes.length + 3), ...yes, ...jump(no.length + 3 + end.length - 1), ...no, ...jump(end.length - 1), ...end,
	];
	const document = parseXls(bytes(oldSheet(2, { content: [...r.formula(0, 0, 2, code), ...r.number(1, 0, 0)] })));
	document.upgradeToBiff8();
	const { substreams } = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!);
	const data = substreams[0]!.records.find(({ op }) => op === 0x0006)!.data;
	// `IF` with the distances of the longer tokens; Excel 16 refuses an array formula without its jumps.
	expect([...data.slice(22 + 5)]).toEqual([0x19, 2, 7, 0, 0x1e, 1, 0, 0x19, 8, 10, 0, 0x1e, 2, 0, 0x19, 8, 3, 0, 0x42, 3, 1, 0]);
});

it('keeps names for several ranges of Excel 2 as Excel stores them', () => {
	const t = tokens(2), r = records(2);
	const areas = [...t.area(1, 2, 0, 0, false), ...t.area(4, 4, 0, 0, false), 0x10];
	const document = parseXls(bytes(oldSheet(2, { content: [...r.name('PARTS', [0x2e, areas.length, ...areas]), ...r.number(1, 0, 5)] })));
	expect(document.workbook.names.map(({ name, formula }) => [name, formula])).toEqual([['PARTS', 'Sheet1!$A$2:$A$3,Sheet1!$A$5:$A$5']]);
	document.upgradeToBiff8();
	const { globals } = parseXlsStream(readCompoundFileStream(document.serialize(), ['Workbook'])!);
	// Excel 16 refuses the whole file with 0x2e in it.
	expect(globals.find(({ op }) => op === 0x0018)!.data[14 + 1 + 5 * 2]).toBe(0x29);
});

it.each(VERSIONS)('lists the files of a workspace of Excel %i', (version) => {
	const file = bytes([
		...bof(version, 0x100), ...rec(0x38, u16(1, 0x40)), ...rec(0x38, u16(0, 0x10)), ...rec(0x38, u16(2, 0x20)),
		...rec(0x17, text8('\x01A.XLS')), ...rec(0x17, text8('\x01B.XLM')), ...rec(0x17, text8('\x01\x01CDIR\x03\xc9.XLC')), ...EOF,
	]);
	expect(readXlsWorkspace(file)).toEqual({
		biffVersion: version,
		files: [{ path: 'A.XLS', kind: 'worksheet' }, { path: 'B.XLM', kind: 'macro' }, { path: 'C:\\DIR\\\xc9.XLC', kind: 'chart' }],
	});
	// It has no cells to upgrade, and Excel 16 opens the files it lists.
	expect(code(() => parseXls(file))).toBe('unsupported-model');
	expect(code(() => readXlsWorkbook(file))).toBe('unsupported-version');
	for (let length = 0; length < file.length; length++) expect(readXlsWorkspace(file.subarray(0, length))).toBeUndefined();
	expect(readXlsWorkspace(bytes(oldSheet(version)))).toBeUndefined();
	expect(readXlsWorkspace(bytes(oldWorkbookOfAll()))).toBeUndefined();
});

it.each(VERSIONS)('keeps the consolidation settings of Excel %i', (version) => {
	const file = (...sources: number[][]): number[] => oldSheet(version, { content: [], end: [...rec(0x50, u16(4, 1, 1, 0)), ...sources.flat()] });
	const document = parseXls(bytes(file(
		rec(0x51, u16(1, 3), [1, 2], text8('\x01DATA.XLS')), rec(0x51, u16(4, 6), [0, 0], text8('\x02')), rec(0x52, text8('RANGE'), text8('\x01MORE.XLS')),
	)));
	expect(document.upgradeToBiff8()).toEqual([]);
	const unicode = (text: string): number[] => [...u16(text.length), 1, ...u16(...ascii(text))];
	expect(streamRecords(document.serialize()).filter(({ op }) => op >= 0x50 && op <= 0x52).map(({ op, data }) => [op, [...data]])).toEqual([
		[0x50, u16(4, 1, 1, 0)],
		[0x51, [...u16(1, 3), 1, 2, ...unicode('\x01DATA.XLS')]],
		[0x51, [...u16(4, 6), 0, 0, ...unicode('\x02Sheet1')]],
		[0x52, [...unicode('RANGE'), ...unicode('\x01MORE.XLS')]],
	]);
	expect(code(() => readXlsWorkbook(bytes(file(rec(0x51, u16(1, 3), [1, 2], [9, 65])))))).toBe('corrupt');
});

describe.each(VERSIONS)('charts of Excel %i', (version) => {
	const r = records(version);
	const content = [0, 1, 2].flatMap((row) => [...r.number(row, 0, row + 1), ...r.number(row, 1, (row + 1) * 10), ...r.number(row, 2, (row + 1) * 5)]);
	const upgraded = (file: readonly number[]) => {
		const document = parseXls(bytes(file));
		expect(document.upgradeToBiff8()).toEqual([]);
		return parseXls(document.serialize());
	};
	const cache = (values: { cache?: readonly unknown[] } | undefined): readonly unknown[] | undefined => values?.cache;

	it('become charts on their sheet', () => {
		const { workbook } = upgraded(oldSheet(version, { content, end: chart(version) }));
		expect(workbook.unsupported).toEqual([]);
		const [found] = workbook.sheets[0]!.charts;
		expect(found).toMatchObject({
			anchor: { from: { row: 2, col: 4 }, to: { row: 20, col: 10 } },
			type: 'column',
			groups: [{ type: 'column', gap: 50, secondary: false }, { type: 'line', secondary: true }],
			title: { text: 'Heading' },
			legend: { position: 'right' },
			// The drawing has automatic colours: 24 and 25 in it would be others.
			chartArea: { fill: { rgb: 'FFFFFF' }, line: { rgb: '000000' } },
			axes: { value: { majorGridlines: true, majorGridlineFormat: { style: 'dash', rgb: '808080' } }, category: { majorGridlines: false } },
			series: [
				{ name: { text: 'Tall' }, group: 0, values: { formula: 'Sheet1!$B$1:$B$3', cache: [10, 20, 30] }, categories: { formula: 'Sheet1!$A$1:$A$3', cache: [1, 2, 3] }, fill: { rgb: '008000' }, line: { rgb: 'FF0000' } },
				{ name: { text: 'Flat' }, group: 1, values: { formula: 'Sheet1!$C$1:$C$3', cache: [5, 10, 15] } },
			],
			shapes: [
				{ type: 'textBox', text: { text: 'A remark' }, position: { left: 0.125, width: 0.1875 } },
				{ type: 'line', line: { color: { rgb: '0000FF' }, end: { type: 'triangle' } } },
			],
		});
	});

	it('become a sheet of their own', () => {
		const document = upgraded(chart(version, { alone: true, source: '\x01DATA.XLS' }));
		const { workbook } = document;
		expect(workbook.sheets.map(({ kind }) => kind)).toEqual(['chart']);
		const [found] = workbook.sheets[0]!.charts;
		// What the other file held is only in the chart. Excel 2 starts the values of a second group later.
		expect(found!.series.map(({ group, values, categories }) => [group, cache(values), cache(categories)])).toEqual([
			[0, [10, 20, 30], [1, 2, 3]], [1, [5, 10, 15], [1, 2, 3]],
		]);
		expect(workbook.externalBooks?.map(({ path }) => path)).toEqual(['DATA.XLS']);
		// A header of Excel 2 to 95 is bytes: Excel 16 does not open a file that keeps it that way.
		const headers = streamRecords(document.serialize()).filter(({ op }) => op === 0x14).map(({ data }) => [...data]);
		expect(headers).toEqual([[2, 0, 1, 0x26, 0, 0x66, 0]]);
		// Dates as categories do not make a time axis, as none of these versions has one.
		expect(streamRecords(document.serialize()).filter(({ op }) => op === 0x1062).map(({ data }) => data[16])).toEqual([0x6f, 0x6f]);
	});

	it('are damaged without harm', () => {
		const file = bytes(oldSheet(version, { content, end: chart(version) }));
		const from = file.length - chart(version).length;
		let seed = 11 + version;
		const next = (limit: number): number => (seed = (seed * 48271) % 0x7fffffff) % limit;
		for (let run = 0; run < 400; run++) {
			const changed = new Uint8Array(file);
			for (let i = 0; i <= run % 3; i++) changed[from + next(changed.length - from)] = next(256);
			try {
				parseXls(changed).upgradeToBiff8();
			} catch (error) {
				if (!(error instanceof Ole2DocumentError || error instanceof UnsupportedOle2EditError)) throw new Error(`run ${run}: ${error instanceof Error ? error.stack : String(error)}`);
			}
		}
	});
});

describe('files of Apache POI', () => {
	it.each([[3, 350, [21, 2, '9090*76/2000', 345.42]], [4, 1654, [12, 1, 'SUM(B15+B61+B63)', 168184400]]] as const)('reads and upgrades Excel %i', (version, count, [row, col, formula, value]) => {
		const document = parseXls(sample(version));
		const before = structuredClone(document.workbook.sheets[0]!.cells);
		expect(before).toHaveLength(count);
		expect(before.find((cell) => cell.row === row && cell.col === col)).toMatchObject({ formula, value });
		// The formulas of real files give the results that are stored in them.
		expect(document.upgradeToBiff8()).toEqual(['printer settings']);
		expect(document.workbook.sheets[0]!.cells).toEqual(before);
		expect(document.recalculate().uncalculated).toEqual([]);
		for (const cell of document.workbook.sheets[0]!.cells) {
			const old = before.find((item) => item.row === cell.row && item.col === cell.col)!;
			if (typeof old.value === 'number') expect(cell.value).toBeCloseTo(old.value, 6);
		}
	});
});
