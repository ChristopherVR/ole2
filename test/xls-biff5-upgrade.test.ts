import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { biff5Decoder, upgradeBiff5Records } from '../src/legacy-excel-biff5-records.js';
import { convertSettings } from '../src/legacy-excel-biff5-settings.js';
import { parseXls } from '../src/ole2-document.js';
import { readOlePropertySetStream } from '../src/index.js';
import { buildOle2 } from '../src/ole2-parser-write.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const fixture = (): Uint8Array =>
	new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-biff5.xls', import.meta.url)));

/** The fixture with records changed in place. */
function patched(change: (op: number, data: Uint8Array, header: DataView) => void): XlsDocument {
	const stream = new Uint8Array(unwrapXlsBytes(fixture()).workbookBytes);
	const view = new DataView(stream.buffer);
	for (let at = 0; at + 4 <= stream.length; ) {
		const size = view.getUint16(at + 2, true);
		const op = view.getUint16(at, true);
		if (op === 0) break;
		change(op, stream.subarray(at + 4, at + 4 + size), new DataView(stream.buffer, at, 4));
		at += 4 + size;
	}
	return parseXls(new Uint8Array(buildOle2(new Map([['Book', stream]]))));
}

describe('upgrading Excel 5.0/95 workbooks', () => {
	it('keeps everything it reads', () => {
		const document = parseXls(fixture());
		const before = structuredClone(document.workbook);
		expect(document.upgradeToBiff8()).toEqual([]);
		expect(document.dirty).toBe(true);
		expect(document.workbook.biffVersion).toBe(8);
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		const after = parseXls(bytes).workbook;
		expect(after.names).toEqual(before.names);
		// The note has a font of its own.
		expect(after.fonts.slice(0, before.fonts.length)).toEqual(before.fonts);
		expect(after.xfs).toEqual(before.xfs);
		expect(after.externalBooks).toEqual([
			{
				path: 'ole2-remote.xls',
				sheets: [{ name: 'Remote sheet', cells: [{ row: 1, col: 1, value: 7 }] }],
			},
		]);
		before.sheets.forEach((sheet, index) => {
			const next = after.sheets[index]!;
			expect(next.cells).toEqual(sheet.cells);
			expect(next.rows).toEqual(sheet.rows);
			expect(next.columns).toEqual(sheet.columns);
			expect(next.view).toEqual(sheet.view);
			expect(next.comments.map(({ row, col, text }) => [row, col, text])).toEqual(
				sheet.comments.map(({ row, col, text }) => [row, col, text]),
			);
		});
		const title = (input: Uint8Array) =>
			readOlePropertySetStream(input, 'summary');
		expect(title(bytes)).toEqual(title(fixture()));
		expect(document.upgradeToBiff8()).toEqual([]);
	});

	it('runs the example of the Excel guide', () => {
		const document = parseXls(fixture());
		if (document.workbook.biffVersion === 5) expect(document.upgradeToBiff8()).toEqual([]);
		document.sheets[0]!.setCell(0, 0, 'edited');
		expect(parseXls(document.serialize()).sheets[0]!.cell(0, 0).value).toBe('edited');
	});

	it('leaves out fonts that start after the text of a cell', () => {
		// As in two public workbooks, whose last font starts where the text ends.
		let texts = 0;
		const document = patched((op, data) => {
			if (op !== 0x00d6) return;
			const length = data[6]!;
			const runs = 8 + length;
			data[runs + 1 + (data[runs]! - 1) * 2] = length;
			texts++;
		});
		expect(texts).toBeGreaterThan(0);
		const before = document.workbook.sheets.flatMap(({ cells }) => cells).filter(({ richText }) => richText);
		expect(document.upgradeToBiff8()).toEqual([]);
		const after = parseXls(document.serialize()).workbook.sheets.flatMap(({ cells }) => cells);
		for (const { row, col, value, richText } of before) {
			const cell = after.find((item) => item.row === row && item.col === col && item.value === value)!;
			expect(cell.richText ?? []).toEqual(richText!.filter(({ start }) => start < String(value).length));
		}
	});

	it('allows every edit afterwards', () => {
		const document = parseXls(fixture());
		document.upgradeToBiff8();
		const sheet = document.sheets[0]!;
		sheet.setCell(0, 0, 7);
		sheet.setFormula(20, 0, 'SUM(A1:A10)&"日本"');
		sheet.setComment(3, 3, { text: 'new' });
		document.addSheet('More');
		expect(document.recalculate().uncalculated).toEqual([]);
		const next = parseXls(document.serialize()).sheets[0]!;
		expect(next.cell(20, 0).value).toBe('61日本');
		// Jumps inside IF and CHOOSE lead to the right tokens.
		expect(next.cell(6, 3).value).toBe('big');
		expect(next.comments).toHaveLength(2);
	});

	it('reports what it leaves out', () => {
		let kept = 0;
		const document = patched((op, data, header) => {
			// The last tab becomes a chart, an unused record a filter.
			if (op === 0x0085 && data.length === 13) data[5] = 2;
			if (op === 0x00ab) header.setUint16(0, 0x009d, true);
			// `=A1/0` and the name `Rate` get an unknown token.
			if (op === 0x0006 && data[0] === 7 && data[2] === 3) data[22] = 0x7f;
			if (op === 0x0018 && kept++ === 1) data[18] = 0x7f;
		});
		expect(document.upgradeToBiff8().sort()).toEqual([
			'contents of module sheets',
			'definitions of names',
			'filters',
			'formulas, replaced by their values',
		]);
		const [main, , , last] = document.sheets;
		expect(main!.cell(7, 3)).toMatchObject({ value: { error: '#DIV/0!' }, formula: undefined });
		expect(main!.cell(2, 3).formula).toBe('Rate*2+Local');
		expect(document.workbook.names.find((name) => name.name === 'Rate')!.formula).toBe('#REF!');
		expect(last!.cells).toEqual([]);
	});

	it('leaves the document unchanged when it refuses', () => {
		const document = patched((op, data) => {
			// The shared formula cannot be decoded, so its cells have no formula to keep.
			if (op === 0x04bc) data[10] = 0x7f;
		});
		const bytes = document.serialize();
		expect(() => document.upgradeToBiff8()).toThrow('formula-not-convertible');
		expect(document.serialize()).toEqual(bytes);
		expect(document.dirty).toBe(false);
		expect(document.workbook.biffVersion).toBe(5);
	});

	it('writes no value that Excel refuses a file for', () => {
		const record = (opcode: number, ...data: number[]) => ({ opcode, offset: -1, data: Uint8Array.from(data), continues: [] });
		// The reserved byte of a shared formula, `=RC` for A1:A2.
		const all = [record(0x0809, 0, 5, 5, 0, 0, 0, 0, 0), record(0x04bc, 0, 0, 1, 0, 0, 0, 3, 2, 4, 0, 0x4c, 0, 0xc0, 0), record(0x0014, 2, 0x26, 0x41), record(0x0015), record(0x000a)];
		const next = upgradeBiff5Records(all);
		expect([...next.find(({ opcode }) => opcode === 0x04bc)!.data.subarray(0, 10)]).toEqual([0, 0, 1, 0, 0, 0, 0, 2, 5, 0]);
		// Headers of charts are converted like those of sheets.
		expect([...next.find(({ opcode }) => opcode === 0x0014)!.data]).toEqual([2, 0, 1, 0x26, 0, 0x41, 0]);
		expect(next.find(({ opcode }) => opcode === 0x0015)!.data).toHaveLength(0);
		// Any number but 0 is protection.
		expect([...convertSettings(0x0012, Uint8Array.of(0xff, 0xff), new TextDecoder())!]).toEqual([1, 0]);
		expect([...convertSettings(0x0012, Uint8Array.of(0, 0), new TextDecoder())!]).toEqual([0, 0]);
	});

	it('converts texts and links outside formulas', () => {
		const record = (opcode: number, data: number[], offset = -1) => ({
			opcode,
			offset,
			data: Uint8Array.from(data),
			continues: [],
		});
		// Code page 1251, a named cell style and nothing else.
		const records = [
			record(0x0809, [0, 5, 5, 0, 0, 0, 0, 0], 0),
			record(0x0042, [0xe3, 0x04]),
			record(0x0293, [3, 0, 2, 0xc4, 0xe0]),
			record(0x000a, []),
		];
		expect(biff5Decoder(records).decode(Uint8Array.of(0xc4, 0xe0))).toBe('Да');
		const style = upgradeBiff5Records(records).find(({ opcode }) => opcode === 0x0293)!;
		expect([...style.data]).toEqual([3, 0, 2, 0, 1, 0x14, 0x04, 0x30, 0x04]);
	});

	it('survives damaged input', { timeout: 30_000 }, () => {
		const source = unwrapXlsBytes(fixture()).workbookBytes;
		for (let seed = 1; seed <= 60; seed++) {
			const bytes = new Uint8Array(source);
			let value = seed * 6101;
			for (let i = 0; i < 6; i++) {
				value = (value * 1103515245 + 12345) & 0x7fffffff;
				bytes[8 + (value % (bytes.length - 8))] = value >>> 16;
			}
			let document: XlsDocument;
			try {
				document = parseXls(new Uint8Array(buildOle2(new Map([['Book', bytes]]))));
			} catch {
				continue;
			}
			const before = document.serialize();
			try {
				document.upgradeToBiff8();
			} catch (error) {
				expect((error as Error).name).toBe('UnsupportedOle2EditError');
				expect(document.serialize()).toEqual(before);
			}
		}
	});
});
