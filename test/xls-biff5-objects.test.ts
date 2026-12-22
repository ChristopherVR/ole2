import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { convertSettings } from '../src/legacy-excel-biff5-settings.js';
import { parseXls } from '../src/ole2-document.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { buildOle2 } from '../src/ole2-parser-write.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const fixture = (): Uint8Array =>
	new Uint8Array(
		readFileSync(new URL('./fixtures/xls/workbook-biff5-objects.xls', import.meta.url)),
	);
const decoder = new TextDecoder('windows-1252');

function upgraded(): XlsDocument {
	const document = parseXls(fixture());
	expect(document.upgradeToBiff8()).toEqual([]);
	return document;
}

interface Found {
	op: number;
	data: Uint8Array;
	depth: number;
	sheet: number;
}

function records(document: XlsDocument): Found[] {
	const stream = unwrapXlsBytes(document.serialize()).workbookBytes;
	const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
	const out: Found[] = [];
	let depth = 0;
	let sheet = -2;
	for (let at = 0; at + 4 <= stream.length; ) {
		const op = view.getUint16(at, true);
		const size = view.getUint16(at + 2, true);
		if (op === 0x0809 && depth++ === 0) sheet++;
		out.push({ op, data: stream.subarray(at + 4, at + 4 + size), depth, sheet });
		if (op === 0x000a) depth--;
		at += 4 + size;
	}
	return out;
}

/** Object type and id of every `OBJ` record of a sheet. */
const objects = (all: readonly Found[], sheet: number): number[] =>
	all.filter((item) => item.op === 0x005d && item.sheet === sheet && item.depth === 1).map(({ data }) => data[4]!);

describe('objects of Excel 5.0/95 workbooks', () => {
	it('carries charts over with their data', () => {
		const document = upgraded();
		checkXlsPointers(document.serialize());
		const sheets = document.workbook.sheets;
		const [columns, lines] = sheets[1]!.charts;
		expect(columns).toMatchObject({ type: 'column', title: { text: 'Sales' } });
		expect(columns!.series.map(({ values }) => values)).toMatchObject([
			{ formula: 'Data!$C$2:$C$5' },
			{ formula: 'Data!$D$2:$D$5', cache: [1.5, 3, 4.5, 6] },
		]);
		// Values typed into a chart are part of the file.
		expect(lines!.series[0]).toMatchObject({
			values: { cache: [1, 2, 3] },
			categories: { cache: ['a', 'b', 'c'] },
		});
		const tab = sheets.find(({ name }) => name === 'Chart tab')!;
		expect(tab).toMatchObject({ kind: 'chart', charts: [{ type: 'pie' }] });
	});

	it('carries shapes and controls over', () => {
		const all = records(upgraded());
		// Text box, line, polygon, picture, group with two shapes, controls and charts.
		expect(objects(all, 1)).toEqual([6, 1, 0x1e, 8, 0, 2, 3, 7, 0x0b, 0x0c, 0x11, 0x14, 0x12, 0x13, 5, 5]);
		const texts = all.filter(({ op, sheet }) => op === 0x01b6 && sheet === 1);
		expect(texts).toHaveLength(5);
		const [text, runs] = all.slice(all.indexOf(texts[0]!) + 1);
		expect(decoder.decode(text!.data.subarray(1))).toBe('Hello wörld bold');
		expect(runs!.data.length % 8).toBe(0);
		// The check box is linked to H1, the button and the text box run a macro.
		const parts = all.filter(({ op, sheet }) => op === 0x005d && sheet === 1).map(({ data }) => Buffer.from(data).toString('hex'));
		expect(parts[8]).toContain('14000c000500000000002400000700');
		for (const index of [0, 7]) expect(parts[index]).toContain('04000c000500000000002302000000');
		expect(upgraded().workbook.sheets[1]!.pictures).toMatchObject([{ name: 'pic', format: 'bmp', widthPx: 2 }]);
	});

	it('carries dialog and macro sheets over', () => {
		const document = upgraded();
		const all = records(document);
		const tab = (name: string): number => document.workbook.sheets.findIndex((sheet) => sheet.name === name);
		expect(objects(all, tab('Dlg'))).toEqual([0x0f, 7, 7, 0x0d]);
		const macro = all.filter(({ sheet }) => sheet === tab('Mac'));
		expect([...macro[0]!.data.subarray(2, 4)]).toEqual([0x40, 0]);
		expect(macro.filter(({ op }) => op === 0x0006)).toHaveLength(2);
		expect(document.workbook.sheets[tab('Mac')]!.kind).toBe('macro');
	});

	it('carries filters and scenarios over', () => {
		const all = records(upgraded()).filter(({ sheet }) => sheet === 0);
		const filter = all.find(({ op }) => op === 0x009e)!;
		expect(decoder.decode(filter.data.subarray(24))).toBe('\u0001S\0o\0u\0t\0h\0\u0001x\0');
		// An arrow for each of the four columns.
		expect(objects(all, 0)).toEqual([0x14, 0x14, 0x14, 0x14]);
		const scenario = all.find(({ op }) => op === 0x00af)!;
		expect(new TextDecoder('utf-16le').decode(scenario.data.subarray(8, 16))).toBe('Best');
	});

	it('keeps pivot tables that can be refreshed and changed', () => {
		const document = upgraded();
		const pivot = document.sheets.find(({ name }) => name === 'Pivot')!;
		expect(pivot.snapshot.pivotTables).toMatchObject([
			{ name: 'Sales', rows: ['Item'], pages: ['Region'], values: [{ name: 'N', field: 'Units', function: 'sum' }] },
		]);
		document.sheets[0]!.setCell(1, 2, 100);
		pivot.refreshPivotTable('Sales');
		expect(pivot.cell(5, 1).value).toBe(103);
	});

	it('shows shapes and controls in the model and lets them change', () => {
		const document = upgraded();
		const sheet = document.sheets[1]!;
		const { shapes, controls, oleObjects } = document.workbook.sheets[1]!;
		expect(shapes.map(({ kind }) => kind)).toEqual(['textBox', 'line', 'freeform', 'group', 'shape', 'shape']);
		expect(shapes[0]!.text?.text).toBe('Hello wörld bold');
		expect(shapes[2]!.path?.steps.length).toBeGreaterThan(2);
		expect(shapes.filter(({ groupId }) => groupId === shapes[3]!.id)).toHaveLength(2);
		expect(controls.map(({ kind }) => kind)).toEqual(['button', 'checkBox', 'optionButton', 'scrollBar', 'dropDown', 'listBox', 'groupBox']);
		expect(controls[1]!.linkedCell).toContain('$H$1');
		expect(oleObjects).toEqual([]);
		// Filter arrows belong to the filter.
		expect(document.workbook.sheets[0]!.controls).toEqual([]);
		sheet.shapes[0]!.format({ fill: { color: { rgb: 'FFCC00' } } });
		sheet.shapes[4]!.remove();
		sheet.controls[1]!.set({ checked: true });
		const next = parseXls(document.serialize());
		expect(next.workbook.sheets[1]!.shapes[0]!.fill.color).toEqual({ rgb: 'FFCC00' });
		expect(next.workbook.sheets[1]!.controls[1]!.checked).toBe(true);
		checkXlsPointers(document.serialize());
	});

	it('allows edits of what it carried over, in a protected file too', { timeout: 30_000 }, () => {
		const document = upgraded();
		const sheet = document.sheets[1]!;
		sheet.charts[0]!.remove();
		sheet.pictures[0]!.remove();
		document.sheets[0]!.setCell(1, 2, 42);
		const bytes = document.serialize({ password: 'secret' });
		const again = parseXls(bytes, { password: 'secret' });
		expect(again.sheets[1]!.charts).toHaveLength(1);
		expect(again.workbook.sheets.find(({ name }) => name === 'Pivot')!.pivotTables).toHaveLength(1);
		const plain = again.serialize({ password: null });
		expect(readCompoundFileStream(plain, ['_SX_DB_CUR', '0001'])).toBeDefined();
		checkXlsPointers(plain);
	});

	it('names the objects that it cannot convert', () => {
		const stream = new Uint8Array(readCompoundFileStream(fixture(), ['Book'])!);
		const view = new DataView(stream.buffer);
		let objectsSeen = 0;
		for (let at = 0; at + 4 <= stream.length; ) {
			const op = view.getUint16(at, true);
			const size = view.getUint16(at + 2, true);
			if (!op && !size) break;
			const data = stream.subarray(at + 4, at + 4 + size);
			// An unknown object type, a chart record that is too short, a damaged scenario.
			if (op === 0x005d && !(data[9]! & 0x80) && objectsSeen++ === 0) data[4] = 0x3f;
			if (op === 0x1002 && size === 16) view.setUint16(at, 0x10ff, true);
			if (op === 0x00af) data[4] = 0xf0;
			at += 4 + size;
		}
		const document = parseXls(new Uint8Array(buildOle2(new Map([['Book', stream]]))));
		// Without its storage a pivot table has no data.
		expect(document.upgradeToBiff8().sort()).toEqual(['charts', 'drawings', 'pivot tables', 'scenarios']);
		checkXlsPointers(document.serialize());
	});

	it('converts printer settings', () => {
		const old = new Uint8Array(2 + 0x9c + 4);
		const view = new DataView(old.buffer);
		old.set(new TextEncoder().encode('Printer'), 2);
		view.setUint16(2 + 36, 0x9c, true);
		view.setUint16(2 + 38, 4, true);
		old.set(new TextEncoder().encode('A4'), 2 + 70);
		old.set([1, 2, 3, 4], 2 + 0x9c);
		const next = convertSettings(0x004d, old, decoder)!;
		const text = (at: number, length: number): string => new TextDecoder('utf-16le').decode(next.subarray(at, at + length * 2));
		expect(next.length).toBe(2 + 0xdc + 4);
		expect(text(2, 8)).toBe('Printer\0');
		expect(new DataView(next.buffer, next.byteOffset).getUint16(2 + 68, true)).toBe(0xdc);
		expect(text(2 + 102, 3)).toBe('A4\0');
		expect([...next.subarray(-4)]).toEqual([1, 2, 3, 4]);
		expect(convertSettings(0x004d, old.subarray(0, 60), decoder)).toBeUndefined();
	});

	it('survives damaged input', { timeout: 30_000 }, () => {
		const source = new Uint8Array(readCompoundFileStream(fixture(), ['Book'])!);
		let seed = 7;
		const random = (limit: number): number => (seed = (seed * 48271) % 0x7fffffff) % limit;
		for (let round = 0; round < 60; round++) {
			const stream = new Uint8Array(source);
			for (let i = 0; i < 6; i++) stream[random(stream.length)] = random(256);
			try {
				parseXls(new Uint8Array(buildOle2(new Map([['Book', stream]])))).upgradeToBiff8();
			} catch (error) {
				expect((error as Error).message).toMatch(/Unsupported OLE2 edit|XLS|BIFF|record|CFB|OLE/i);
			}
		}
	});
});
