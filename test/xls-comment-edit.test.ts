import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readRecords } from '../src/legacy-excel-biff8.js';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { parseXls } from '../src/ole2-document.js';
import type { XlsDocument } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name = 'editing'): XlsDocument =>
	parseXls(
		new Uint8Array(readFileSync(new URL(`./fixtures/xls/workbook-${name}.xls`, import.meta.url))),
	);

/** Every drawing's containers, shape counts and shape ids agree with the group's counters. */
function checkDrawings(input: Uint8Array): void {
	const bytes = unwrapXlsBytes(input).workbookBytes;
	const drawings: Uint8Array[] = [];
	let group = new Uint8Array();
	let last: number | undefined;
	const join = (a: Uint8Array | undefined, b: Uint8Array) => Uint8Array.from([...(a ?? []), ...b]);
	// Embedded charts are nested and have drawings of their own.
	const open: Uint8Array[] = [];
	for (const record of readRecords(bytes, 0, bytes.length)) {
		const data = bytes.subarray(record.dataOffset, record.dataOffset + record.length);
		if (record.opcode === 0x809) open.push(new Uint8Array());
		if (record.opcode === 0x0a) drawings.push(open.pop()!);
		const op = record.opcode === 0x3c ? last : record.opcode;
		if (op === 0xeb) group = join(group, data);
		if (op === 0xec) open.push(join(open.pop(), data));
		last = op;
	}
	let shapes = 0;
	const ids = new Set<number>();
	for (const drawing of drawings.filter((item) => item.length)) {
		const view = new DataView(drawing.buffer);
		let own = 0;
		const walk = (start: number, end: number): void => {
			for (let at = start; at < end; ) {
				const size = view.getUint32(at + 4, true);
				const type = view.getUint16(at + 2, true);
				expect(at + 8 + size).toBeLessThanOrEqual(end);
				if (type === 0xf00a) {
					own++;
					const id = view.getUint32(at + 8, true);
					expect(ids.has(id)).toBe(false);
					ids.add(id);
				}
				if ((view.getUint16(at, true) & 0x0f) === 0x0f) walk(at + 8, at + 8 + size);
				at += 8 + size;
			}
		};
		walk(0, drawing.length);
		expect(view.getUint32(16, true)).toBe(own);
		shapes += own;
	}
	if (!shapes) return;
	const view = new DataView(group.buffer);
	expect(view.getUint32(4, true) + 8).toBe(group.length);
	expect(view.getUint32(24, true)).toBe(shapes);
	expect(Math.max(...ids)).toBeLessThan(view.getUint32(16, true));
}

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	checkDrawings(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

describe('XLS comments', () => {
	it('changes text, author and visibility', () => {
		const document = load();
		const sheet = document.sheets[3]!;
		sheet.setComment(0, 2, { text: 'Changed 日本\r\nsecond line' });
		sheet.setComment(1, 2, { text: '', author: 'Zoë', visible: false });
		expect(reopen(document).sheets[3]!.comments).toEqual([
			{ row: 0, col: 2, author: 'Author', text: 'Changed 日本\nsecond line', visible: false },
			{ row: 1, col: 2, author: 'Zoë', text: '', visible: false },
		]);
	});

	it.each([0, 1, 2, 3, 4])('adds and removes comments on sheet %i', (index) => {
		const document = load();
		const sheet = document.sheets[index]!;
		const before = sheet.comments;
		const added = [
			{ row: 0, col: 0, author: '', text: 'First', visible: false },
			{ row: 65535, col: 255, author: 'Me', text: 'x'.repeat(9000), visible: true },
			{ row: 7, col: 3, author: '日本', text: 'ü日本'.repeat(3000), visible: false },
		];
		for (const { row, col, ...comment } of added) sheet.setComment(row, col, comment);
		expect(reopen(document).sheets[index]!.comments).toEqual([...before, ...added]);
		sheet.removeComment(65535, 255);
		expect(reopen(document).sheets[index]!.comments).toEqual([...before, added[0], added[2]]);
		for (const { row, col } of sheet.comments) sheet.removeComment(row, col);
		expect(reopen(document).sheets[index]!.comments).toEqual([]);
		sheet.setComment(3, 3, { text: 'Again' });
		expect(reopen(document).sheets[index]!.comments).toHaveLength(1);
	});

	it('creates the drawing tables of a workbook without any', () => {
		const document = load('1904');
		document.sheets[0]!.setComment(2, 2, { text: 'Only' });
		document.addSheet('More').setComment(1, 1, { text: 'Also' });
		expect(reopen(document).sheets.map((sheet) => sheet.comments.length)).toEqual([1, 1]);
	});

	it('refuses invalid comments', () => {
		const document = load();
		const sheet = document.sheets[3]!;
		const before = document.serialize();
		expect(() => sheet.removeComment(9, 9)).toThrow('comment-not-found');
		expect(() => sheet.setComment(9, 256, { text: 'x' })).toThrow('invalid-cell-coordinate');
		expect(() => sheet.setComment(9, 9, { text: 'x', author: 'x'.repeat(55) })).toThrow(
			'invalid-comment',
		);
		expect(document.serialize()).toEqual(before);
	});
});
