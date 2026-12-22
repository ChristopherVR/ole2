import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readRecords } from '../src/legacy-excel-biff8.js';
import { unwrapXlsBytes } from '../src/legacy-excel-cfb.js';
import { parseXls } from '../src/ole2-document.js';
import { createXls } from '../src/index.js';
import type { XlsDocument } from '../src/xls-document.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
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

/** The comments of a sheet without their box and runs. */
const words = (document: XlsDocument, index: number) =>
	document.sheets[index]!.comments.map(({ row, col, author, text, visible }) => ({
		row,
		col,
		author,
		text,
		visible,
	}));

describe('XLS comments', () => {
	it('changes text, author and visibility', () => {
		const document = load();
		const sheet = document.sheets[3]!;
		sheet.setComment(0, 2, { text: 'Changed 日本\r\nsecond line' });
		sheet.setComment(1, 2, { text: '', author: 'Zoë', visible: false });
		expect(words(reopen(document), 3)).toEqual([
			{ row: 0, col: 2, author: 'Author', text: 'Changed 日本\nsecond line', visible: false },
			{ row: 1, col: 2, author: 'Zoë', text: '', visible: false },
		]);
	});

	it.each([0, 1, 2, 3, 4])('adds and removes comments on sheet %i', (index) => {
		const document = load();
		const sheet = document.sheets[index]!;
		const before = words(document, index);
		const added = [
			{ row: 0, col: 0, author: '', text: 'First', visible: false },
			{ row: 65535, col: 255, author: 'Me', text: 'x'.repeat(9000), visible: true },
			{ row: 7, col: 3, author: '日本', text: 'ü日本'.repeat(3000), visible: false },
		];
		for (const { row, col, ...comment } of added) sheet.setComment(row, col, comment);
		expect(words(reopen(document), index)).toEqual([...before, ...added]);
		sheet.removeComment(65535, 255);
		expect(words(reopen(document), index)).toEqual([...before, added[0], added[2]]);
		for (const { row, col } of sheet.comments) sheet.removeComment(row, col);
		expect(words(reopen(document), index)).toEqual([]);
		sheet.setComment(3, 3, { text: 'Again' });
		expect(reopen(document).sheets[index]!.comments).toHaveLength(1);
	});

	it('creates the drawing tables of a workbook without any', () => {
		const document = load('1904');
		document.sheets[0]!.setComment(2, 2, { text: 'Only' });
		document.addSheet('More').setComment(1, 1, { text: 'Also' });
		expect(reopen(document).sheets.map((sheet) => sheet.comments.length)).toEqual([1, 1]);
	});

	it('sets border, outline, pattern and transparency of the box', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setComment(0, 0, {
			text: 'Look',
			box: {
				shape: 'cloudCallout',
				opacity: 0.5,
				line: { color: { rgb: 'FF0000' }, width: 2.25, dash: 'dash', opacity: 0.25 },
			},
		});
		sheet.setComment(9, 0, {
			text: 'Pattern',
			box: { pattern: 'trellis', fill: { rgb: '0000FF' }, backColor: { index: 13 }, line: { visible: false } },
		});
		const next = reopen(document).sheets[0]!;
		expect(next.comments).toMatchObject([
			{
				shape: 'cloudCallout',
				opacity: 0.5,
				line: { visible: true, color: { rgb: 'FF0000' }, width: 2.25, dash: 'dash', opacity: 0.25 },
			},
			{ pattern: 'trellis', fill: { rgb: '0000FF' }, backColor: { index: 13 }, line: { visible: false } },
		]);
		next.setComment(9, 0, { box: { pattern: null, shape: 'textBox' } });
		expect(next.comments[1]).toMatchObject({ text: 'Pattern', fill: { rgb: '0000FF' } });
		expect(next.comments[1]).not.toHaveProperty('pattern');
		for (const box of [
			{ shape: 'line' },
			{ opacity: 2 },
			{ pattern: 'tartan' as never },
			{ line: { width: -1 } },
			{ line: { dash: 'zigzag' as never } },
			{ line: { start: null } as never },
		])
			expect(() => next.setComment(0, 0, { box })).toThrow('invalid-comment');
	});

	it('fills the box with a gradient or a picture', () => {
		const png = new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-a.png', import.meta.url)));
		const document = createXls();
		const sheet = document.sheets[0]!;
		const gradient = { shape: 'linear' as const, angle: 90, stops: [{ position: 0, rgb: 'FF0000' }, { position: 0.4, rgb: 'FFFFFF' }, { position: 1, rgb: '0000FF' }] };
		sheet.setComment(0, 0, { text: 'Gradient', box: { gradient, line: { width: 2 } } });
		sheet.setComment(9, 0, { text: 'Picture', box: { picture: { data: png } } });
		sheet.setComment(19, 0, { text: 'Tile', box: { picture: { data: png, tile: true }, opacity: 0.5 } });
		// The container keeps freed sectors, so only the workbook stream tells what the file holds.
		const holdsPicture = () => Buffer.from(readCompoundFileStream(document.serialize(), ['Workbook'])!).includes(png);
		expect(holdsPicture()).toBe(true);
		expect(sheet.comments).toMatchObject([
			{ text: 'Gradient', fillType: 'gradient', gradient, line: { width: 2 } },
			{ text: 'Picture', fillType: 'picture' },
			{ text: 'Tile', fillType: 'texture', opacity: 0.5 },
		]);
		reopen(document);
		// The look and the text can change on their own; one colour or a pattern replaces the fill.
		sheet.setComment(0, 0, { text: 'Changed', box: { autoSize: true, shape: 'ellipse' } });
		expect(sheet.comments[0]).toMatchObject({ text: 'Changed', fillType: 'gradient', gradient, shape: 'ellipse' });
		sheet.setComment(0, 0, { box: { fill: { rgb: 'CCFFCC' } } });
		sheet.setComment(9, 0, { box: { pattern: 'trellis', fill: { rgb: '0000FF' } } });
		expect(sheet.comments[0]).toMatchObject({ fill: { rgb: 'CCFFCC' } });
		expect(sheet.comments[0]).not.toHaveProperty('fillType');
		expect(sheet.comments[1]).toMatchObject({ fillType: 'pattern', pattern: 'trellis', fill: { rgb: '0000FF' } });
		sheet.copy('Copy');
		sheet.setComment(19, 0, { box: { picture: null } });
		expect(sheet.comments[2]).not.toHaveProperty('fillType');
		expect(document.sheets[1]!.comments[2]).toMatchObject({ fillType: 'texture' });
		expect(holdsPicture()).toBe(true);
		document.sheets[1]!.removeComment(19, 0);
		// Nothing shows the picture any more, so the file has lost it.
		expect(holdsPicture()).toBe(false);
		reopen(document);
		const before = document.serialize();
		for (const box of [{ gradient, picture: { data: png } }, { gradient, fill: { rgb: '000000' } }, { gradient: { stops: [] } }, { gradient, pattern: 'trellis' as const }])
			expect(() => sheet.setComment(0, 0, { box })).toThrow('invalid-comment');
		expect(document.serialize()).toEqual(before);
	});

	it('sets fonts, size, place and look of the box', () => {
		const document = load();
		const sheet = document.sheets[3]!;
		const fontOf = (index: number, run: number) =>
			document.workbook.fonts[sheet.comments[index]!.richText![run]!.font];
		// An existing comment keeps what is left out.
		const [first] = sheet.comments;
		sheet.setComment(0, 2, {
			richText: [{ text: 'Tilt ', font: { italic: true } }, { text: '日本 ' }, { text: 'red', font: { color: { rgb: 'FF0000' } } }],
			box: { fill: { rgb: 'CCFFCC' }, autoSize: true, vertical: 'center' },
		});
		const changed = sheet.comments[0]!;
		expect(changed).toMatchObject({
			text: 'Tilt 日本 red',
			fill: { rgb: 'CCFFCC' },
			autoSize: true,
			vertical: 'center',
			horizontal: first!.horizontal,
			anchor: first!.anchor,
		});
		expect(changed.richText!.map(({ start }) => start)).toEqual([0, 5, 8]);
		expect(fontOf(0, 0)).toMatchObject({ italic: true });
		expect(fontOf(0, 2)).toMatchObject({ color: { rgb: 'FF0000' } });
		sheet.setComment(0, 2, { box: { width: 200, height: 100 } });
		const sized = sheet.comments[0]!;
		expect(sized).toMatchObject({ richText: changed.richText, text: 'Tilt 日本 red', visible: first!.visible });
		expect(sized.anchor!.from).toEqual(first!.anchor!.from);
		expect(sized.anchor!.to).not.toEqual(first!.anchor!.to);

		sheet.setComment(10, 1, {
			text: 'Placed',
			visible: true,
			box: {
				row: 12,
				col: 5,
				to: { row: 20, col: 9 },
				placement: 'move',
				fill: { index: 43 },
				horizontal: 'right',
				autoSize: false,
			},
		});
		expect(sheet.comments.at(-1)).toMatchObject({
			anchor: {
				from: { row: 12, col: 5, x: 0, y: 0 },
				to: { row: 20, col: 9, x: 0, y: 0 },
				placement: 'move',
			},
			fill: { index: 43 },
			horizontal: 'right',
			vertical: 'top',
			autoSize: false,
		});
		// More runs than one record holds.
		const richText = Array.from({ length: 2500 }, (_, i) => ({ text: 'ab', font: { bold: i % 2 === 0 } }));
		sheet.setComment(11, 1, { richText });
		expect(sheet.comments.at(-1)!.richText).toHaveLength(2500);
		reopen(document);
		for (const { row, col } of sheet.comments) sheet.removeComment(row, col);
		reopen(document);
	});

	it('runs the example of the Excel guide', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		sheet.setComment(1, 1, { text: 'Check this', author: 'Reviewer', visible: false });
		sheet.setComment(1, 1, {
			richText: [{ text: 'Check ', font: { bold: true } }, { text: 'this' }],
			box: { width: 160, height: 60, fill: { rgb: 'FFF2CC' }, horizontal: 'center' },
		});
		expect(sheet.comments.at(-1)).toMatchObject({ text: 'Check this', author: 'Reviewer' });
		sheet.removeComment(1, 1);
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
		for (const comment of [
			{},
			{ text: 'x', richText: [{ text: 'x' }] },
			{ text: 'x', box: { width: 0 } },
			{ text: 'x', box: { fill: { theme: 1 } } },
			{ text: 'x', box: { horizontal: 'middle' as never } },
			{ text: 'x', box: { row: 70000 } },
		])
			expect(() => sheet.setComment(9, 9, comment)).toThrow();
		expect(document.serialize()).toEqual(before);
	});
});
