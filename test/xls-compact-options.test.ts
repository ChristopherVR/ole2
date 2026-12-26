import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument } from '../src/index.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}`, import.meta.url)));
const text = (bytes: Uint8Array): string => Buffer.from(bytes).toString('latin1');
/** The workbook stream with a record put before the first record of type `before`. */
function withRecord(document: XlsDocument, op: number, data: readonly number[], before = 0x003d): Uint8Array {
	const input = document.serialize();
	const old = readCompoundFileStream(input, ['Workbook'])!;
	let at = 0;
	const view = new DataView(old.buffer, old.byteOffset, old.byteLength);
	while (view.getUint16(at, true) !== before) at += 4 + view.getUint16(at + 2, true);
	const size = data.length + 4;
	const next = new Uint8Array([...old.subarray(0, at), op & 255, op >> 8, data.length & 255, data.length >> 8, ...data, ...old.subarray(at)]);
	const out = new DataView(next.buffer);
	for (let i = 0; i < next.length; i += 4 + out.getUint16(i + 2, true))
		if (out.getUint16(i, true) === 0x0085) out.setUint32(i + 4, out.getUint32(i + 4, true) + size, true);
	const nodes = listCompoundFile(input);
	return buildCompoundFile(nodes.nodes.map((node) => (node.path[0] === 'Workbook' ? { ...node, data: next } : node)), nodes.options);
}

describe('XLS compact options', () => {
	it('removes the change history of a shared workbook on request', () => {
		const document = createXls();
		document.sheets[0]!.setCells([{ row: 0, col: 0, value: 'kept' }]);
		const { nodes, options } = listCompoundFile(document.serialize());
		const shared = buildCompoundFile([...nodes, { path: ['User Names'], data: new Uint8Array(536) }, { path: ['Revision Log'], data: new TextEncoder().encode('Old secret') }], options);
		const next = parseXls(shared);
		next.compact();
		expect(text(next.serialize())).toContain('Old secret');
		next.compact({ changeHistory: true });
		expect(text(next.serialize())).not.toContain('Old secret');
		expect(listCompoundFile(next.serialize()).nodes.map(({ path }) => path[0])).not.toContain('User Names');
		expect(parseXls(next.serialize()).sheets[0]!.cell(0, 0).value).toBe('kept');
	});

	it('removes the values kept for links on request', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		document.setExternalCells('C:\\Data\\Prices.xls', 'List', [{ row: 0, col: 0, value: 'Old secret' }, { row: 4, col: 1, value: 7 }]);
		sheet.setFormula(0, 0, "'C:\\Data\\[Prices.xls]List'!A1", 'Old secret');
		document.compact({ externalValues: true });
		const next = parseXls(document.serialize());
		checkXlsPointers(document.serialize());
		expect(next.workbook.externalBooks).toEqual([{ path: 'C:\\Data\\Prices.xls', sheets: [{ name: 'List' }] }]);
		expect(next.sheets[0]!.cell(0, 0)).toMatchObject({ value: 'Old secret' });
	});

	/** The bytes after the name of who saved the file last. */
	const afterName = (stream: Uint8Array, change?: string): Uint8Array => {
		const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
		let at = 0;
		while (view.getUint16(at, true) !== 0x5c) at += 4 + view.getUint16(at + 2, true);
		const biff8 = view.getUint16(4, true) === 0x600 && view.getUint16(0, true) === 0x809;
		const data = stream.subarray(at + 4, at + 4 + view.getUint16(at + 2, true));
		const rest = data.subarray(biff8 ? 3 + view.getUint16(at + 4, true) * (data[2]! & 1 ? 2 : 1) : 1 + data[0]!);
		if (change) rest.set(new TextEncoder().encode(change));
		return rest;
	};
	const blank = (bytes: Uint8Array): boolean => bytes.length > 0 && bytes.every((byte) => byte === 0x20);

	it.each(['Workbook', 'Book'])('clears what is left of an earlier user name in the stream %s', (name) => {
		const file = name === 'Book' ? load('workbook-biff5.xls') : createXls().serialize();
		const { nodes, options } = listCompoundFile(file);
		const stream = nodes.find(({ path }) => path[0] === name)!.data!.slice();
		afterName(stream, 'earlier user');
		const document = parseXls(buildCompoundFile(nodes.map((node) => (node.path[0] === name ? { ...node, data: stream } : node)), options));
		const before = structuredClone(document.workbook);
		document.compact();
		expect(blank(afterName(readCompoundFileStream(document.serialize(), [name])!))).toBe(true);
		expect(text(document.serialize())).not.toContain('earlier user');
		expect(parseXls(document.serialize()).workbook).toEqual(before);
	});

	it('clears it in a file of Excel 4.0 without a container', () => {
		const file = load('workbook-biff4-poi.xls');
		const original = file.slice();
		afterName(file, 'earlier user');
		const document = parseXls(file);
		document.compact();
		expect(document.serialize()).toEqual(original);
		expect(document.workbook).toEqual(parseXls(original).workbook);
	});

	it('removes the values kept for links from an Excel 5.0/95 workbook', () => {
		const file = load('workbook-biff5.xls');
		const document = parseXls(file);
		const before = structuredClone(document.workbook);
		expect(before.externalBooks).toEqual([{ path: 'ole2-remote.xls', sheets: [{ name: 'Remote sheet', cells: [{ row: 1, col: 1, value: 7 }] }] }]);
		document.compact({ externalValues: true });
		const bytes = document.serialize();
		const next = parseXls(bytes);
		expect(next.workbook).toEqual({ ...before, externalBooks: [{ path: 'ole2-remote.xls', sheets: [{ name: 'Remote sheet' }] }] });
		expect(document.workbook).toEqual(next.workbook);
		// Every position in the stream still leads to the same kind of record.
		const targets = (stream: Uint8Array): (number | undefined)[] => {
			const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
			const records = new Map<number, number>();
			for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true)) records.set(at, view.getUint16(at, true));
			return [...records].flatMap(([at, op]) => {
				if (op === 0x85) return [records.get(view.getUint32(at + 4, true))];
				return op === 0x20b ? Array.from({ length: (view.getUint16(at + 2, true) - 8) / 4 }, (_, i) => records.get(view.getUint32(at + 12 + i * 4, true))) : [];
			});
		};
		const old = targets(readCompoundFileStream(file, ['Book'])!);
		expect(old).toContain(0xd7);
		expect(targets(readCompoundFileStream(bytes, ['Book'])!)).toEqual(old);
		expect(next.upgradeToBiff8()).toEqual(parseXls(file).upgradeToBiff8());
		expect(() => parseXls(load('workbook-biff4-poi.xls')).compact({ externalValues: true })).toThrow('biff4-read-only');
	});
});

describe('XLS records of unknown types', () => {
	it('moves them when they cannot hold an offset', () => {
		const document = createXls({ sheets: ['One', 'Two'] });
		const next = parseXls(withRecord(document, 0x1fee, [1, 0, 2, 0xff, 0xff]));
		next.sheets[0]!.setCells([{ row: 0, col: 0, value: 'text' }, { row: 1, col: 0, value: 'more' }]);
		const bytes = next.serialize();
		checkXlsPointers(bytes);
		expect(text(readCompoundFileStream(bytes, ['Workbook'])!)).toContain(text(Uint8Array.of(0xee, 0x1f, 5, 0, 1, 0, 2, 0xff, 0xff)));
		// It could still hold the number of a sheet or string.
		expect(() => next.removeSheet(1)).toThrow('unsupported-pointer-record');
		next.sheets[0]!.cell(1, 0).value = null;
		expect(() => next.compact()).toThrow('unsupported-pointer-record');
	});

	it('refuses to move them when they might', () => {
		const document = createXls();
		const stream = readCompoundFileStream(document.serialize(), ['Workbook'])!;
		// A place inside the stream, unaligned; and the distance back to the first record.
		for (const data of [[9, stream.length >> 1 & 255, stream.length >> 9, 0, 0], [20, 0, 0, 0]]) {
			const next = parseXls(withRecord(document, 0x1fee, data));
			expect(() => next.sheets[0]!.setCells([{ row: 0, col: 0, value: 'text' }])).toThrow('unsupported-pointer-record');
		}
	});

	it('moves, copies and removes sheets with those that Excel ignores or keeps as they are', () => {
		const stream = readCompoundFileStream(createXls({ sheets: ['One', 'Two'] }).serialize(), ['Workbook'])!;
		// The value could be a place in the stream, but Excel does not look at it.
		const data = [stream.length >> 1 & 255, stream.length >> 9, 0, 0, 1, 0];
		for (const type of [0x0034, 0x0094, 0x007f, 0x00c2, 0x08c8, 0x0fee]) {
			const document = createXls({ sheets: ['One', 'Two'] });
			document.sheets[0]!.setCell(0, 0, 'gone');
			const next = parseXls(withRecord(document, type, data));
			next.sheets[0]!.setCells([{ row: 0, col: 0, value: 'text' }]);
			next.copySheet(0);
			next.moveSheet(0, 2);
			next.removeSheet(0);
			next.compact();
			const bytes = next.serialize();
			checkXlsPointers(bytes);
			expect(parseXls(bytes).sheets.map(({ name }) => name)).toHaveLength(2);
			expect(text(readCompoundFileStream(bytes, ['Workbook'])!)).toContain(text(Uint8Array.of(type & 255, type >> 8, data.length, 0, ...data)));
		}
		// Types of versions before Excel 97 can make Excel refuse the file.
		const old = parseXls(withRecord(createXls({ sheets: ['One', 'Two'] }), 0x0009, data));
		expect(() => old.removeSheet(1)).toThrow('unsupported-pointer-record');
	});
});
