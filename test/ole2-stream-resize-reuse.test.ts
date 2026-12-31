import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { listCompoundFile } from '../src/ole2-tree-write.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { resizeCompoundFileStream } from '../src/ole2-stream-resize.js';
import { VsdDocument } from '../src/vsd-document.js';
import { XlsDocument } from '../src/xls-document.js';
import { nestedCfb } from './fixtures/nested-cfb.js';
import { v4Cfb } from './fixtures/v4-cfb.js';

const data = (size: number, seed = 7) => Uint8Array.from({ length: size }, (_, i) => (i * 23 + seed) & 255);
const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));

/** Comparing large arrays with `toEqual` is slow. */
const isSame = (a: Uint8Array | undefined, b: Uint8Array): boolean => !!a && Buffer.compare(a, b) === 0;

function reused(input: Uint8Array, path: string[], replacement: Uint8Array, clearReleased = false): Uint8Array {
	const before = input.slice();
	const result = resizeCompoundFileStream(input, path, replacement, { reuseReleased: true, clearReleased });
	expect(isSame(input, before)).toBe(true);
	if (!result.ok) throw new Error(result.reason);
	return result.bytes;
}

describe('resizing a stream in the places it had', () => {
	const others = [
		{ path: ['Target'], bytes: data(65, 3) },
		{ path: ['Pool', 'Unknown'], bytes: data(129, 5) },
		{ path: ['Opaque'], bytes: data(5500, 9) },
	];
	const path = ['Pool', 'Target'];

	it.each([['3', nestedCfb], ['4', v4Cfb]] as const)('keeps every stream and stays small over 300 random sizes in version %s', (_, build) => {
		let seed = 99;
		const random = () => (seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) / 2 ** 32;
		let file = build([{ path, bytes: data(127) }, ...others]);
		const start = file.length;
		for (let i = 0; i < 300; i++) {
			const size = Math.floor(random() * [200, 4300, 30000][i % 3]!);
			const content = data(size, i & 255);
			file = reused(file, path, content, i % 2 === 1);
			expect(isSame(readCompoundFileStream(file, path), content)).toBe(true);
			for (const other of others) expect(isSame(readCompoundFileStream(file, other.path), other.bytes)).toBe(true);
		}
		expect(listCompoundFile(file, { strict: true }).warnings).toEqual([]);
		// The largest content, room for it beside the smaller ones, and the tables.
		expect(file.length).toBeLessThan(start + 30000 + 40000);
	});

	it('leaves nothing of the old content behind a shorter one that is cleared', () => {
		const secret = new Uint8Array(9000).fill(0xe7);
		for (const size of [10, 4100, 6000]) {
			const file = reused(nestedCfb([{ path, bytes: secret }, ...others]), path, new Uint8Array(size).fill(1), true);
			expect(Buffer.from(file).includes(Buffer.alloc(8, 0xe7))).toBe(false);
		}
	});

	it('does not grow by a copy for each edit of a drawing or a workbook', () => {
		const drawing = new VsdDocument(fixture('vsd/native-hierarchy.vsd'));
		const before = drawing.serialize().length;
		const page = drawing.pages.find((p) => p.shapes.some((s) => s.transform && !s.endpoints))!;
		const { id } = page.shapes.find((s) => s.transform && !s.endpoints)!;
		for (let i = 1; i <= 25; i++) {
			const { transform } = page.shape(id);
			page.shape(id).transform = { ...transform!, pinX: transform!.pinX + 0.013 };
		}
		expect(drawing.serialize().length).toBeLessThan(before + 4096);

		const book = new XlsDocument(fixture('xls/workbook-1904.xls'));
		const size = book.serialize().length;
		for (let i = 0; i < 25; i++) book.sheets[0]!.setCell(200 + i, 1, `text ${i}`);
		expect(book.serialize().length).toBeLessThan(size + 4096);
		expect(new XlsDocument(book.serialize()).sheets[0]!.cell(224, 1).value).toBe('text 24');
	});
});
