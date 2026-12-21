import { describe, expect, it } from 'vitest';
import { parseOle2 } from '../src/ole2-parser-read.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { resizeCompoundFileStream } from '../src/ole2-stream-resize.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { CfbDocument } from '../src/ole2-document.js';
import { auditCfb } from './helpers/cfb-audit.js';

const MiB = 1024 * 1024;
const payload = (size: number, seed = 3) => {
	const out = new Uint8Array(size);
	for (let i = 0; i < size; i++) out[i] = (i * 17 + (i >> 9) + seed) & 255;
	return out;
};
// Buffer comparison keeps multi-megabyte assertions fast.
const same = (a: Uint8Array | undefined, b: Uint8Array) => a !== undefined && Buffer.compare(a, b) === 0;
const nodes = (large: number) => [
	{ path: ['Pool', 'Large'], data: payload(large) },
	{ path: ['Pool', 'Tiny'], data: payload(100, 5) },
	{ path: ['Other'], data: payload(9000, 7) },
	{ path: ['Tiny'], data: payload(77, 9) },
];
function resized(input: Uint8Array, path: string[], bytes: Uint8Array) {
	const result = resizeCompoundFileStream(input, path, bytes);
	if (!result.ok) throw new Error(result.reason);
	expect(same(readCompoundFileStream(result.bytes, path), bytes)).toBe(true);
	expect(() => listCompoundFile(result.bytes, { strict: true })).not.toThrow();
	return result.bytes;
}

describe('stream resizing past the header FAT capacity', () => {
	it('creates, extends and keeps using external v3 DIFAT sectors', () => {
		let file = buildCompoundFile(nodes(5000));
		expect(auditCfb(file).difatSectors).toBe(0);
		const original = file;
		file = resized(file, ['Pool', 'Large'], payload(7 * MiB, 1));
		expect(auditCfb(file)).toMatchObject({ difatSectors: 1, streams: 4 });
		// 127 further FAT sectors fill the first DIFAT sector; more need a second.
		file = resized(file, ['Pool', 'Large'], payload(9 * MiB, 2));
		expect(auditCfb(file).difatSectors).toBe(2);
		file = resized(file, ['Pool', 'Tiny'], payload(3000, 4));
		file = resized(file, ['Tiny'], payload(12000, 6));
		file = resized(file, ['Pool', 'Large'], payload(80, 8));
		file = resized(file, ['Tiny'], new Uint8Array());
		expect(auditCfb(file).difatSectors).toBe(2);
		expect(same(readCompoundFileStream(file, ['Other']), payload(9000, 7))).toBe(true);
		expect(same(readCompoundFileStream(file, ['Pool', 'Tiny']), payload(3000, 4))).toBe(true);
		// Old payload sectors are released, never erased or moved.
		expect(same(file.subarray(512, 512 + 5000), original.subarray(512, 512 + 5000))).toBe(true);
	});

	it('edits a v4 container whose FAT is already listed by DIFAT sectors', () => {
		// 113 FAT sectors, mostly free entries: legal, and small enough to test.
		const plain = buildCompoundFile(nodes(5000), { majorVersion: 4 }), S = 4096;
		const before = new DataView(plain.buffer), sectors = plain.length / S - 1, extraFats = 112;
		const file = new Uint8Array(plain.length + (extraFats + 1) * S), view = new DataView(file.buffer);
		file.set(plain);
		file.fill(0xff, plain.length);
		const difat = sectors + extraFats, fat = (before.getUint32(0x4c, true) + 1) * S;
		for (let i = 0; i < extraFats; i++) {
			const slot = i + 1;
			view.setUint32(slot < 109 ? 0x4c + slot * 4 : (difat + 1) * S + (slot - 109) * 4, sectors + i, true);
			view.setUint32(fat + (sectors + i) * 4, 0xfffffffd, true);
		}
		view.setUint32(fat + difat * 4, 0xfffffffc, true);
		view.setUint32((difat + 2) * S - 4, 0xfffffffe, true);
		view.setUint32(0x2c, extraFats + 1, true); view.setUint32(0x44, difat, true); view.setUint32(0x48, 1, true);
		expect(auditCfb(file)).toMatchObject({ fatSectors: 113, difatSectors: 1 });
		// Growing by 5 MiB makes later FAT sectors, some listed only externally, hold links.
		let output = resized(file, ['Pool', 'Large'], payload(5 * MiB, 1));
		output = resized(output, ['Tiny'], payload(5000, 2));
		output = resized(output, ['Pool', 'Tiny'], payload(200, 2));
		expect(auditCfb(output)).toMatchObject({ fatSectors: 113, difatSectors: 1 });
		expect(same(parseOle2(output).getStreamByPath(['Other']), payload(9000, 7))).toBe(true);
	});

	it('grows a document model stream past the header capacity', () => {
		const document = new CfbDocument(buildCompoundFile(nodes(100)));
		document.stream(['Tiny']).bytes = payload(8 * MiB);
		expect(same(document.stream(['Tiny']).bytes, payload(8 * MiB))).toBe(true);
		expect(auditCfb(document.serialize()).difatSectors).toBe(1);
	});

	it.each([
		['a DIFAT sector not marked in the FAT', (v: DataView, difat: number, mark: number) => v.setUint32(mark, 0xffffffff, true)],
		['a FAT sector listed twice', (v: DataView, difat: number) => v.setUint32(difat, v.getUint32(0x4c, true), true)],
		['a cyclic DIFAT chain', (v: DataView, difat: number) => { v.setUint32(difat + 508, v.getUint32(0x44, true), true); v.setUint32(0x48, 2, true); }],
	] as const)('refuses %s', (_, mutate) => {
		const input = buildCompoundFile(nodes(7 * MiB)), view = new DataView(input.buffer), id = view.getUint32(0x44, true);
		const fat = view.getUint32(0x4c + Math.floor(id / 128) * 4, true);
		// The DIFAT sector is last, so its FAT mark sits in an externally listed FAT sector.
		const owner = Math.floor(id / 128) < 109 ? fat : view.getUint32((id + 1) * 512 + (Math.floor(id / 128) - 109) * 4, true);
		mutate(view, (id + 1) * 512, (owner + 1) * 512 + (id % 128) * 4);
		const old = input.slice(), result = resizeCompoundFileStream(input, ['Tiny'], payload(500));
		expect(result.ok).toBe(false);
		expect(result.bytes).toBe(input);
		expect(same(input, old)).toBe(true);
	});
});

describe.each([3, 4] as const)('v%i mini-stream resizing', (majorVersion) => {
	it('resizes in the mini stream, moves in and out of it, and stays canonical', () => {
		let file = buildCompoundFile(nodes(5000), { majorVersion });
		let seed = 0;
		for (const size of [1, 63, 64, 65, 4095, 4096, 4097, 100, 0, 1, 20000, 4095]) {
			for (const path of [['Tiny'], ['Pool', 'Large']]) file = resized(file, path, payload(size, ++seed));
			auditCfb(file);
			expect(readCompoundFileStream(file, ['Pool', 'Tiny'])).toEqual(payload(100, 5));
			expect(readCompoundFileStream(file, ['Other'])).toEqual(payload(9000, 7));
		}
	});
	it('creates the mini stream when none exists and grows the mini FAT', () => {
		let file = buildCompoundFile([{ path: ['A'], data: payload(5000) }, { path: ['B'], data: new Uint8Array() }], { majorVersion });
		for (let i = 0; i < 40; i++) file = resized(file, [i % 2 ? 'A' : 'B'], payload(4000 - i, i));
		auditCfb(file);
		expect(new DataView(file.buffer).getUint32(0x40, true)).toBeGreaterThan(1);
	});
	it('retains old physical bytes, header padding and slack', () => {
		const input = buildCompoundFile(nodes(5000), { majorVersion }), sector = majorVersion === 4 ? 4096 : 512;
		if (majorVersion === 4) input.fill(0x79, 512, 4096);
		const output = resized(input, ['Tiny'], payload(900));
		const view = new DataView(input.buffer), tables = new Set([view.getUint32(0x4c, true), ...parseOle2(input).entries.map((entry) => view.getUint32(0x30, true) + Math.floor((entry.id * 128) / sector))]);
		expect(output.subarray(0x4c, sector)).toEqual(input.subarray(0x4c, sector));
		for (let id = 0; id < input.length / sector - 1; id++) if (!tables.has(id))
			expect(output.subarray((id + 1) * sector, (id + 2) * sector)).toEqual(input.subarray((id + 1) * sector, (id + 2) * sector));
	});
});

describe('stream size high DWORD', () => {
	const listEntry = (bytes: Uint8Array, path: string[]) => parseOle2(bytes).findEntry(path)!;
	const sizeField = (bytes: Uint8Array, path: string[], sector: number) => {
		const entry = listEntry(bytes, path);
		return (new DataView(bytes.buffer).getUint32(0x30, true) + 1) * sector + entry.id * 128 + 120;
	};
	it('ignores uninitialized v3 high bits when editing, and clears those of the edited stream', () => {
		const input = buildCompoundFile(nodes(5000)), view = new DataView(input.buffer);
		const tiny = sizeField(input, ['Tiny'], 512), other = sizeField(input, ['Other'], 512);
		view.setUint32(tiny + 4, 0xdeadbeef, true); view.setUint32(other + 4, 0xcafe, true);
		const output = new DataView(resized(input, ['Tiny'], payload(6000)).buffer);
		expect([output.getUint32(tiny + 4, true), output.getUint32(other + 4, true)]).toEqual([0, 0xcafe]);
		const document = new CfbDocument(input);
		document.createStream(['New'], payload(10));
		expect(document.stream(['Other']).bytes).toEqual(payload(9000, 7));
	});
	it('refuses v4 sizes beyond the file instead of truncating them', () => {
		const input = buildCompoundFile(nodes(5000), { majorVersion: 4 });
		new DataView(input.buffer).setUint32(sizeField(input, ['Other'], 4096) + 4, 1, true);
		expect(readCompoundFileStream(input, ['Other'])).toBeUndefined();
		expect(resizeCompoundFileStream(input, ['Tiny'], payload(500))).toEqual({ ok: false, bytes: input, reason: 'unsafe-edit' });
		expect(() => parseOle2(input)).toThrow('Stream size exceeds supported file bounds');
	});
});
