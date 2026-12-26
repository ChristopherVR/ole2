import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, buildCompoundFileParts, listCompoundFile, readCompoundFileStream, type CompoundFilePartsNode, type CompoundFileStreamSource,
} from '../src/index.js';
import { auditCfb, type AuditedFile } from './helpers/cfb-audit.js';

const MIB = 0x100000, GIB = 0x40000000, LOCK = 0x7ffff000;
const join = (parts: Iterable<Uint8Array>) => new Uint8Array(Buffer.concat([...parts]));
/** Split into parts of rising, uneven lengths. */
function* split(bytes: Uint8Array) {
	for (let at = 0, length = 1; at < bytes.length; at += length, length = length * 3 + 1) yield bytes.subarray(at, at + length);
}
const source = (bytes: Uint8Array): CompoundFileStreamSource => ({ size: bytes.length, parts: () => split(bytes) });
const pattern = (length: number, seed: number) => Uint8Array.from({ length }, (_, i) => (i * 31 + seed) & 0xff);

describe('compound files in parts', () => {
	const contents = [['Mini', pattern(700, 1)], ['Regular', pattern(150_000, 2)], ['Edge', pattern(4096, 3)], ['Empty', new Uint8Array()]] as const;
	const nodes = contents.map(([name, data]) => ({ path: ['Box', name], data, stateBits: 5 }));
	it.each([[3, undefined], [4, undefined], [3, 0], [4, 0]] as const)('equal buildCompoundFile, version %i, cutoff %s', async (majorVersion, miniStreamCutoff) => {
		const options = { majorVersion, miniStreamCutoff }, whole = buildCompoundFile(nodes, options);
		const inParts: CompoundFilePartsNode[] = nodes.map((node) => ({ ...node, data: source(node.data) }));
		for (const list of [nodes, inParts]) {
			const file = buildCompoundFileParts(list, options);
			expect(file.size).toBe(whole.length);
			expect(join(file.parts())).toEqual(whole);
			expect(join(file.parts())).toEqual(whole); // can be written again
		}
		const later: CompoundFilePartsNode[] = nodes.map((node) => ({ ...node, data: { size: node.data.length, parts: async function* () { yield* split(node.data); } } }));
		const parts: Uint8Array[] = [];
		for await (const part of buildCompoundFileParts(later, options).partsAsync()) parts.push(part);
		expect(join(parts)).toEqual(whole);
		expect(() => join(buildCompoundFileParts(later, options).parts())).toThrow('partsAsync');
	});
	it('accepts the stream of a Blob', async () => {
		const blob = new Blob([pattern(200_000, 4)]), parts: Uint8Array[] = [];
		const nodes = [{ path: ['Blob'], data: { size: blob.size, parts: () => blob.stream() } }];
		for await (const part of buildCompoundFileParts(nodes).partsAsync()) parts.push(part);
		expect(readCompoundFileStream(join(parts), ['Blob'])).toEqual(pattern(200_000, 4));
		// Some browsers cannot iterate a ReadableStream.
		const plain: Uint8Array[] = [], reader = () => { const stream = blob.stream(); return { getReader: () => stream.getReader() }; };
		for await (const part of buildCompoundFileParts([{ path: ['Blob'], data: { size: blob.size, parts: reader } }]).partsAsync()) plain.push(part);
		expect(join(plain)).toEqual(join(parts));
	});
	it.each([[9999], [10_001]])('refuse a source of 10000 bytes that produces %i', (length) => {
		const file = buildCompoundFileParts([{ path: ['A'], data: { size: 10_000, parts: () => split(pattern(length, 1)) } }]);
		expect(() => join(file.parts())).toThrow('does not produce the 10000 bytes');
	});
	it('check sizes and limits before any content is read', () => {
		const virtual = (size: number): CompoundFilePartsNode[] => [{ path: ['A'], data: { size, parts: () => { throw new Error('read'); } } }];
		for (const size of [-1, 1.5, NaN]) expect(() => buildCompoundFileParts(virtual(size))).toThrow('size in whole bytes');
		expect(() => buildCompoundFileParts(virtual(2 * GIB))).toThrow('above 2 GiB');
		expect(() => buildCompoundFileParts(virtual(16384 * GIB), { majorVersion: 4 })).toThrow('above 16 TiB');
		expect(buildCompoundFileParts(virtual(5000 * GIB), { majorVersion: 4 }).size).toBeGreaterThan(5000 * GIB);
		expect(() => buildCompoundFile([{ path: ['A'], data: new Uint8Array(1) }], { majorVersion: 5 as never })).toThrow('major version');
	});
});

/** A stream made of one shared megabyte, so that gigabytes take no memory. */
const FILL = new Uint8Array(MIB).fill(0xa5);
const virtual = (size: number): CompoundFileStreamSource => ({
	size,
	*parts() { for (let at = 0; at < size; at += MIB) yield at + MIB <= size ? FILL : FILL.subarray(0, size - at); },
});
/** Keeps the parts of a file by position; the virtual streams share one buffer, so this takes little memory. */
function sparse(parts: Iterable<Uint8Array>): AuditedFile {
	const starts: number[] = [], held: Uint8Array[] = [];
	let length = 0;
	for (const part of parts) { starts.push(length); held.push(part); length += part.length; }
	let last = 0;
	const u8 = (at: number) => {
		if (!(starts[last]! <= at && at < starts[last]! + held[last]!.length)) {
			let low = 0, high = starts.length - 1;
			while (low < high) { const middle = (low + high + 1) >> 1; if (starts[middle]! <= at) low = middle; else high = middle - 1; }
			last = low;
		}
		return held[last]![at - starts[last]!]!;
	};
	return { length, u8, u32: (at) => (u8(at) | (u8(at + 1) << 8) | (u8(at + 2) << 16) | (u8(at + 3) << 24)) >>> 0 };
}

describe('version 4 files past 2 GiB', () => {
	const small = { path: ['Small'], data: pattern(100, 9) }, after = { path: ['Z after'], data: pattern(9000, 10) };
	it('skip the range lock sector in the middle of a stream', () => {
		const file = buildCompoundFileParts([{ path: ['Big'], data: virtual(4.5 * GIB + 123) }, small, after], { majorVersion: 4 }), written = sparse(file.parts());
		expect(written.length).toBe(file.size);
		expect(auditCfb(written)).toMatchObject({ streams: 3, fatSectors: 1154, difatSectors: 2 });
		for (let at = LOCK; at < LOCK + 4096; at += 4) if (written.u32(at)) throw new Error('range lock sector holds data');
		expect([written.u8(LOCK - 1), written.u8(LOCK + 4096)]).toEqual([0xa5, 0xa5]);
		// The directory holds the size as 64 bits; the last sector of the stream is padded.
		const directory = (written.u32(0x30) + 1) * 4096;
		const sizes = [1, 2, 3].map((slot) => written.u32(directory + slot * 128 + 120) + written.u32(directory + slot * 128 + 124) * 2 ** 32);
		expect(sizes.sort((a, b) => a - b)).toEqual([100, 9000, 4.5 * GIB + 123]);
	});
	it.each([-3, -2, -1, 0, 1, 2])('place tables around the range lock sector, %i sectors off', (offset) => {
		// Sectors before the lock: the stream, one of the root, directory and mini FAT each, then the FAT and DIFAT.
		const probe = (sectors: number) => buildCompoundFileParts([{ path: ['Big'], data: virtual(sectors * 4096) }, small], { majorVersion: 4 });
		const fixed = probe(500_000).size / 4096 - 1 - 500_000, largest = LOCK / 4096 - 1 - fixed;
		for (const sectors of [largest + offset, largest + fixed + offset]) {
			const file = probe(sectors), written = sparse(file.parts());
			expect(written.length).toBe(file.size);
			auditCfb(written);
			expect(file.size / 4096 - 1 - sectors).toBeGreaterThanOrEqual(fixed);
		}
	});
	it('are audited the same way as a file in memory', () => {
		const file = buildCompoundFileParts([after, small], { majorVersion: 4 });
		const bytes = join(file.parts());
		expect(auditCfb(sparse(file.parts()))).toEqual(auditCfb(bytes));
		expect(listCompoundFile(bytes, { strict: true }).nodes.length).toBe(2);
	});
});
