import { describe, expect, it } from 'vitest';
import { MAX_DIRECTORY_DEPTH } from '../src/ole2-directory.js';
import { parseOle2 } from '../src/ole2-parser-read.js';
import { Ole2ParseError } from '../src/ole2-parser-types.js';

const FREE = 0xffffffff;
const END = 0xfffffffe;
const FAT_SECTOR = 0xfffffffd;

/** A v3 compound file whose `n` storages nest in one chain below the root. */
function deepCfb(n: number): Uint8Array {
	// Header, then FAT sectors, then directory sectors (four 128-byte entries each).
	const dirSectors = Math.ceil((n + 1) / 4);
	let fatSectors = 1;
	while (fatSectors * 128 < dirSectors + fatSectors) fatSectors++;
	const sectors = fatSectors + dirSectors;
	const bytes = new Uint8Array(512 * (1 + sectors));
	const view = new DataView(bytes.buffer);
	bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
	view.setUint16(0x18, 0x3e, true);
	view.setUint16(0x1a, 3, true);
	view.setUint16(0x1c, 0xfffe, true);
	view.setUint16(0x1e, 9, true);
	view.setUint16(0x20, 6, true);
	view.setUint32(0x2c, fatSectors, true);
	view.setUint32(0x30, fatSectors, true);
	view.setUint32(0x38, 4096, true);
	view.setUint32(0x3c, END, true);
	view.setUint32(0x44, END, true);
	for (let i = 0; i < 109; i++) view.setUint32(0x4c + i * 4, i < fatSectors ? i : FREE, true);
	const fatAt = (sector: number) => 512 * (1 + sector);
	for (let s = 0; s < sectors; s++) {
		const next = s < fatSectors ? FAT_SECTOR : s === sectors - 1 ? END : s + 1;
		view.setUint32(fatAt(Math.floor(s / 128)) + (s % 128) * 4, next, true);
	}
	for (let fat = 0; fat < fatSectors; fat++) {
		for (let k = 0; k < 128; k++) {
			if (fat * 128 + k >= sectors) view.setUint32(fatAt(fat) + k * 4, FREE, true);
		}
	}
	const dir = fatAt(fatSectors);
	const setName = (index: number, name: string) => {
		for (let k = 0; k < name.length; k++) {
			view.setUint16(dir + index * 128 + k * 2, name.charCodeAt(k), true);
		}
		view.setUint16(dir + index * 128 + 64, (name.length + 1) * 2, true);
	};
	for (let i = 0; i < dirSectors * 4; i++) {
		const at = dir + i * 128;
		view.setUint32(at + 68, FREE, true);
		view.setUint32(at + 72, FREE, true);
		view.setUint32(at + 76, FREE, true);
	}
	setName(0, 'Root Entry');
	bytes[dir + 66] = 5;
	bytes[dir + 67] = 1;
	view.setUint32(dir + 76, n > 0 ? 1 : FREE, true);
	view.setUint32(dir + 116, END, true);
	for (let i = 1; i <= n; i++) {
		const at = dir + i * 128;
		setName(i, `s${i}`);
		bytes[at + 66] = 1;
		bytes[at + 67] = 1;
		view.setUint32(at + 76, i < n ? i + 1 : FREE, true);
	}
	return bytes;
}

describe('CFB directory depth (quadratic path memory)', () => {
	it('rejects a 16,000-level storage chain from a 2 MB file', () => {
		// Unfixed, every entry copies its parent path: ~650 MB and growing as n squared.
		expect(() => parseOle2(deepCfb(16_000))).toThrow(Ole2ParseError);
	});

	it('still reads a deeply but plausibly nested tree', () => {
		const file = parseOle2(deepCfb(100));
		expect(file.entries).toHaveLength(101);
		expect(file.entries.at(-1)?.path).toHaveLength(100);
	});

	it('accepts exactly the maximum depth and rejects one level more', () => {
		expect(parseOle2(deepCfb(MAX_DIRECTORY_DEPTH)).entries).toHaveLength(MAX_DIRECTORY_DEPTH + 1);
		expect(() => parseOle2(deepCfb(MAX_DIRECTORY_DEPTH + 1))).toThrow(Ole2ParseError);
	});
});
