/** Content that only public drawings of Visio 2 to 5 had, none of which has a licence that lets it
 * stand here. The records below have the form of those files, and content of their own. */
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseVsd, upgradeVsd } from '../src/index.js';
import { vsdBlockData } from '../src/vsd-edit.js';
import { readVsdChunks } from '../src/vsd-chunks.js';
import { readVsdDrawing, type VsdBlock } from '../src/vsd-reader.js';
import { widenVsd5Record } from '../src/vsd-legacy-v5.js';
import { appendBytes, chunk5, editLegacyBlocks, head5, join, pack5, replaceShape5, setPointer5, viewOf, words, type Record5 } from './helpers/vsd-legacy.js';

const open = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/vsd-legacy/${name}.vsd`, import.meta.url)));
const TYPES5 = open('v5_Connection_Types');
const PLAN5 = open('Visio5PlanWithDimensions');
const ascii = (text: string): Uint8Array => Uint8Array.from(text, (char) => char.charCodeAt(0));
const shorts = (...values: readonly number[]): Uint8Array => new Uint8Array(new Uint16Array(values).buffer);
const lengths = (...values: readonly number[]): Uint8Array => join(...values.map((value) => {
	const bytes = new Uint8Array(9);
	bytes[0] = 0x40;
	viewOf(bytes).setFloat64(1, value, true);
	return bytes;
}));
const block5 = (cell: number, formula: Uint8Array): Uint8Array => join(shorts(formula.length + 5), Uint8Array.of(2, cell), formula, Uint8Array.of(0xfe));
const text5 = (cell: number, text: string): Uint8Array => block5(cell, join(Uint8Array.of(0x60, text.length), ascii(`${text}\0`)));
/** Pin, size, local pin and angle. */
const transform = { type: 0x9b, data: join(lengths(3, 3, 2, 1, 1, 0.5), Uint8Array.of(0x50), new Uint8Array(14)) };
const box5 = (properties: readonly Record5[], ...more: readonly Uint8Array[]): Uint8Array =>
	join(chunk5(0x48, 15, 1, head5()), chunk5(0x68, 0, 2, pack5([transform, ...properties])), ...more);
const topBlocks = (file: Uint8Array): VsdBlock[] => readVsdDrawing(file).blocks.filter(({ parent }) => parent && !parent.parent);

describe('hyperlinks of version 5', () => {
	const link = {
		type: 0xb8,
		data: join(
			shorts(0xfffd, 0xfffd, 0xfffd, 0xfffd, 0xfffd),
			Uint8Array.of(2, 0x20), new Uint8Array(8), shorts(0xfffd), new Uint8Array(8),
			Uint8Array.of(1, 0, 0, 0),
			text5(0, 'Example'), text5(1, 'https://example.invalid/a'), text5(2, 'part'), text5(3, ''), text5(4, ''),
			block5(5, Uint8Array.of(0x61, 0, 0xf0, 0xf0, 0xf0)),
		),
	};
	const wanted = { name: 'Row_1', description: 'Example', address: 'https://example.invalid/a', subAddress: 'part', extraInfo: '', frame: '', newWindow: false };

	it('reads the one of a shape and gives it a list when it upgrades', () => {
		const file = replaceShape5(TYPES5, 15, box5([link, { type: 0x89, data: Uint8Array.of(0, 1, 0) }]));
		const old = parseVsd(file);
		expect(old.page(0).shape(15).hyperlinks).toMatchObject([wanted]);
		expect(old.page(0).shape(15).transform).toMatchObject({ pinX: 3, width: 2 });
		expect(old.page(0).shape(1).hyperlinks).toEqual([]);
		expect(old.page(0).hyperlinks).toEqual([]);
		const { document } = upgradeVsd(file);
		const shape = document.page(0).shape(15);
		expect(shape.hyperlinks).toMatchObject([wanted]);
		expect(shape.transform).toMatchObject({ pinX: 3, width: 2 });
		// Spare bytes behind what is left of a longer formula are no reason to lose it.
		expect(shape.cell('Hyperlink.Row_1.NewWindow').formula).toBe('FALSE');
		shape.setHyperlink('Row_1', { address: 'https://example.invalid/b' });
		expect(parseVsd(document.serialize()).page(0).shape(15).hyperlinks[0]!.address).toBe('https://example.invalid/b');
	});
});

describe('connection points with four numbers of version 5', () => {
	it('keeps them and their formulas', () => {
		const point = { type: 0xbb, data: join(lengths(1, 0.5, 7, 8, 9, 10), shorts(0xfffe), Uint8Array.of(1, 0x3f)) };
		const plain = { type: 0xba, data: point.data };
		const file = replaceShape5(TYPES5, 15, box5([], chunk5(0x71, 1, 2, pack5([plain]))));
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([]);
		const page = readVsdDrawing(document.serialize()).blocks.find(({ type, parent }) => type === 0x15 && parent?.type === 0x27)!;
		const row = readVsdChunks(page.bytes).find(({ type }) => type === 0xba)!;
		const data = page.bytes.slice(row.start, row.start + row.length);
		expect(data.length).toBe(60);
		expect([0, 1, 2, 3, 4, 5].map((i) => viewOf(data).getFloat64(i * 9 + 1, true))).toEqual([1, 0.5, 7, 8, 9, 10]);
		expect(viewOf(data).getUint32(54, true)).toBe(0xfffffffe);
	});
});

describe('settings of version 5 that few drawings have', () => {
	const look = (top: number, bottom: number): Uint8Array => {
		const data = new Uint8Array(180);
		data.set(lengths(top, bottom), 90);
		viewOf(data).setInt32(108, -16, true);
		data.set(ascii('Arial'), 136);
		data.set([0xff], 168);
		return data;
	};
	/** In place of the sorted strings of the sample. */
	const withBlock = (type: number, data: Uint8Array): Uint8Array => {
		const { file, offset } = appendBytes(TYPES5, data);
		return setPointer5(file, '14', 17, { type, offset, length: data.length, format: 0x40 });
	};
	const headings = (texts: string, ...settings: Parameters<typeof look>): Uint8Array =>
		withBlock(0xcb, pack5([{ type: 0xcc, data: join(new Uint8Array(2), ascii(texts)) }, { type: 0xcd, data: look(...settings) }]));

	it('takes over headers and footers', () => {
		const { document, lost } = upgradeVsd(headings('left\0middle\0\0&p of &P\0caf\u00e9\0end\0', 0.5, 0.75));
		expect(lost).toEqual([]);
		const table = topBlocks(document.serialize()).find(({ type }) => type === 0xcb)!;
		const parts = readVsdDrawing(document.serialize()).blocks.filter(({ parent }) => parent?.type === 0xcb);
		expect([table.format, ...parts.map(({ type }) => type)]).toEqual([0x50, 0xcc, 0xcd]);
		const [texts, settings] = parts.map((part) => new Uint8Array(vsdBlockData(part)));
		expect(Buffer.from(texts!).toString('utf16le')).toBe('\0left\0middle\0\0&p of &P\0caf\u00e9\0end\0');
		// The places that they have in drawings that Visio 16 saved.
		expect(settings!.length).toBe(244);
		expect([123, 132].map((at) => viewOf(settings!).getFloat64(at, true))).toEqual([0.5, 0.75]);
		expect(viewOf(settings!).getInt32(140, true)).toBe(-16);
		expect(Buffer.from(settings!.subarray(168, 178)).toString('utf16le')).toBe('Arial');
		expect(settings![232]).toBe(0xff);
	});

	it('leaves empty ones out and names those of another form', () => {
		const empty = upgradeVsd(headings('\0\0\0\0\0\0', 0.25, 0.25));
		expect(empty.lost).toEqual([]);
		expect(topBlocks(empty.document.serialize()).some(({ type }) => type === 0xcb)).toBe(false);
		expect(upgradeVsd(headings('one\0two\0', 0.25, 0.25)).lost).toEqual(['headers and footers']);
		expect(upgradeVsd(withBlock(0xcb, new Uint8Array(60).fill(7))).lost).toEqual(['headers and footers']);
		const margins = pack5([{ type: 0xc3, data: look(0.25, 0.25).fill(0, 108) }]);
		expect(upgradeVsd(withBlock(0xbc, join(margins, new Uint8Array(192 - margins.length)))).lost).toEqual([]);
		expect(upgradeVsd(withBlock(0xbc, new Uint8Array(192).fill(1))).lost).toEqual(['drawing settings of an unknown kind']);
	});

	it('drops what running programs were told, which names a place in their memory', () => {
		const event = (action: number, text: string): Uint8Array => join(shorts(9, 0x8000, 2, action), ascii(text));
		const file = withBlock(0x2e, pack5([{ type: 0x2f, data: event(2, 'ab\0\0') }, { type: 0x2f, data: event(1, 'tool\0go\0') }]));
		const { document, lost } = upgradeVsd(file);
		expect(lost).toEqual([]);
		expect(readVsdDrawing(document.serialize()).blocks.filter(({ type }) => type === 0x2f).length).toBe(1);
	});
});

describe('how versions 2 to 5 store blocks', () => {
	/** The block of a type in a table once more, with another format. */
	const reformat = (file: Uint8Array, parent: string, place: number, type: number, format: number, edit = (data: Uint8Array): Uint8Array => data): Uint8Array => {
		let found: Uint8Array | undefined;
		editLegacyBlocks(file, ({ path, data }) => {
			if (path === `${parent}/${type.toString(16)}#${place}`) found = data;
			return undefined;
		});
		const data = edit(found!.slice());
		const added = appendBytes(file, data);
		return setPointer5(added.file, parent, place, { type, offset: added.offset, length: data.length, format });
	};

	it('reads names in blocks without a kind in their format', () => {
		const plain = reformat(TYPES5, '14/27#13', 1, 0xc9, 0);
		expect(parseVsd(plain).pages.map(({ name }) => name)).toEqual(parseVsd(TYPES5).pages.map(({ name }) => name));
		expect(upgradeVsd(plain).lost).toEqual([]);
	});

	it('does not take a block for a table that is one only in later versions', () => {
		const data = new Uint8Array(24).fill(0xff);
		for (const type of [0x40, 0xcb]) {
			const { file, offset } = appendBytes(TYPES5, data);
			const old = parseVsd(setPointer5(file, '14', 17, { type, offset, length: data.length, format: 0 }));
			expect(old.pages.length).toBe(1);
		}
	});

	it('sorts names by what they name, as Visio looks them up', () => {
		// Reversed, as in drawings whose pages or masters were moved.
		const file = reformat(PLAN5, '14/1d#8', 1, 0xc9, 0x40, (data) => {
			const count = viewOf(data).getUint16(0, true);
			const entries = Array.from({ length: count }, (_, i) => data.slice(2 + i * 4, 6 + i * 4)).reverse();
			return join(data.slice(0, 2), ...entries, data.slice(2 + count * 4));
		});
		const { document } = upgradeVsd(file);
		expect(document.masters).toEqual(upgradeVsd(PLAN5).document.masters);
		const names = readVsdDrawing(document.serialize()).blocks.find(({ type, parent }) => type === 0xc9 && parent?.type === 0x1d)!;
		const owners = Array.from({ length: viewOf(names.bytes).getUint32(0, true) }, (_, i) => viewOf(names.bytes).getUint32(12 + i * 13, true));
		expect(owners).toEqual([...owners].sort((a, b) => a - b));
		expect(owners.length).toBeGreaterThan(2);
	});

	it('fails cleanly on damaged records', () => {
		const file = replaceShape5(TYPES5, 15, box5([{ type: 0xb8, data: new Uint8Array(34) }], chunk5(0x0d, 1, 2, words(1, 1, 0, 0, 1))));
		let seed = 3;
		const random = (below: number): number => (seed = (Math.imul(seed, 1103515245) + 12345) & 0x7fffffff) % below;
		const names = new Set<string>();
		for (let i = 0; i < 120; i++) {
			const bytes = file.slice();
			for (let k = 0; k <= random(4); k++) bytes[bytes.length - 1 - random(Math.min(bytes.length, 6000))] = random(256);
			try {
				upgradeVsd(bytes);
			} catch (error) {
				names.add((error as Error).constructor.name);
			}
		}
		for (const name of names) expect(['VsdError', 'UnsupportedOle2EditError', 'Ole2ParseError', 'Error']).toContain(name);
	});

	it.each([
		[0x96, 2, 1],
		[0x97, 10, 4],
	])('widens the tab stops of record %i', (type, room, mask) => {
		// Characters and stops in front, then place, alignment and leader of each.
		const stops = Uint8Array.from({ length: room * 11 }, (_, i) => i + 1);
		const old = Uint8Array.of(7, 0, room, ...stops, 1, ...new Uint8Array(mask));
		// Visio 16 keeps the number of characters in 32 bits.
		expect([...widenVsd5Record(type, old)]).toEqual([7, 0, 0, 0, room, ...stops, 1, ...new Uint8Array(mask)]);
		expect(() => widenVsd5Record(type, old.subarray(0, 9))).toThrow('record-bounds');
	});
});
