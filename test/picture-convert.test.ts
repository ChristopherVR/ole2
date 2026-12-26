import { deflateSync, inflateSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { convertPictureForOffice } from '../src/utils/picture-convert.js';
import { decodePng } from '../src/utils/png-decoder.js';
import { bmpImage, wmfImage } from './helpers/images.js';
import pictures from './fixtures/pictures/pictures.json' with { type: 'json' };

interface Sample { width: number; height: number; file: string; rgba: string }
const samples = Object.entries(pictures as Record<string, Sample>);
const fileOf = (name: string): Uint8Array => new Uint8Array(Buffer.from((pictures as Record<string, Sample>)[name]!.file, 'base64'));

describe('pictures for Office', () => {
	it.each(samples)('converts %s to the pixels another decoder reads', (name, sample) => {
		const converted = convertPictureForOffice(new Uint8Array(Buffer.from(sample.file, 'base64')));
		expect(converted?.format).toBe('png');
		const image = decodePng(converted!.bytes)!;
		expect([image.width, image.height]).toEqual([sample.width, sample.height]);
		const expected = new Uint8Array(inflateSync(Buffer.from(sample.rgba, 'base64')));
		let worst = 0;
		for (let i = 0; i < expected.length; i += 4) {
			expect(image.rgba[i + 3]).toBe(expected[i + 3]);
			// The colour of an invisible pixel does not matter.
			if (expected[i + 3]) for (let c = 0; c < 3; c++) worst = Math.max(worst, Math.abs(image.rgba[i + c]! - expected[i + c]!));
		}
		// CMYK has no exact counterpart, and Pillow rounds down. Colour arithmetic and JPEG decoding differ by rounding.
		const allowed = Object.entries({ cmyk: 2, lab: 1, 'kind-ycbcr': 2, jpeg: 3, float32: 1 }).find(([part]) => name.includes(part));
		expect(worst, name).toBeLessThanOrEqual(allowed?.[1] ?? 0);
	});

	it('keeps an animated GIF inside the PNG, as Office does', () => {
		const gif = fileOf('gif-animated'), png = Buffer.from(convertPictureForOffice(gif)!.bytes);
		const at = png.indexOf('msOG');
		expect(png.readUInt32BE(at - 4)).toBe(11 + gif.length);
		expect(png.subarray(at + 4, at + 15).toString('latin1')).toBe('MSOFFICE9.0');
		expect(new Uint8Array(png.subarray(at + 15, at + 15 + gif.length))).toEqual(gif);
		expect([...png.subarray(png.indexOf('gIFg') + 4).subarray(0, 4)]).toEqual([0, 0, 0, 20]);
		expect(Buffer.from(convertPictureForOffice(fileOf('gif'))!.bytes).indexOf('msOG')).toBe(-1);
	});

	it('returns supported formats unchanged', () => {
		const files = { bmp: bmpImage(3, 2), wmf: wmfImage(), png: convertPictureForOffice(fileOf('gif'))!.bytes, jpg: Uint8Array.of(0xff, 0xd8, 0xff, 0xe0) };
		for (const [format, bytes] of Object.entries(files)) {
			const same = convertPictureForOffice(bytes);
			expect(same?.format).toBe(format);
			expect(same?.bytes).toBe(bytes);
		}
	});

	it('refuses unknown and damaged files without crashing', () => {
		expect(convertPictureForOffice(new Uint8Array(0))).toBeUndefined();
		expect(convertPictureForOffice(new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>'))).toBeUndefined();
		for (const [name] of samples) {
			const file = fileOf(name);
			for (const size of [6, 13, 40]) expect(convertPictureForOffice(file.slice(0, size)), name).toBeUndefined();
			for (let at = 0; at < file.length; at += Math.max(1, Math.floor(file.length / 60))) {
				const damaged = new Uint8Array(file);
				damaged[at]! ^= 0xff;
				convertPictureForOffice(damaged);
			}
		}
	});

	it('reads the old JPEG form of a TIFF that names a whole JPEG file', () => {
		// The same strip, once as a file of its own behind the tag for it.
		const { file: encoded } = (pictures as Record<string, Sample>)['tiff-kind-jpeg-tiles']!, bytes = Buffer.from(encoded, 'base64'), start = bytes.indexOf(Buffer.from([0xff, 0xd8, 0xff])), jpeg = bytes.subarray(start, bytes.indexOf(Buffer.from([0xff, 0xd9]), start) + 2);
		const entries = [[256, 16], [257, 16], [258, 8], [259, 6], [262, 6], [277, 3], [278, 16], [273, 0], [279, 0], [513, 0], [514, jpeg.length]], head = 8 + 2 + entries.length * 12 + 4, tiff = Buffer.alloc(head + jpeg.length);
		tiff.write('II*\0\x08\0\0\0', 'latin1');
		tiff.writeUInt16LE(entries.length, 8);
		[...entries].sort((a, b) => a[0]! - b[0]!).forEach(([tag, value], i) => {
			tiff.writeUInt16LE(tag!, 10 + i * 12);
			tiff.writeUInt16LE(4, 12 + i * 12);
			tiff.writeUInt32LE(1, 14 + i * 12);
			tiff.writeUInt32LE(tag === 273 || tag === 513 ? head : tag === 279 ? jpeg.length : value!, 18 + i * 12);
		});
		jpeg.copy(tiff, head);
		expect(convertPictureForOffice(new Uint8Array(tiff))).toEqual({ format: 'jpg', bytes: new Uint8Array(jpeg) });
	});

	it('refuses dimensions beyond the budget before allocating', () => {
		const gif = fileOf('gif');
		new DataView(gif.buffer).setUint32(6, 0xffffffff, true);
		expect(convertPictureForOffice(gif)).toBeUndefined();
	});

	it('counts the size of all tiles of a TIFF, also when they share their data', () => {
		const tiles = 64, tall = 1 << 24, data = deflateSync(Buffer.alloc(tall));
		const lists = 8 + 2 + 10 * 12 + 4, file = new Uint8Array(lists + tiles * 8 + data.length), view = new DataView(file.buffer);
		file.set([0x49, 0x49, 42, 0]);
		view.setUint32(4, 8, true);
		const entries = [[256, tiles], [257, 1], [258, 8], [259, 8], [262, 1], [277, 1], [322, 1], [323, tall], [324, lists], [325, lists + tiles * 4]];
		view.setUint16(8, entries.length, true);
		entries.forEach(([tag, value], i) => {
			view.setUint16(10 + i * 12, tag!, true);
			view.setUint16(12 + i * 12, 4, true);
			view.setUint32(14 + i * 12, tag! >= 324 ? tiles : 1, true);
			view.setUint32(18 + i * 12, value!, true);
		});
		for (let i = 0; i < tiles; i++) {
			view.setUint32(lists + i * 4, lists + tiles * 8, true);
			view.setUint32(lists + (tiles + i) * 4, data.length, true);
		}
		file.set(data, lists + tiles * 8);
		expect(convertPictureForOffice(file)).toBeUndefined();
		// A picture that needs only two of these tiles stays within the budget.
		view.setUint32(18, 2, true);
		expect(convertPictureForOffice(file)?.format).toBe('png');
	});

	it('hands on a JPEG that is the whole TIFF', () => {
		const jpeg = Uint8Array.of(0xff, 0xd8, 0xff, 0xda, 1, 2, 3, 0xff, 0xd9);
		const file = new Uint8Array(8 + jpeg.length + 1 + 2 + 9 * 12 + 4), view = new DataView(file.buffer);
		file.set([0x49, 0x49, 42, 0]);
		file.set(jpeg, 8);
		view.setUint32(4, 18, true);
		const entries = [[256, 8], [257, 8], [258, 8], [259, 7], [262, 1], [273, 8], [277, 1], [278, 8], [279, jpeg.length]];
		view.setUint16(18, entries.length, true);
		entries.forEach(([tag, value], i) => {
			view.setUint16(20 + i * 12, tag!, true);
			view.setUint16(22 + i * 12, 3, true);
			view.setUint32(24 + i * 12, 1, true);
			view.setUint16(28 + i * 12, value!, true);
		});
		expect(convertPictureForOffice(file)).toEqual({ format: 'jpg', bytes: jpeg });
	});
});
