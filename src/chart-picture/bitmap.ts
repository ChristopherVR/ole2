/**
 * Bitmaps in the form a metafile holds them.
 *
 * @module chart-picture/bitmap
 */

import { bitmapOf, type Bitmap } from '../ppt/edit/control-picture.js';
import { ByteWriter } from '../ppt/writer/byte-writer.js';
import { decodeJpeg } from '../utils/jpeg-decoder.js';
import { convertPictureForOffice } from '../utils/picture-convert.js';
import { decodePng } from '../utils/png-decoder.js';

const MAX_PIXELS = 1 << 22;

/** A bitmap of 24 bits from pixels of four bytes, top row first; transparent parts show `back`. */
export function bitmapFrom({ width, height, rgba }: { width: number; height: number; rgba: Uint8Array }, back: readonly [number, number, number] = [255, 255, 255]): Bitmap {
	// A large picture loses pixels rather than making a huge metafile.
	const step = Math.max(1, Math.ceil(Math.sqrt((width * height) / MAX_PIXELS)));
	const [w, h] = [Math.max(1, Math.floor(width / step)), Math.max(1, Math.floor(height / step))];
	const row = (w * 3 + 3) & ~3;
	const pixels = new Uint8Array(row * h);
	for (let y = 0; y < h; y++)
		for (let x = 0; x < w; x++) {
			const from = (y * step * width + x * step) * 4;
			const to = (h - 1 - y) * row + x * 3;
			const alpha = rgba[from + 3]! / 255;
			for (let i = 0; i < 3; i++) pixels[to + i] = Math.round(rgba[from + 2 - i]! * alpha + back[2 - i]! * (1 - alpha));
		}
	const header = new ByteWriter().u32(40).i32(w).i32(h).u16(1).u16(24).u32(0).u32(pixels.length).i32(3780).i32(3780).u32(0).u32(0).toBytes();
	return { width: w, height: h, header, pixels };
}
/** Pixels of four bytes, the top row first. */
export interface Pixels {
	readonly width: number;
	readonly height: number;
	readonly rgba: Uint8Array;
}
/** The pixels of a bitmap of any depth without compression; 32 bits hold no transparency here. */
export function pixelsOfBitmap({ width, height, header, pixels }: Bitmap): Pixels | undefined {
	if (width * height > MAX_PIXELS * 8) return undefined;
	const head = new DataView(header.buffer, header.byteOffset, header.byteLength);
	const data = new DataView(pixels.buffer, pixels.byteOffset, pixels.byteLength);
	const depth = head.getUint16(14, true);
	const masked = head.getUint32(16, true) === 3 && header.length >= 52;
	const row = Math.ceil((width * depth) / 32) * 4;
	if (![1, 4, 8, 16, 24, 32].includes(depth) || pixels.length < row * height) return undefined;
	const table = Math.max(40, head.getUint32(0, true));
	// Where the bits of a colour start and the largest value they hold.
	const fields = (masked ? [40, 44, 48].map((at) => head.getUint32(at, true)) : depth === 16 ? [0x7c00, 0x3e0, 0x1f] : [0xff0000, 0xff00, 0xff]).map((mask) => {
		const shift = mask ? 31 - Math.clz32(mask & -mask) : 0;
		return { shift, most: mask >>> shift || 1 };
	});
	const rgba = new Uint8Array(width * height * 4);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const line = (height - 1 - y) * row;
			const to = (y * width + x) * 4;
			rgba[to + 3] = 255;
			if (depth === 24) for (let i = 0; i < 3; i++) rgba[to + i] = pixels[line + x * 3 + 2 - i]!;
			else if (depth > 8) {
				const value = depth === 32 ? data.getUint32(line + x * 4, true) : data.getUint16(line + x * 2, true);
				fields.forEach(({ shift, most }, i) => (rgba[to + i] = Math.round((((value >>> shift) & most) * 255) / most)));
			} else {
				const at = x * depth;
				const index = (pixels[line + (at >> 3)]! >> (8 - depth - (at & 7))) & ((1 << depth) - 1);
				for (let i = 0; i < 3; i++) rgba[to + i] = header[table + index * 4 + 2 - i] ?? 0;
			}
		}
	return { width, height, rgba };
}
const isOdd = (file: Uint8Array): boolean => (file[0] === 0x47 && file[1] === 0x49) || (file[0] === 0x49 && file[1] === 0x49) || (file[0] === 0x4d && file[1] === 0x4d);
/** The pixels of a PNG, JPEG, GIF, TIFF or uncompressed BMP file; undefined for others. */
export function pixelsFile(file: Uint8Array): Pixels | undefined {
	const data = isOdd(file) ? convertPictureForOffice(file)?.bytes : file;
	if (!data) return undefined;
	if (data[0] === 0x89) return decodePng(data);
	if (data[0] === 0xff && data[1] === 0xd8) return decodeJpeg(data);
	const bitmap = bitmapOf(data);
	return bitmap && pixelsOfBitmap(bitmap);
}
/** A PNG, JPEG, GIF, TIFF or uncompressed BMP file as a bitmap; undefined for others. */
export function bitmapFile(file: Uint8Array): Bitmap | undefined {
	const data = isOdd(file) ? convertPictureForOffice(file)?.bytes : file;
	if (!data) return undefined;
	const jpeg = data[0] === 0xff && data[1] === 0xd8;
	if (data[0] !== 0x89 && !jpeg) return bitmapOf(data);
	const image = jpeg ? decodeJpeg(data) : decodePng(data);
	return image && bitmapFrom(image);
}
/** Average colour of a bitmap of 24 bits. */
export function averageColor({ header, pixels, width, height }: Bitmap): string {
	if (header[14] !== 24) return 'C0C0C0';
	const row = (width * 3 + 3) & ~3;
	const sums = [0, 0, 0];
	let count = 0;
	const step = Math.max(1, Math.floor(Math.sqrt((width * height) / 4096)));
	for (let y = 0; y < height; y += step)
		for (let x = 0; x < width; x += step, count++) for (let i = 0; i < 3; i++) sums[i]! += pixels[y * row + x * 3 + i]!;
	return [2, 1, 0].map((i) => Math.round(sums[i]! / count).toString(16).padStart(2, '0')).join('').toUpperCase();
}
