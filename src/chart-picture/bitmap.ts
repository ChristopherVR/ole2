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
/** A PNG, JPEG, GIF, TIFF or uncompressed BMP file as a bitmap; undefined for others. */
export function bitmapFile(file: Uint8Array): Bitmap | undefined {
	const odd = (file[0] === 0x47 && file[1] === 0x49) || (file[0] === 0x49 && file[1] === 0x49) || (file[0] === 0x4d && file[1] === 0x4d);
	const data = odd ? convertPictureForOffice(file)?.bytes : file;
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
