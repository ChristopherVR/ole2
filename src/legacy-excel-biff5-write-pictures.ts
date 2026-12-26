/**
 * Pictures of BIFF8 as the bitmaps and metafiles that Excel 5.0/95 knows.
 *
 * @module legacy-excel-biff5-write-pictures
 */
import { ByteWriter, viewOf } from './legacy-excel-stream-model.js';
import { decodePng } from './utils/png-decoder.js';

const BITMAP = 9;
const METAFILE = 2;
const PLACEABLE = 0x9ac6cdd7;
/** Hundredths of a millimetre in an inch. */
const HIMETRIC = 2540;
const DPI = 96;

export interface Pixels {
	width: number;
	height: number;
	/** Blue, green and red of each pixel, top row first. */
	bgr: Uint8Array;
}
/** Parts cut off each side, as fractions. */
export interface Crop {
	left: number;
	top: number;
	right: number;
	bottom: number;
}

/** The pixels of a PNG file or an uncompressed bitmap, on white; undefined for other files. */
function readPixels(file: Uint8Array): Pixels | undefined {
	if (file[0] === 0x89) {
		const png = decodePng(file);
		if (!png) return undefined;
		const { width, height, rgba } = png;
		const bgr = new Uint8Array(width * height * 3);
		for (let i = 0; i < width * height; i++) {
			const alpha = rgba[i * 4 + 3]! / 255;
			for (let k = 0; k < 3; k++) bgr[i * 3 + 2 - k] = Math.round(rgba[i * 4 + k]! * alpha + 255 * (1 - alpha));
		}
		return { width, height, bgr };
	}
	if (file[0] !== 0x42 || file[1] !== 0x4d || file.length < 54) return undefined;
	const view = viewOf(file);
	const [start, head, width, rows] = [view.getUint32(10, true), view.getUint32(14, true), view.getInt32(18, true), view.getInt32(22, true)];
	const [bits, compression, used] = [view.getUint16(28, true), view.getUint32(30, true), view.getUint32(46, true)];
	const height = Math.abs(rows);
	if (head < 40 || compression || width < 1 || !height || width * height > 1 << 25 || ![1, 4, 8, 24, 32].includes(bits)) return undefined;
	const stride = Math.ceil((width * bits) / 32) * 4;
	const colors = bits <= 8 ? used || 1 << bits : 0;
	if (start + stride * height > file.length || 14 + head + colors * 4 > file.length) return undefined;
	const bgr = new Uint8Array(width * height * 3);
	for (let y = 0; y < height; y++) {
		const line = start + (rows > 0 ? height - 1 - y : y) * stride;
		for (let x = 0; x < width; x++) {
			let at = line + x * (bits >> 3);
			if (bits <= 8) {
				const byte = file[line + ((x * bits) >> 3)]!;
				at = 14 + head + ((byte >> (8 - bits - ((x * bits) & 7))) & ((1 << bits) - 1)) * 4;
			}
			bgr.set(file.subarray(at, at + 3), (y * width + x) * 3);
		}
	}
	return { width, height, bgr };
}

function cropped({ width, height, bgr }: Pixels, crop: Crop): Pixels | undefined {
	const [left, right] = [Math.round(width * crop.left), width - Math.round(width * crop.right)];
	const [top, bottom] = [Math.round(height * crop.top), height - Math.round(height * crop.bottom)];
	if (left < 0 || top < 0 || right > width || bottom > height || right <= left || bottom <= top) return undefined;
	const out = new Uint8Array((right - left) * (bottom - top) * 3);
	for (let y = top; y < bottom; y++) out.set(bgr.subarray((y * width + left) * 3, (y * width + right) * 3), (y - top) * (right - left) * 3);
	return { width: right - left, height: bottom - top, bgr: out };
}

/** Rows from the bottom up, each padded to four bytes. */
function rowsOf({ width, height, bgr }: Pixels): Uint8Array {
	const stride = Math.ceil((width * 3) / 4) * 4;
	const out = new Uint8Array(stride * height);
	for (let y = 0; y < height; y++) out.set(bgr.subarray(y * width * 3, (y + 1) * width * 3), (height - 1 - y) * stride);
	return out;
}

const imageData = (format: number, body: Uint8Array): Uint8Array =>
	new ByteWriter().u16(format).u16(1).u32(body.length).bytes(body).done();

const metafileData = (width: number, height: number, file: Uint8Array): Uint8Array =>
	imageData(METAFILE, new ByteWriter().u16(8).u16(Math.min(width, 0x7fff)).u16(Math.min(height, 0x7fff)).u16(0).bytes(file).done());

/** A Windows metafile with these records, each a function with its parameters. */
function metafile(records: readonly { code: number; data: Uint8Array }[]): Uint8Array {
	const body = new ByteWriter();
	let largest = 3;
	for (const { code, data } of [...records, { code: 0, data: new Uint8Array() }]) {
		const size = 3 + Math.ceil(data.length / 2);
		largest = Math.max(largest, size);
		body.u32(size).u16(code).bytes(data);
		if (data.length & 1) body.u8(0);
	}
	return new ByteWriter().u16(1).u16(9).u16(0x0300).u32(9 + body.length / 2).u16(2).u32(largest).u16(0).bytes(body.done()).done();
}

const words = (...values: number[]): Uint8Array => values.reduce((out, value) => out.u16(value & 0xffff), new ByteWriter()).done();
const windowOf = (width: number, height: number): { code: number; data: Uint8Array }[] => [
	{ code: 0x020b, data: words(0, 0) },
	{ code: 0x020c, data: words(height, width) },
];

/** `IMDATA` of a picture file; undefined for a format that this version cannot show. */
export function biff5Image(file: Uint8Array | undefined, crop?: Crop): Uint8Array | undefined {
	if (!file || file.length < 26) return undefined;
	const view = viewOf(file);
	if (view.getUint32(0, true) === PLACEABLE) {
		if (crop) return undefined;
		const units = view.getUint16(14, true) || 1440;
		const size = (low: number, high: number): number => Math.round((Math.abs(view.getInt16(high, true) - view.getInt16(low, true)) * HIMETRIC) / units);
		return metafileData(size(6, 10), size(8, 12), file.subarray(22));
	}
	const all = readPixels(file);
	const pixels = all && crop ? cropped(all, crop) : all;
	if (!pixels || pixels.width > 0xffff || pixels.height > 0xffff) return undefined;
	const head = new ByteWriter().u32(12).u16(pixels.width).u16(pixels.height).u16(1).u16(24);
	return imageData(BITMAP, head.bytes(rowsOf(pixels)).done());
}

/** The same as a metafile. Excel does not open a file where the preview of an object is a bitmap. */
export function biff5Preview(file: Uint8Array | undefined): Uint8Array | undefined {
	if (!file || file.length < 26) return undefined;
	if (viewOf(file).getUint32(0, true) === PLACEABLE) return biff5Image(file);
	const pixels = readPixels(file);
	if (!pixels || pixels.width > 0x7fff || pixels.height > 0x7fff) return undefined;
	const { width, height } = pixels;
	const bits = rowsOf(pixels);
	const stretch = new ByteWriter().u32(0x00cc0020).bytes(words(0, height, width, 0, 0, height, width, 0, 0));
	stretch.u32(40).u32(width).u32(height).u16(1).u16(24).u32(0).u32(bits.length).u32(0).u32(0).u32(0).u32(0).bytes(bits);
	const inches = HIMETRIC / DPI;
	return metafileData(Math.round(width * inches), Math.round(height * inches), metafile([...windowOf(width, height), { code: 0x0f43, data: stretch.done() }]));
}

/** An empty frame of a size in points, for an object whose own preview has no form here. */
export function biff5EmptyPreview(width: number, height: number): Uint8Array {
	const [right, bottom] = [Math.max(1, Math.min(Math.round(width * 10), 0x7fff)), Math.max(1, Math.min(Math.round(height * 10), 0x7fff))];
	const file = metafile([...windowOf(right, bottom), { code: 0x041b, data: words(bottom, right, 0, 0) }]);
	return metafileData(Math.round((width * HIMETRIC) / 72), Math.round((height * HIMETRIC) / 72), file);
}
