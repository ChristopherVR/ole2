/**
 * Pictures for border art. Publisher keeps them as Windows metafiles without
 * the placeable header, and draws nothing for any other kind of file, so the
 * pixels of a bitmap go into a metafile with one bitmap record.
 *
 * @module pub/border-picture
 */
import { decodeJpeg } from '../utils/jpeg-decoder.js';
import { convertPictureForOffice } from '../utils/picture-convert.js';
import { EmfConversionError, emfToWmf } from '../utils/emf-to-wmf.js';
import { decodePng, type PngPixels } from '../utils/png-decoder.js';
import { joinBytes, viewOf } from './fields.js';
import { refusePub } from './refusal.js';

const PLACEABLE_SIZE = 22;
const BMP_HEADER = 14;
const DIB_HEADER = 40;
const MAX_SIDE = 32767;
const RECORD = { end: 0, mapMode: 0x0103, select: 0x012d, origin: 0x020b, extent: 0x020c, pen: 0x02fa, brush: 0x02fc, rectangle: 0x041b, stretchBitmap: 0x0f43 } as const;
const isMetafile = (data: Uint8Array): boolean => data.length > 18 && data[0] === 1 && data[1] === 0 && data[2] === 9 && data[3] === 0;

const words = (...values: readonly number[]): Uint8Array => Uint8Array.from(values.flatMap((value) => [value & 255, (value >> 8) & 255]));
const long = (value: number): readonly [number, number] => [value & 0xffff, value >>> 16];
const record = (name: number, ...parts: readonly Uint8Array[]): Uint8Array => {
	const size = parts.reduce((sum, part) => sum + part.length, 0);
	return joinBytes([words(...long(3 + Math.ceil(size / 2)), name), ...parts, new Uint8Array(size % 2)]);
};
function withRecords(width: number, height: number, drawing: readonly Uint8Array[], objects = 0): Uint8Array {
	const records = [record(RECORD.mapMode, words(8)), record(RECORD.origin, words(0, 0)), record(RECORD.extent, words(height, width)), ...drawing, record(RECORD.end)];
	const size = records.reduce((sum, item) => sum + item.length, 18) / 2;
	const largest = Math.max(...records.map((item) => item.length / 2));
	return joinBytes([words(1, 9, 0x300, ...long(size), objects, ...long(largest), 0), ...records]);
}
const metafile = (width: number, height: number, bitmap: Uint8Array): Uint8Array =>
	withRecords(width, height, [record(RECORD.stretchBitmap, words(...long(0x00cc0020), 0, height, width, 0, 0, height, width, 0, 0), bitmap)]);
/** A metafile with black boxes on white: left, top, right and bottom of each. */
export function boxesPicture(width: number, height: number, boxes: readonly (readonly [number, number, number, number])[]): Uint8Array {
	const box = ([left, top, right, bottom]: readonly [number, number, number, number]): Uint8Array => record(RECORD.rectangle, words(bottom, right, top, left));
	const NO_PEN = 5;
	const drawing = [
		record(RECORD.pen, words(NO_PEN, 0, 0, 0, 0)), record(RECORD.brush, words(0, 0xffff, 0xff, 0)), record(RECORD.brush, words(0, 0, 0, 0)),
		record(RECORD.select, words(0)), record(RECORD.select, words(1)), box([0, 0, width, height]),
		record(RECORD.select, words(2)), ...boxes.map(box),
	];
	return withRecords(width, height, drawing, 3);
}

/** Publisher draws border art on white, so that is what shows through. */
function bitmapOf({ width, height, rgba }: PngPixels): Uint8Array {
	const stride = (width * 3 + 3) & ~3;
	const data = new Uint8Array(DIB_HEADER + stride * height);
	const view = viewOf(data);
	view.setUint32(0, DIB_HEADER, true);
	view.setInt32(4, width, true);
	view.setInt32(8, height, true);
	view.setUint16(12, 1, true);
	view.setUint16(14, 24, true);
	view.setUint32(20, stride * height, true);
	for (let y = 0, from = 0; y < height; y++) {
		let to = DIB_HEADER + (height - 1 - y) * stride;
		for (let x = 0; x < width; x++, from += 4, to += 3) {
			const alpha = rgba[from + 3]!;
			for (let i = 0; i < 3; i++) data[to + i] = Math.round((rgba[from + 2 - i]! * alpha + 255 * (255 - alpha)) / 255);
		}
	}
	return data;
}

/** The bitmap of a BMP file goes into the metafile as it is. */
function fromBmp(file: Uint8Array): Uint8Array {
	const damaged = (): never => refusePub('The BMP picture is damaged or uses an unsupported variant');
	if (file.length < BMP_HEADER + DIB_HEADER) return damaged();
	const view = viewOf(file);
	const pixels = view.getUint32(10, true);
	const header = view.getUint32(BMP_HEADER, true);
	const width = view.getInt32(BMP_HEADER + 4, true), height = Math.abs(view.getInt32(BMP_HEADER + 8, true));
	const depth = view.getUint16(BMP_HEADER + 14, true), packing = view.getUint32(BMP_HEADER + 16, true), used = view.getUint32(BMP_HEADER + 32, true);
	if (header !== DIB_HEADER || width < 1 || height < 1 || width > MAX_SIDE || height > MAX_SIDE || ![1, 4, 8, 16, 24, 32].includes(depth) || packing > 3) return damaged();
	if (used > 256) return damaged();
	const colors = packing === 3 ? 12 : 4 * (depth <= 8 ? used || 1 << depth : used);
	const start = BMP_HEADER + header + colors;
	const plain = packing === 1 || packing === 2 ? 1 : Math.ceil((width * depth) / 32) * 4 * height;
	if (pixels < start || pixels + plain > file.length) return damaged();
	return metafile(width, height, joinBytes([file.subarray(BMP_HEADER, start), file.subarray(pixels)]));
}

function fromEmf(file: Uint8Array): Uint8Array {
	try {
		return emfToWmf(file);
	} catch (error) {
		if (error instanceof EmfConversionError || error instanceof RangeError) return refusePub(error.message);
		throw error;
	}
}

/** The metafile that Publisher repeats along the sides of a shape. */
export function borderPicture(picture: Uint8Array): Uint8Array {
	const known = 'Border art needs a WMF, EMF, SVG, PNG, JPEG, GIF, TIFF or BMP picture';
	if (!(picture instanceof Uint8Array)) return refusePub(known);
	if (isMetafile(picture)) return new Uint8Array(picture);
	const converted = convertPictureForOffice(picture);
	if (!converted) return refusePub(known);
	const { format, bytes } = converted;
	if (format === 'emf') return fromEmf(bytes);
	if (format === 'wmf') return isMetafile(bytes.subarray(PLACEABLE_SIZE)) ? bytes.slice(PLACEABLE_SIZE) : refusePub(known);
	if (format === 'bmp') return fromBmp(bytes);
	const image = format === 'png' ? decodePng(bytes) : decodeJpeg(bytes);
	if (!image || image.width > MAX_SIDE || image.height > MAX_SIDE) return refusePub(`The ${format === 'png' ? 'picture' : 'JPEG picture'} is damaged, too large or uses an unsupported variant`);
	return metafile(image.width, image.height, bitmapOf(image));
}
