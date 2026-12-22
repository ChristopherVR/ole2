/**
 * Pictures and mouse icons of ActiveX controls, kept in the form in which OLE
 * saves a picture ([MS-OFORMS] 2.4.8 and 2.4.13): a file of a kind that Windows
 * itself reads.
 *
 * @module ppt/edit/control-picture
 */

import { decodePng } from '../../utils/png-decoder.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { viewOf } from './record-node.js';
import { refuse } from './text-body.js';

const CLASS = Uint8Array.from([0x04, 0x52, 0xe3, 0x0b, 0x91, 0x8f, 0xce, 0x11, 0x9d, 0xe3, 0x00, 0xaa, 0x00, 0x4b, 0xb8, 0x51]);
const PREAMBLE = 0x746c;
const HEAD = CLASS.length + 8;
const MAX_FILE = 1 << 26;

const starts = (data: Uint8Array, ...bytes: number[]): boolean => bytes.every((byte, i) => data[i] === byte);
const isBmp = (data: Uint8Array): boolean => data.length > 54 && starts(data, 0x42, 0x4d);
const isPng = (data: Uint8Array): boolean => starts(data, 0x89, 0x50, 0x4e, 0x47);
/** An icon, or a cursor. */
const isIcon = (data: Uint8Array): boolean => data.length > 22 && (starts(data, 0, 0, 1, 0) || starts(data, 0, 0, 2, 0));
const isJpeg = (data: Uint8Array): boolean => starts(data, 0xff, 0xd8, 0xff);
const isGif = (data: Uint8Array): boolean => starts(data, 0x47, 0x49, 0x46, 0x38);
const isWmf = (data: Uint8Array): boolean => data.length > 40 && starts(data, 0xd7, 0xcd, 0xc6, 0x9a);
const isEmf = (data: Uint8Array): boolean => data.length > 88 && starts(data, 1, 0, 0, 0) && viewOf(data).getUint32(40, true) === 0x464d4520;

/** Size of the stored picture at `at` with its class; undefined when there is none. */
export function storedPictureSize(data: Uint8Array, at: number): number | undefined {
	if (at + HEAD > data.length || !CLASS.every((byte, i) => data[at + i] === byte)) return undefined;
	const view = viewOf(data);
	const size = view.getUint32(at + CLASS.length + 4, true);
	return view.getUint32(at + CLASS.length, true) === PREAMBLE && size <= data.length - at - HEAD ? HEAD + size : undefined;
}
/** The file inside a stored picture. */
export const pictureOf = (stored: Uint8Array): Uint8Array => new Uint8Array(stored.subarray(HEAD));

const store = (file: Uint8Array): Uint8Array => new ByteWriter().bytes(CLASS).u32(PREAMBLE).u32(file.length).bytes(file).toBytes();
const checkFile = (file: unknown, name: string): Uint8Array =>
	!(file instanceof Uint8Array) || file.length > MAX_FILE ? refuse(`Control ${name} must be the bytes of a picture`) : new Uint8Array(file);

/** A bitmap of 24 bits without a transparent colour, as OLE pictures have none. */
function bitmap(png: Uint8Array, background: string): Uint8Array {
	const { width, height, rgba } = decodePng(png) ?? refuse('Control picture is damaged or too large');
	const back = [4, 2, 0].map((at) => Number.parseInt(background.slice(at, at + 2), 16));
	const row = (width * 3 + 3) & ~3;
	const size = 54 + row * height;
	const head = new ByteWriter().u16(0x4d42).u32(size).u32(0).u32(54).u32(40).i32(width).i32(height).u16(1).u16(24);
	const out = new Uint8Array(size);
	out.set(head.u32(0).u32(row * height).i32(3780).i32(3780).u32(0).u32(0).toBytes());
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const from = (y * width + x) * 4;
			const to = 54 + (height - 1 - y) * row + x * 3;
			const alpha = rgba[from + 3]! / 255;
			for (let i = 0; i < 3; i++) out[to + i] = Math.round(rgba[from + 2 - i]! * alpha + back[i]! * (1 - alpha));
		}
	return out;
}

/** Store a picture. A PNG file becomes a bitmap, with `background` behind its transparent parts. */
export function storePicture(file: unknown, background: string): Uint8Array {
	const data = checkFile(file, 'picture');
	if (isPng(data)) return store(bitmap(data, background));
	if (isBmp(data) || isJpeg(data) || isGif(data) || isIcon(data) || isEmf(data) || isWmf(data)) return store(data);
	return refuse('Control picture must be PNG, JPEG, BMP, GIF, ICO, EMF or placeable WMF');
}
export function storeMouseIcon(file: unknown): Uint8Array {
	const data = checkFile(file, 'mouseIcon');
	return isIcon(data) ? store(data) : refuse('Control mouseIcon must be an ICO or CUR file');
}

export interface Bitmap {
	/** Pixels. */
	readonly width: number;
	readonly height: number;
	/** Header with its palette, and rows of pixels. */
	readonly header: Uint8Array;
	readonly pixels: Uint8Array;
}
/** The parts of an uncompressed bitmap file that a metafile can show; undefined for other pictures. */
export function bitmapOf(file: Uint8Array): Bitmap | undefined {
	if (!isBmp(file)) return undefined;
	const view = viewOf(file);
	const offset = view.getUint32(10, true);
	const size = view.getUint32(14, true);
	const [width, height] = [view.getInt32(18, true), Math.abs(view.getInt32(22, true))];
	const bits = view.getUint16(28, true);
	const row = Math.ceil((width * bits) / 32) * 4;
	if (size !== 40 || view.getUint32(30, true) || width < 1 || !height || offset < 54 || offset + row * height > file.length) return undefined;
	return { width, height, header: file.subarray(14, offset), pixels: file.subarray(offset, offset + row * height) };
}
/** Whether a file can stand for the control in a document as it is. */
export const isPreview = (file: Uint8Array): boolean => isJpeg(file) || isEmf(file) || isWmf(file);
