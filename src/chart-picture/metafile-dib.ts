/**
 * Bitmaps inside metafiles ([MS-WMF] 2.2.2.9), with their colour tables,
 * palettes and run-length encoding.
 *
 * @module chart-picture/metafile-dib
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import type { Pixels } from './bitmap.js';

const CORE = 12;
const MAX_SIDE = 32767;
const MAX_PIXELS = 1 << 24;
/** Values of the `compression` field. */
const RLE8 = 1;
const RLE4 = 2;
const FIELDS = 3;

/** Run-length encoded rows as bytes of one pixel each, bottom row first and padded to four bytes. */
function unpacked(data: Uint8Array, width: number, height: number, small: boolean): Uint8Array {
	const row = (width + 3) & ~3;
	const out = new Uint8Array(row * height);
	let [x, y] = [0, 0];
	const put = (value: number): void => {
		if (x < width && y < height) out[y * row + x] = value;
		x++;
	};
	for (let at = 0; at + 1 < data.length && y < height; ) {
		const [count, value] = [data[at]!, data[at + 1]!];
		at += 2;
		if (count) for (let i = 0; i < count; i++) put(small ? (i & 1 ? value & 15 : value >> 4) : value);
		else if (value === 0) [x, y] = [0, y + 1];
		else if (value === 1) break;
		else if (value === 2) {
			[x, y] = [x + (data[at] ?? 0), y + (data[at + 1] ?? 0)];
			at += 2;
		} else {
			for (let i = 0; i < value; i++) put(small ? (i & 1 ? data[at + (i >> 1)]! & 15 : data[at + (i >> 1)]! >> 4) : data[at + i]!);
			const bytes = small ? (value + 1) >> 1 : value;
			at += bytes + (bytes & 1);
		}
	}
	return out;
}

/**
 * A bitmap from a header and its pixels. `bits` is where the pixels start, 0 for right after the
 * colours. With `palette` the colour table holds places in it instead of colours.
 */
export function bitmapAt(data: Uint8Array, at: number, bits: number, palette?: readonly string[]): Bitmap | undefined {
	const end = data.length;
	if (at + 16 > end) return undefined;
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	const size = view.getUint32(at, true);
	const core = size === CORE;
	if (!core && (size < 40 || size > 124 || at + 40 > end)) return undefined;
	const [width, high] = core ? [view.getUint16(at + 4, true), view.getUint16(at + 6, true)] : [view.getInt32(at + 4, true), view.getInt32(at + 8, true)];
	const height = Math.abs(high);
	const depth = view.getUint16(at + (core ? 10 : 14), true);
	const method = core ? 0 : view.getUint32(at + 16, true);
	const packed = (method === RLE8 && depth === 8) || (method === RLE4 && depth === 4);
	if (width < 1 || !height || width > MAX_SIDE || height > MAX_SIDE || width * height > MAX_PIXELS || ![1, 4, 8, 16, 24, 32].includes(depth) || (method && method !== FIELDS && !packed)) return undefined;
	const masked = method === FIELDS && depth > 8;
	const colors = depth <= 8 ? Math.min(256, (core ? 0 : view.getUint32(at + 32, true)) || 1 << depth) : 0;
	const table = at + size + (masked && size === 40 ? 12 : 0);
	const each = palette ? 2 : core ? 3 : 4;
	const start = bits || table + colors * each;
	const row = Math.ceil((width * depth) / 32) * 4;
	if (table + colors * each > end || (!packed && start + row * height > end) || start >= end) return undefined;
	const header = new Uint8Array(40 + (masked ? 12 : 0) + colors * 4);
	const own = new DataView(header.buffer);
	own.setUint32(0, 40, true);
	own.setInt32(4, width, true);
	own.setInt32(8, height, true);
	own.setUint16(12, 1, true);
	own.setUint16(14, packed ? 8 : depth, true);
	own.setUint32(16, masked ? FIELDS : 0, true);
	own.setUint32(32, colors, true);
	if (masked) header.set(data.subarray(at + 40, at + 52), 40);
	for (let i = 0; i < colors; i++) {
		const to = header.length - (colors - i) * 4;
		if (palette) {
			const rgb = Number.parseInt(palette[view.getUint16(table + i * 2, true) % Math.max(1, palette.length)] ?? '000000', 16);
			own.setUint32(to, rgb, true);
		} else header.set(data.subarray(table + i * each, table + i * each + 3), to);
	}
	let pixels = packed ? unpacked(data.subarray(start), width, height, method === RLE4) : data.subarray(start, start + row * height);
	own.setUint32(20, pixels.length, true);
	if (high < 0 && !packed) {
		pixels = new Uint8Array(row * height);
		for (let y = 0; y < height; y++) pixels.set(data.subarray(start + y * row, start + (y + 1) * row), (height - 1 - y) * row);
	}
	return { width, height, header, pixels };
}
/** Pixels of 32 bits whose fourth byte says how much of them can be seen, and whose colours are multiplied by it. */
export function seeThrough({ width, height, header, pixels }: Bitmap): Pixels | undefined {
	if (header[14] !== 32) return undefined;
	const rgba = new Uint8Array(width * height * 4);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const [from, to] = [((height - 1 - y) * width + x) * 4, (y * width + x) * 4];
			const alpha = pixels[from + 3]!;
			for (let i = 0; i < 3; i++) rgba[to + i] = alpha ? Math.min(255, Math.round((pixels[from + 2 - i]! * 255) / alpha)) : 0;
			rgba[to + 3] = alpha;
		}
	return { width, height, rgba };
}
