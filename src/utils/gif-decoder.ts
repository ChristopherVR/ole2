/**
 * Decodes the first frame of a GIF file.
 *
 * @module utils/gif-decoder
 */
import { MAX_SAMPLES, type RasterImage } from './raster-image.js';

/** Rows of the four interlaced passes, as [first, step]. */
const PASSES = [[0, 8], [4, 8], [2, 4], [1, 2]] as const;

/** Expand GIF's LZW codes, lowest bit first; undefined when they are damaged or too few. */
function inflateLzw(data: Uint8Array, minimum: number, length: number): Uint8Array | undefined {
	const out = new Uint8Array(length);
	const clear = 1 << minimum;
	const prefix = new Uint16Array(4096), suffix = new Uint8Array(4096), stack = new Uint8Array(4097);
	for (let i = 0; i < clear; i++) suffix[i] = i;
	let size = minimum + 1, next = clear + 2, previous = -1, first = 0, bits = 0, count = 0, at = 0, written = 0;
	while (written < length) {
		while (count < size) {
			if (at >= data.length) return undefined;
			bits |= data[at++]! << count;
			count += 8;
		}
		const code = bits & ((1 << size) - 1);
		bits >>>= size;
		count -= size;
		if (code === clear) {
			size = minimum + 1;
			next = clear + 2;
			previous = -1;
			continue;
		}
		if (code === clear + 1) return undefined;
		if (code > next || (code === next && previous < 0) || (previous < 0 && code >= clear)) return undefined;
		let top = 0, walk = code;
		if (code === next) {
			stack[top++] = first;
			walk = previous;
		}
		while (walk >= clear) {
			stack[top++] = suffix[walk]!;
			walk = prefix[walk]!;
		}
		first = suffix[walk]!;
		stack[top++] = first;
		while (top && written < length) out[written++] = stack[--top]!;
		if (previous >= 0 && next < 4096) {
			prefix[next] = previous;
			suffix[next] = first;
			next++;
			if (next === 1 << size && size < 12) size++;
		}
		previous = code;
	}
	return out;
}

/** The first frame on the logical screen; undefined when the file is damaged or too large. */
export function decodeGif(file: Uint8Array): RasterImage | undefined {
	if (file.length < 13 || !/^GIF8[79]a$/.test(String.fromCharCode(...file.subarray(0, 6)))) return undefined;
	const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
	let width = view.getUint16(6, true), height = view.getUint16(8, true);
	const tableAt = (at: number, flags: number): Uint8Array | undefined => {
		const size = 3 << ((flags & 7) + 1);
		return flags & 0x80 && at + size <= file.length ? file.subarray(at, at + size) : undefined;
	};
	let palette = tableAt(13, file[10]!), at = 13 + (file[10]! & 0x80 ? 3 << ((file[10]! & 7) + 1) : 0);
	let transparent: number | undefined;
	while (at < file.length) {
		const kind = file[at++];
		if (kind === 0x21) {
			if (file[at] === 0xf9 && file[at + 1] === 4 && at + 6 < file.length) transparent = file[at + 2]! & 1 ? file[at + 5] : undefined;
			at++;
			while (at < file.length && file[at]) at += file[at]! + 1;
			at++;
			continue;
		}
		if (kind !== 0x2c || at + 10 > file.length) return undefined;
		const [left, top, w, h] = [0, 2, 4, 6].map((offset) => view.getUint16(at + offset, true)) as [number, number, number, number];
		const flags = file[at + 8]!;
		at += 9;
		if (flags & 0x80) {
			palette = tableAt(at, flags);
			at += 3 << ((flags & 7) + 1);
		}
		const minimum = file[at++]!;
		if (!palette || !w || !h || minimum < 2 || minimum > 8) return undefined;
		// A frame larger than the screen makes the picture larger, as in other readers.
		width = Math.max(width, left + w);
		height = Math.max(height, top + h);
		if (width * height > MAX_SAMPLES) return undefined;
		const parts: Uint8Array[] = [];
		let size = 0;
		while (at < file.length && file[at]) {
			const part = file.subarray(at + 1, at + 1 + file[at]!);
			parts.push(part);
			size += part.length;
			at += file[at]! + 1;
		}
		const codes = new Uint8Array(size);
		parts.reduce((offset, part) => (codes.set(part, offset), offset + part.length), 0);
		const pixels = inflateLzw(codes, minimum, w * h);
		return pixels && place(pixels, { left, top, w, h, interlaced: (flags & 0x40) !== 0 }, width, height, palette, transparent);
	}
	return undefined;
}

interface Frame { left: number; top: number; w: number; h: number; interlaced: boolean }

function place(pixels: Uint8Array, frame: Frame, width: number, height: number, colors: Uint8Array, hidden: number | undefined): RasterImage | undefined {
	const { left, top, w, h } = frame;
	const rows = frame.interlaced
		? PASSES.flatMap(([first, step]) => Array.from({ length: Math.max(0, Math.ceil((h - first) / step)) }, (_, i) => first + i * step))
		: Array.from({ length: h }, (_, i) => i);
	// Every index needs a colour in a PNG.
	const used = pixels.reduce((max, value) => Math.max(max, value), 0) + 1;
	let count = Math.max(colors.length / 3, used, (hidden ?? 0) + 1);
	let transparent = hidden;
	if (w < width || h < height) {
		if (transparent === undefined && count < 256) transparent = count++;
		if (transparent === undefined) {
			// All 256 colours are in use, so the uncovered part needs an alpha channel.
			const samples = new Uint8Array(width * height * 4);
			if (samples.length > MAX_SAMPLES) return undefined;
			rows.forEach((y, row) => {
				for (let x = 0; x < w; x++) {
					const to = ((top + y) * width + left + x) * 4, from = pixels[row * w + x]! * 3;
					samples.set(colors.subarray(from, from + 3), to);
					samples[to + 3] = 255;
				}
			});
			return { width, height, channels: 4, depth: 8, samples };
		}
	}
	const palette = new Uint8Array(count * 3);
	palette.set(colors);
	const samples = new Uint8Array(width * height);
	if (transparent) samples.fill(transparent);
	rows.forEach((y, row) => samples.set(pixels.subarray(row * w, row * w + w), (top + y) * width + left));
	const depth = count <= 2 ? 1 : count <= 4 ? 2 : count <= 16 ? 4 : 8;
	return { width, height, channels: 1, depth, samples, palette, ...(transparent === undefined ? {} : { transparent }) };
}
