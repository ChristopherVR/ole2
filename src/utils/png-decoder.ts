/**
 * Decodes a PNG file into RGBA pixels, for formats that store other bitmaps.
 *
 * @module png-decoder
 */
import { inflateZlib } from '../doc-inflate.js';
import { decodePngDimensions } from './png-encoder.js';

const MAX_PIXELS = 1 << 25;
/** Channels of each colour type. */
const CHANNELS: Readonly<Record<number, number>> = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
/** Offsets and steps of the seven interlaced passes. */
const PASSES = [
	[0, 0, 8, 8],
	[4, 0, 8, 8],
	[0, 4, 4, 8],
	[2, 0, 4, 4],
	[0, 2, 2, 4],
	[1, 0, 2, 2],
	[0, 1, 1, 2],
] as const;

export interface PngPixels {
	readonly width: number;
	readonly height: number;
	/** Four bytes for each pixel, top row first. */
	readonly rgba: Uint8Array;
}

function unfilter(raw: Uint8Array, start: number, stride: number, rows: number, step: number): void {
	for (let y = 0; y < rows; y++) {
		const at = start + y * (stride + 1);
		const filter = raw[at]!;
		const above = y ? at - stride - 1 : -1;
		for (let x = 1; x <= stride; x++) {
			const left = x > step ? raw[at + x - step]! : 0;
			const up = above < 0 ? 0 : raw[above + x]!;
			let add = 0;
			if (filter === 1) add = left;
			else if (filter === 2) add = up;
			else if (filter === 3) add = (left + up) >> 1;
			else if (filter === 4) {
				const corner = above >= 0 && x > step ? raw[above + x - step]! : 0;
				const [a, b, c] = [Math.abs(up - corner), Math.abs(left - corner), Math.abs(left + up - 2 * corner)];
				add = a <= b && a <= c ? left : b <= c ? up : corner;
			}
			raw[at + x] = raw[at + x]! + add;
		}
	}
}

/** Pixels of a PNG file; undefined when it is damaged or too large. */
export function decodePng(png: Uint8Array): PngPixels | undefined {
	const size = decodePngDimensions(png);
	if (!size || png.length < 33) return undefined;
	const { width, height } = size;
	const [depth, type, , , interlace] = png.subarray(24, 29) as unknown as [number, number, number, number, number];
	const channels = CHANNELS[type];
	if (!width || !height || width * height > MAX_PIXELS || !channels || ![1, 2, 4, 8, 16].includes(depth) || interlace > 1) return undefined;
	if ((depth < 8 && channels > 1) || (type === 3 && depth > 8)) return undefined;
	const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
	const parts: Uint8Array[] = [];
	let palette: Uint8Array = new Uint8Array(0);
	let clear: Uint8Array | undefined;
	for (let at = 8; at + 12 <= png.length; ) {
		const length = view.getUint32(at);
		if (length > png.length - at - 12) break;
		const name = String.fromCharCode(...png.subarray(at + 4, at + 8));
		const data = png.subarray(at + 8, at + 8 + length);
		if (name === 'IDAT') parts.push(data);
		else if (name === 'PLTE') palette = data;
		else if (name === 'tRNS') clear = data;
		else if (name === 'IEND') break;
		at += length + 12;
	}
	const bits = channels * depth;
	const passes = (interlace ? PASSES : [[0, 0, 1, 1] as const]).map(([x, y, dx, dy]) => {
		const [w, h] = [Math.ceil((width - x) / dx), Math.ceil((height - y) / dy)];
		return { x, y, dx, dy, w: Math.max(0, w), h: w > 0 ? Math.max(0, h) : 0, stride: Math.ceil((Math.max(0, w) * bits) / 8) };
	});
	const total = passes.reduce((sum, { stride, h }) => sum + (stride + 1) * h, 0);
	const packed = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	parts.reduce((at, part) => (packed.set(part, at), at + part.length), 0);
	let raw: Uint8Array;
	try {
		raw = inflateZlib(packed, total);
	} catch {
		return undefined;
	}
	if (raw.length < total) return undefined;
	const rgba = new Uint8Array(width * height * 4);
	const bytes = depth === 16 ? 2 : 1;
	const scale = type === 3 ? 1 : depth < 8 ? 255 / (2 ** depth - 1) : 1;
	let start = 0;
	for (const { x, y, dx, dy, w, h, stride } of passes) {
		unfilter(raw, start, stride, h, Math.max(1, bits >> 3));
		for (let row = 0; row < h; row++) {
			const line = start + row * (stride + 1) + 1;
			for (let col = 0; col < w; col++) {
				const sample = (channel: number): number =>
					depth < 8
						? (raw[line + ((col * depth) >> 3)]! >> (8 - depth - ((col * depth) & 7))) & (2 ** depth - 1)
						: raw[line + (col * channels + channel) * bytes]!;
				const full = (channel: number): number =>
					depth === 16 ? (sample(channel) << 8) | raw[line + (col * channels + channel) * 2 + 1]! : sample(channel);
				const to = ((y + row * dy) * width + x + col * dx) * 4;
				if (type === 3) {
					const index = sample(0);
					for (let i = 0; i < 3; i++) rgba[to + i] = palette[index * 3 + i] ?? 0;
					rgba[to + 3] = clear?.[index] ?? 255;
					continue;
				}
				const color = channels > 2 ? 3 : 1;
				for (let i = 0; i < 3; i++) rgba[to + i] = sample(color === 3 ? i : 0) * scale;
				if (channels === 2 || channels === 4) rgba[to + 3] = sample(channels - 1);
				else {
					// One colour may stand for transparent pixels.
					const hidden = clear && clear.length >= color * 2 && Array.from({ length: color }, (_, i) => (clear![i * 2]! << 8) | clear![i * 2 + 1]!).every((value, i) => value === full(i));
					rgba[to + 3] = hidden ? 0 : 255;
				}
			}
		}
		start += (stride + 1) * h;
	}
	return { width, height, rgba };
}
