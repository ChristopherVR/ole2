/**
 * Decoded pixels between a picture decoder and the PNG encoder.
 *
 * @module utils/raster-image
 */
import { zlibCompress } from './deflate.js';
import { encodePngParts, type PngPartOptions } from './png-encoder.js';

/** Largest number of samples (pixels times channels) a picture is decoded to. */
export const MAX_SAMPLES = 1 << 27;

export interface RasterImage {
	readonly width: number;
	readonly height: number;
	/** 1: grey or palette index, 2: grey and alpha, 3: RGB, 4: RGB and alpha. */
	readonly channels: 1 | 2 | 3 | 4;
	/** Bits of a stored sample: below 8 for one channel only. Samples are not packed. */
	readonly depth: 1 | 2 | 4 | 8;
	/** One byte for each sample, top row first. */
	readonly samples: Uint8Array;
	/** RGB triples; the samples are indexes then. */
	readonly palette?: Uint8Array;
	/** Palette index that is transparent. */
	readonly transparent?: number;
	/** Pixels per metre, horizontally and vertically. */
	readonly density?: readonly [number, number];
}

/** Write decoded pixels as a PNG file, with `after` between the pixels and the end. */
export function encodeRasterPng(image: RasterImage, after: PngPartOptions['after'] = []): Uint8Array {
	const { width, height, channels, depth, samples, palette } = image;
	const header = new Uint8Array(13);
	const view = new DataView(header.buffer);
	view.setUint32(0, width);
	view.setUint32(4, height);
	header[8] = depth;
	header[9] = palette ? 3 : [0, 4, 2, 6][channels - 1]!;
	const line = width * channels, stride = Math.ceil((line * depth) / 8);
	const raw = new Uint8Array((stride + 1) * height);
	// Neighbouring pixels of true colour differ little, so their differences compress better.
	const filter = channels > 1 ? 1 : 0;
	for (let y = 0; y < height; y++) {
		const from = y * line, to = y * (stride + 1);
		raw[to] = filter;
		if (filter)
			for (let x = 0; x < line; x++) raw[to + 1 + x] = samples[from + x]! - (x >= channels ? samples[from + x - channels]! : 0);
		else if (depth === 8) raw.set(samples.subarray(from, from + line), to + 1);
		else for (let x = 0; x < line; x++) raw[to + 1 + ((x * depth) >> 3)]! |= samples[from + x]! << (8 - depth - ((x * depth) & 7));
	}
	let alpha: Uint8Array | undefined;
	if (palette && image.transparent !== undefined) {
		alpha = new Uint8Array(image.transparent + 1).fill(255);
		alpha[image.transparent] = 0;
	}
	let physical: Uint8Array | undefined;
	if (image.density) {
		physical = new Uint8Array(9);
		new DataView(physical.buffer).setUint32(0, image.density[0]);
		new DataView(physical.buffer).setUint32(4, image.density[1]);
		physical[8] = 1;
	}
	return encodePngParts(header, palette, raw, {
		compress: zlibCompress,
		before: [
			...(alpha ? [['tRNS', alpha] as const] : []),
			...(physical ? [['pHYs', physical] as const] : []),
		],
		after,
	});
}
