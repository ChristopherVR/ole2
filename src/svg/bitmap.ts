/**
 * Pictures inside an SVG document, brought to the place where they are shown.
 *
 * @module svg/bitmap
 */

import { decodeGif } from '../utils/gif-decoder.js';
import { decodeJpeg } from '../utils/jpeg-decoder.js';
import { decodePng } from '../utils/png-decoder.js';
import { apply, boundsOf, invert, type Box, type Matrix } from './geometry.js';

export interface Pixels { readonly width: number; readonly height: number; readonly rgba: Uint8Array }

export function dataAddress(address: string): Uint8Array | undefined {
	const match = /^\s*data:([^,]*),([\s\S]*)$/i.exec(address);
	if (!match) return undefined;
	try {
		const text = /;\s*base64\s*$/i.test(match[1]!) ? atob(match[2]!.replace(/%([\da-f]{2})/gi, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16))).replace(/\s+/g, '')) : decodeURIComponent(match[2]!.replace(/%(?![\da-f]{2})/gi, '%25'));
		return Uint8Array.from(text, (c) => c.charCodeAt(0));
	} catch {
		return undefined;
	}
}

export function decodePicture(file: Uint8Array): Pixels | undefined {
	if (file[0] === 0xff && file[1] === 0xd8) return decodeJpeg(file);
	if (file[0] === 0x89) return decodePng(file);
	const gif = decodeGif(file);
	if (!gif) return undefined;
	const { width, height, samples, channels, palette, transparent, depth } = gif, rgba = new Uint8Array(width * height * 4);
	if (channels === 4) return { width, height, rgba: samples };
	for (let i = 0; i < width * height; i++) {
		const value = samples[i * channels]!;
		for (let c = 0; c < 3; c++) rgba[i * 4 + c] = palette ? (palette[value * 3 + c] ?? 0) : channels === 3 ? samples[i * 3 + c]! : (value * 255) / (2 ** depth - 1);
		rgba[i * 4 + 3] = channels === 2 ? samples[i * 2 + 1]! : palette && value === transparent ? 0 : 255;
	}
	return { width, height, rgba };
}

/** Largest number of pixels that go into the metafile for one picture. */
const LIMIT = 4_000_000;
export interface Placed { readonly pixels: Pixels; readonly bounds: Box; readonly opaque: boolean }
/** The picture as it stands after `matrix`, which takes its unit square to the page. */
export function placePicture(source: Pixels, matrix: Matrix): Placed | undefined {
	const back = invert(matrix), bounds = boundsOf([[0, 0], [1, 0], [1, 1], [0, 1]].map(([x, y]) => apply(matrix, x!, y!)));
	if (!back || !bounds) return undefined;
	const upright = Math.abs(matrix[1]) < 1e-9 && Math.abs(matrix[2]) < 1e-9 && matrix[0] > 0 && matrix[3] > 0, { width, height, rgba } = source;
	let opaque = true;
	for (let i = 3; i < rgba.length && opaque; i += 4) opaque = rgba[i] === 255;
	if (upright && width * height <= LIMIT) return { pixels: source, bounds, opaque };
	const [w, h] = [bounds.right - bounds.left, bounds.bottom - bounds.top];
	// As many pixels as the picture has, or the limit.
	const dense = Math.max((width * Math.hypot(back[0], back[2])), (height * Math.hypot(back[1], back[3]))), scale = Math.min(dense, Math.sqrt(LIMIT / (w * h)));
	const columns = Math.max(1, Math.min(8192, Math.round(w * scale))), rows = Math.max(1, Math.min(8192, Math.round(h * scale))), out = new Uint8Array(columns * rows * 4);
	const [ax, ay, bx, by] = [(back[0] * w * width) / columns, (back[1] * w * height) / columns, (back[2] * h * width) / rows, (back[3] * h * height) / rows];
	// Several samples for each pixel where the picture gets smaller.
	const fine = Math.max(1, Math.min(8, Math.ceil(Math.max(Math.hypot(ax, ay), Math.hypot(bx, by)) - 1e-6))), [left, top] = apply(back, bounds.left, bounds.top);
	for (let y = 0; y < rows; y++)
		for (let x = 0; x < columns; x++) {
			let [r, g, b, a] = [0, 0, 0, 0];
			for (let j = 0; j < fine; j++)
				for (let i = 0; i < fine; i++) {
					const u = x + (i + 0.5) / fine, v = y + (j + 0.5) / fine, sx = Math.floor(left * width + u * ax + v * bx), sy = Math.floor(top * height + u * ay + v * by);
					// The clipping cuts the edge, so what lies just outside takes the nearest pixel.
					const from = (Math.max(0, Math.min(height - 1, sy)) * width + Math.max(0, Math.min(width - 1, sx))) * 4, alpha = rgba[from + 3]!;
					r += rgba[from]! * alpha;
					g += rgba[from + 1]! * alpha;
					b += rgba[from + 2]! * alpha;
					a += alpha;
				}
			const to = (y * columns + x) * 4;
			if (a) { out[to] = Math.round(r / a); out[to + 1] = Math.round(g / a); out[to + 2] = Math.round(b / a); out[to + 3] = Math.round(a / (fine * fine)); }
		}
	return { pixels: { width: columns, height: rows, rgba: out }, bounds, opaque };
}
