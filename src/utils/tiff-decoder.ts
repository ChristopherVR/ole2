/**
 * Decodes the first image of a TIFF 6.0 file: bilevel, grey, palette, RGB and
 * CMYK samples in strips or tiles, uncompressed or with PackBits, LZW, Deflate
 * or fax compression. JPEG data is handed on when it is one whole picture.
 *
 * @module utils/tiff-decoder
 */
import { inflateZlib } from '../doc-inflate.js';
import { decodeCcitt } from './ccitt-decoder.js';
import { MAX_SAMPLES, type RasterImage } from './raster-image.js';

const TAG = {
	width: 256, height: 257, bits: 258, compression: 259, photometric: 262, fillOrder: 266, stripOffsets: 273,
	samples: 277, rowsPerStrip: 278, stripSizes: 279, xResolution: 282, yResolution: 283, planar: 284, t4Options: 292,
	resolutionUnit: 296, predictor: 317, colorMap: 320, tileWidth: 322, tileHeight: 323, tileOffsets: 324, tileSizes: 325,
	extraSamples: 338, sampleFormat: 339, jpegTables: 347,
} as const;
/** Sizes of the field types; a RATIONAL reads as one number. */
const TYPE_SIZE: Readonly<Record<number, number>> = { 1: 1, 3: 2, 4: 4, 5: 8, 7: 1 };
const MAX_ENTRIES = 4096;
const MAX_CHUNKS = 1 << 20;

class TiffError extends Error {}
const fail = (): never => {
	throw new TiffError();
};

type Tags = ReadonlyMap<number, readonly number[]>;

interface TiffFile {
	readonly bytes: Uint8Array;
	readonly little: boolean;
	readonly tags: Tags;
}

export const isTiff = (file: Uint8Array): boolean =>
	file.length >= 8 && ((file[0] === 0x49 && file[1] === 0x49 && file[2] === 42 && file[3] === 0) || (file[0] === 0x4d && file[1] === 0x4d && file[2] === 0 && file[3] === 42));

function readTags(bytes: Uint8Array): TiffFile {
	const little = bytes[0] === 0x49, view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
	const start = view.getUint32(4, little);
	if (start + 2 > bytes.length) fail();
	const count = view.getUint16(start, little), known = new Set<number>(Object.values(TAG)), tags = new Map<number, number[]>();
	if (count > MAX_ENTRIES || start + 2 + count * 12 > bytes.length) fail();
	for (let i = 0; i < count; i++) {
		const at = start + 2 + i * 12, tag = view.getUint16(at, little), type = view.getUint16(at + 2, little), length = view.getUint32(at + 4, little);
		const size = TYPE_SIZE[type];
		if (!known.has(tag) || !size) continue;
		const from = size * length <= 4 ? at + 8 : view.getUint32(at + 8, little);
		if (length > MAX_CHUNKS || from + size * length > bytes.length) fail();
		tags.set(tag, Array.from({ length }, (_, n) => {
			const p = from + n * size;
			if (type === 5) return view.getUint32(p, little) / (view.getUint32(p + 4, little) || 1);
			return size === 1 ? bytes[p]! : size === 2 ? view.getUint16(p, little) : view.getUint32(p, little);
		}));
	}
	return { bytes, little, tags };
}

function unpackBits(data: Uint8Array, length: number): Uint8Array {
	const out = new Uint8Array(length);
	for (let at = 0, to = 0; to < length; ) {
		if (at >= data.length) fail();
		const head = data[at++]!;
		if (head === 128) continue;
		if (head > 128) {
			if (at >= data.length) fail();
			out.fill(data[at++]!, to, to + 257 - head);
			to += 257 - head;
			continue;
		}
		const part = data.subarray(at, at + head + 1);
		if (part.length <= head) fail();
		out.set(part.subarray(0, length - to), to);
		at += head + 1;
		to += head + 1;
	}
	return out;
}

/** TIFF's LZW: highest bit first, and codes grow one entry early. */
function expandLzw(data: Uint8Array, length: number): Uint8Array {
	const out = new Uint8Array(length);
	// Each entry is a range of the output: where it stands and how long it is.
	const starts = new Uint32Array(4096), sizes = new Uint32Array(4096);
	let size = 9, next = 258, bits = 0, count = 0, at = 0, to = 0, previous = -1, previousAt = 0;
	while (to < length) {
		while (count < size) {
			if (at >= data.length) fail();
			bits = ((bits << 8) | data[at++]!) & 0xffffff;
			count += 8;
		}
		const code = (bits >>> (count - size)) & ((1 << size) - 1);
		count -= size;
		if (code === 256) {
			size = 9;
			next = 258;
			previous = -1;
			continue;
		}
		if (code === 257 || code > next || (previous < 0 && code > 255)) fail();
		const begin = to;
		if (previous >= 0 && next < 4096) {
			// The new entry is the previous string and the first byte of this one, which follows it in the output.
			starts[next] = previousAt;
			sizes[next] = begin - previousAt + 1;
			next++;
			if (next === (1 << size) - 1 && size < 12) size++;
		} else if (code === next) fail();
		if (code < 256) out[to++] = code;
		else for (let i = 0, from = starts[code]!; i < sizes[code]! && to < length; i++) out[to++] = out[from + i]!;
		previous = code;
		previousAt = begin;
	}
	return out;
}

const reversed = (data: Uint8Array): Uint8Array =>
	data.map((byte) => {
		let out = 0;
		for (let i = 0; i < 8; i++) out |= ((byte >> i) & 1) << (7 - i);
		return out;
	});

/** Undo horizontal differencing in rows of 8 or 16-bit samples. */
function undoPredictor(data: Uint8Array, stride: number, step: number, depth: number, little: boolean): void {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength), bytes = depth / 8;
	for (let row = 0; row + stride <= data.length; row += stride)
		for (let at = row + step * bytes; at + bytes <= row + stride; at += bytes) {
			if (bytes === 1) data[at]! += data[at - step]!;
			else view.setUint16(at, view.getUint16(at, little) + view.getUint16(at - step * 2, little), little);
		}
}

/** One complete JPEG picture from the only strip or tile. */
function wholeJpeg(data: Uint8Array, tables: readonly number[] | undefined, rgb: boolean): Uint8Array {
	const marked = (bytes: Uint8Array) => bytes[0] === 0xff && bytes[1] === 0xd8;
	if (!marked(data)) fail();
	const shared = new Uint8Array(tables ?? []);
	const inner = shared.length > 4 && marked(shared) ? shared.subarray(2, shared[shared.length - 1] === 0xd9 ? -2 : undefined) : new Uint8Array(0);
	// Without Adobe's marker a reader takes three channels for YCbCr.
	const adobe = rgb ? Uint8Array.of(0xff, 0xee, 0, 14, 0x41, 0x64, 0x6f, 0x62, 0x65, 0, 100, 0, 0, 0, 0, 0) : new Uint8Array(0);
	const out = new Uint8Array(data.length + inner.length + adobe.length);
	out.set([0xff, 0xd8]);
	out.set(adobe, 2);
	out.set(inner, 2 + adobe.length);
	out.set(data.subarray(2), 2 + adobe.length + inner.length);
	return out;
}

function decode(file: TiffFile): RasterImage | { readonly jpeg: Uint8Array } {
	const { bytes, tags, little } = file;
	const one = (tag: number, fallback?: number): number => tags.get(tag)?.[0] ?? fallback ?? fail();
	const width = one(TAG.width), height = one(TAG.height), samples = one(TAG.samples, 1), depths = tags.get(TAG.bits) ?? [1];
	const depth = depths[0]!, compression = one(TAG.compression, 1), photometric = one(TAG.photometric, 0), predictor = one(TAG.predictor, 1);
	const planar = one(TAG.planar, 1) === 2 && samples > 1, format = tags.get(TAG.sampleFormat) ?? [1];
	if (!width || !height || samples < 1 || samples > 8 || width * height * samples > MAX_SAMPLES) fail();
	if (![1, 2, 4, 8, 16].includes(depth) || depths.some((value) => value !== depth) || format.some((value) => value !== 1 && value !== 4)) fail();
	const tiled = tags.has(TAG.tileOffsets);
	const chunkWidth = tiled ? one(TAG.tileWidth) : width;
	const chunkHeight = tiled ? one(TAG.tileHeight) : Math.min(one(TAG.rowsPerStrip, height), height);
	const offsets = tags.get(tiled ? TAG.tileOffsets : TAG.stripOffsets) ?? fail();
	if (!chunkWidth || !chunkHeight) fail();
	const across = Math.ceil(width / chunkWidth), down = Math.ceil(height / chunkHeight), chunks = across * down * (planar ? samples : 1);
	// Some old writers leave out the size of a single uncompressed strip.
	const sizes = tags.get(tiled ? TAG.tileSizes : TAG.stripSizes) ?? (offsets.length === 1 ? [bytes.length - offsets[0]!] : fail());
	if (offsets.length < chunks || sizes.length < chunks) fail();
	const chunk = (i: number): Uint8Array => {
		const start = offsets[i]!, end = start + sizes[i]!;
		return end > bytes.length ? fail() : bytes.subarray(start, end);
	};
	if (compression === 7) {
		if (![1, 2, 6].includes(photometric)) fail();
		if (chunks !== 1 || chunkHeight < height || (tiled && (chunkWidth !== width || chunkHeight !== height)) || depth !== 8) fail();
		return { jpeg: wholeJpeg(chunk(0), tags.get(TAG.jpegTables), photometric === 2) };
	}
	const step = planar ? 1 : samples, stride = Math.ceil((chunkWidth * step * depth) / 8);
	// Tiles can be far larger than the picture and share their data, so the limit covers all of them together.
	if (chunkWidth * step * Math.max(1, depth / 8) * chunkHeight * chunks > MAX_SAMPLES * 2 || (predictor !== 1 && (predictor !== 2 || depth < 8))) fail();
	const pixels = new Uint8Array(width * height * samples);
	for (let i = 0; i < chunks; i++) {
		const plane = planar ? Math.floor(i / (across * down)) : 0, place = i % (across * down);
		const left = (place % across) * chunkWidth, top = Math.floor(place / across) * chunkHeight;
		const rows = tiled ? chunkHeight : Math.min(chunkHeight, height - top), length = stride * rows;
		const data = one(TAG.fillOrder, 1) === 2 ? reversed(chunk(i)) : chunk(i);
		const columns = Math.min(chunkWidth, width - left), visible = Math.min(rows, height - top);
		if (compression >= 2 && compression <= 4) {
			if (depth !== 1 || samples !== 1) fail();
			const t4 = one(TAG.t4Options, 0);
			if (compression === 3 && t4 & 2) fail();
			const dots = decodeCcitt(data, { width: chunkWidth, rows, coding: compression === 2 ? 'rle' : compression === 3 ? 't4' : 't6', twoDimensional: (t4 & 1) !== 0 }) ?? fail();
			for (let y = 0; y < visible; y++) pixels.set(dots.subarray(y * chunkWidth, y * chunkWidth + columns), (top + y) * width + left);
			continue;
		}
		let raw: Uint8Array;
		if (compression === 1) raw = data.length < length ? fail() : predictor === 1 ? data : data.slice(0, length);
		else if (compression === 32773) raw = unpackBits(data, length);
		else if (compression === 5) raw = expandLzw(data, length);
		else if (compression === 8 || compression === 32946) raw = inflateZlib(data, length);
		else return fail();
		if (raw.length < length) fail();
		if (predictor === 2) undoPredictor(raw.subarray(0, length), stride, step, depth, little);
		for (let y = 0; y < visible; y++)
			for (let x = 0, line = y * stride, to = ((top + y) * width + left) * samples + plane; x < columns; x++, to += planar ? samples : 0)
				for (let s = 0; s < step; s++) {
					const n = x * step + s;
					pixels[planar ? to : to++] = depth === 8 ? raw[line + n]! : depth === 16 ? raw[line + n * 2 + (little ? 1 : 0)]! : (raw[line + ((n * depth) >> 3)]! >> (8 - depth - ((n * depth) & 7))) & ((1 << depth) - 1);
				}
	}
	return toRaster(pixels, { width, height, samples, depth, photometric, tags });
}

interface Layout { width: number; height: number; samples: number; depth: number; photometric: number; tags: Tags }

function densityOf(tags: Tags): RasterImage['density'] {
	const unit = tags.get(TAG.resolutionUnit)?.[0] ?? 2, scale = unit === 2 ? 1 / 0.0254 : unit === 3 ? 100 : 0;
	const [x, y] = [TAG.xResolution, TAG.yResolution].map((tag) => Math.round((tags.get(tag)?.[0] ?? 0) * scale)) as [number, number];
	return x > 0 && y > 0 && x < 1e7 && y < 1e7 ? [x, y] : undefined;
}

function toRaster(pixels: Uint8Array, layout: Layout): RasterImage {
	const { width, height, samples, photometric, tags } = layout, depth = Math.min(layout.depth, 8) as RasterImage['depth'];
	const density = densityOf(tags), base = { width, height, ...(density ? { density } : {}) };
	const top = (1 << depth) - 1, count = width * height;
	if (photometric === 3) {
		const map = tags.get(TAG.colorMap) ?? fail(), size = 1 << layout.depth;
		if (samples !== 1 || layout.depth > 8 || map.length < size * 3) fail();
		// Some writers store 8-bit values in the 16-bit colour map.
		const shift = map.some((value) => value > 255) ? 8 : 0;
		const palette = Uint8Array.from({ length: size * 3 }, (_, i) => map[(i % 3) * size + Math.floor(i / 3)]! >> shift);
		return { ...base, channels: 1, depth, samples: pixels, palette };
	}
	const color = photometric === 0 || photometric === 1 ? 1 : photometric === 2 ? 3 : photometric === 5 ? 4 : fail();
	if (samples < color) fail();
	const extra = tags.get(TAG.extraSamples)?.[0] ?? 0;
	const alpha = samples > color && (extra === 1 || extra === 2);
	if (color === 1 && !alpha) {
		if (samples === 1) {
			if (photometric === 0) for (let i = 0; i < count; i++) pixels[i] = top - pixels[i]!;
			return { ...base, channels: 1, depth, samples: pixels };
		}
	}
	const channels = ((color === 1 ? 1 : 3) + (alpha ? 1 : 0)) as RasterImage['channels'], out = new Uint8Array(count * channels);
	const scale = 255 / top;
	for (let i = 0; i < count; i++) {
		const from = i * samples, to = i * channels;
		const value = (n: number): number => pixels[from + n]! * scale;
		const opacity = alpha ? value(color) : 255;
		if (color === 4) for (let c = 0; c < 3; c++) out[to + c] = Math.round(((255 - value(c)) * (255 - value(3))) / 255);
		else for (let c = 0; c < color; c++) {
			const full = photometric === 0 ? 255 - value(c) : value(c);
			// Associated alpha means that the colours are already multiplied by it.
			out[to + c] = extra === 1 && alpha ? (opacity ? Math.min(255, Math.round((full * 255) / opacity)) : 0) : full;
		}
		if (alpha) out[to + channels - 1] = opacity;
	}
	return { ...base, channels, depth: 8, samples: out };
}

/** The first image, or the JPEG picture it holds; undefined when it is damaged, too large or of another kind. */
export function decodeTiff(file: Uint8Array): RasterImage | { readonly jpeg: Uint8Array } | undefined {
	if (!isTiff(file)) return undefined;
	try {
		return decode(readTags(file));
	} catch {
		return undefined;
	}
}
