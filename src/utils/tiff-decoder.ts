/**
 * Decodes the first image of a TIFF 6.0 file: bilevel, grey, palette, RGB,
 * CMYK, YCbCr and Lab samples in strips or tiles, integers up to 32 bits or
 * floating point, uncompressed or with PackBits, LZW, Deflate, fax or JPEG
 * compression. JPEG data is handed on when it is one whole picture.
 *
 * @module utils/tiff-decoder
 */
import { inflateZlib } from '../doc-inflate.js';
import { decodeCcitt } from './ccitt-decoder.js';
import { decodeJpeg } from './jpeg-decoder.js';
import { MAX_SAMPLES, type RasterImage } from './raster-image.js';
import { labToRgb, readRow, srgbByte, undoFloatPredictor, ycbcrToRgb } from './tiff-samples.js';

const TAG = {
	width: 256, height: 257, bits: 258, compression: 259, photometric: 262, fillOrder: 266, stripOffsets: 273,
	samples: 277, rowsPerStrip: 278, stripSizes: 279, xResolution: 282, yResolution: 283, planar: 284, t4Options: 292,
	resolutionUnit: 296, predictor: 317, colorMap: 320, tileWidth: 322, tileHeight: 323, tileOffsets: 324, tileSizes: 325,
	extraSamples: 338, sampleFormat: 339, jpegTables: 347, oldJpegProcess: 512, oldJpegFile: 513, oldJpegSize: 514, oldJpegRestart: 515,
	oldJpegQuant: 519, oldJpegDc: 520, oldJpegAc: 521, luma: 529, subsampling: 530, blackWhite: 532,
} as const;
/** Sizes of the field types; a RATIONAL reads as one number. */
const TYPE_SIZE: Readonly<Record<number, number>> = { 1: 1, 3: 2, 4: 4, 5: 8, 7: 1, 13: 4 };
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

/** TIFF's LZW: highest bit first, and codes grow one entry early. Files from before TIFF 6.0 have the lowest bit first and grow in time. */
function expandLzw(data: Uint8Array, length: number): Uint8Array {
	const out = new Uint8Array(length), old = data[0] === 0 && (data[1]! & 1) === 1;
	// Each entry is a range of the output: where it stands and how long it is.
	const starts = new Uint32Array(4096), sizes = new Uint32Array(4096);
	let size = 9, next = 258, bits = 0, count = 0, at = 0, to = 0, previous = -1, previousAt = 0;
	while (to < length) {
		while (count < size) {
			if (at >= data.length) fail();
			bits = old ? bits | (data[at++]! << count) : ((bits << 8) | data[at++]!) & 0xffffff;
			count += 8;
		}
		const code = (old ? bits : bits >>> (count - size)) & ((1 << size) - 1);
		if (old) bits >>>= size;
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
			if (next === (1 << size) - (old ? 0 : 1) && size < 12) size++;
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

/** Undo horizontal differencing in rows of 8, 16 or 32-bit samples. */
function undoPredictor(data: Uint8Array, stride: number, step: number, depth: number, little: boolean): void {
	const view = new DataView(data.buffer, data.byteOffset, data.byteLength), bytes = depth / 8;
	for (let row = 0; row + stride <= data.length; row += stride)
		for (let at = row + step * bytes; at + bytes <= row + stride; at += bytes) {
			if (bytes === 1) data[at]! += data[at - step]!;
			else if (bytes === 4) view.setUint32(at, view.getUint32(at, little) + view.getUint32(at - step * 4, little), little);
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
	const compression = one(TAG.compression, 1), photometric = one(TAG.photometric, 0), predictor = one(TAG.predictor, 1);
	const planar = one(TAG.planar, 1) === 2 && samples > 1, format = tags.get(TAG.sampleFormat) ?? [1], float = format[0] === 3;
	if (!width || !height || samples < 1 || samples > 8 || width * height * samples > MAX_SAMPLES) fail();
	// Office reads signed integers as if they had no sign, and so does this decoder.
	if (format.some((value) => float ? value !== 3 : value !== 1 && value !== 2 && value !== 4) || depths.some((value) => !(float ? [16, 32, 64].includes(value) && value === depths[0] : value >= 1 && value <= 32))) fail();
	const depth = depths[0]!, bitsOf = Array.from({ length: samples }, (_, i) => depths[i] ?? depths[depths.length - 1]!), even = bitsOf.every((value) => value === depth);
	// Samples of these depths are kept as they are; others are scaled to bytes on reading.
	const kept = !float && even && [1, 2, 4, 8].includes(depth);
	if (planar && !even) fail();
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
	const grid: Grid = { width, height, samples, across, down, chunkWidth, chunkHeight, chunks, tiled, planar };
	if (compression === 6) {
		const picture = oldJpeg(file, grid, chunk);
		return picture instanceof Uint8Array ? { jpeg: picture } : fromJpegs(grid, tags, picture, photometric);
	}
	if (compression === 7) {
		if (![0, 1, 2, 5, 6].includes(photometric) || depth !== 8 || !even) fail();
		const tables = tags.get(TAG.jpegTables);
		if ([1, 2, 6].includes(photometric) && chunks === 1 && chunkHeight >= height && (!tiled || (chunkWidth === width && chunkHeight === height))) return { jpeg: wholeJpeg(chunk(0), tables, photometric === 2) };
		return fromJpegs(grid, tags, (i) => wholeJpeg(chunk(i), tables, false), photometric);
	}
	const step = planar ? 1 : samples, total = planar ? depth : bitsOf.reduce((sum, value) => sum + value, 0);
	const units = photometric === 6 && !planar ? unitsOf(tags) : undefined, stride = units ? Math.ceil(chunkWidth / units[0]) * (units[0] * units[1] + 2) : Math.ceil((chunkWidth * total) / 8);
	// Tiles can be far larger than the picture and share their data, so the limit covers all of them together.
	if (chunkWidth * Math.max(step, total / 8) * chunkHeight * chunks > MAX_SAMPLES * 2 || (units && (depth !== 8 || !even || samples !== 3 || predictor !== 1)) ||
		(predictor !== 1 && (!even || (predictor === 2 ? float || ![8, 16, 32].includes(depth) : predictor !== 3 || !float)))) fail();
	const pixels = new Uint8Array(width * height * samples);
	const colors = photometric <= 2 ? Math.min(samples, photometric === 2 ? 3 : 1) : 0;
	const row = kept ? undefined : new Uint8Array(chunkWidth * step);
	for (let i = 0; i < chunks; i++) {
		const plane = planar ? Math.floor(i / (across * down)) : 0, place = i % (across * down);
		const left = (place % across) * chunkWidth, top = Math.floor(place / across) * chunkHeight;
		const rows = tiled ? chunkHeight : Math.min(chunkHeight, height - top), length = stride * (units ? Math.ceil(rows / units[1]) : rows);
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
		if (predictor === 3) undoFloatPredictor((raw = raw === data ? raw.slice(0, length) : raw.subarray(0, length)), stride, step, depth, little);
		if (units) {
			spreadUnits(raw, stride, units, columns, visible, (x, y, s, value) => { pixels[((top + y) * width + left + x) * 3 + s] = value; });
			continue;
		}
		if (row) {
			// Floating point is light; what is not a colour, such as opacity, is a share.
			const convert = (value: number, s: number): number => { const share = photometric === 0 && s === 0 && !plane ? 1 - value : value; return s + plane < colors ? srgbByte(share) : Math.round((share > 0 ? Math.min(1, share) : 0) * 255); };
			for (let y = 0; y < visible; y++) {
				readRow(raw, y * stride, columns * step, { depths: planar ? [depth] : bitsOf, float, little, convert }, row);
				if (!planar) pixels.set(row.subarray(0, columns * step), ((top + y) * width + left) * samples);
				else for (let x = 0; x < columns; x++) pixels[((top + y) * width + left + x) * samples + plane] = row[x]!;
			}
			continue;
		}
		for (let y = 0; y < visible; y++)
			for (let x = 0, line = y * stride, to = ((top + y) * width + left) * samples + plane; x < columns; x++, to += planar ? samples : 0)
				for (let s = 0; s < step; s++) {
					const n = x * step + s;
					pixels[planar ? to : to++] = depth === 8 ? raw[line + n]! : (raw[line + ((n * depth) >> 3)]! >> (8 - depth - ((n * depth) & 7))) & ((1 << depth) - 1);
				}
	}
	// The conversion of floats has turned white-is-zero around already.
	return toRaster(pixels, { width, height, samples, depth: kept ? depth : 8, photometric: float && photometric === 0 ? 1 : photometric, tags, palette: kept });
}

/** Where strips or tiles are in the picture. */
interface Grid {
	readonly width: number; readonly height: number; readonly samples: number; readonly across: number; readonly down: number; readonly chunkWidth: number; readonly chunkHeight: number;
	readonly chunks: number; readonly tiled: boolean; readonly planar: boolean;
}

/** Pixels that share their colour differences, across and down. */
function unitsOf(tags: Tags): readonly [number, number] {
	const [across, down] = tags.get(TAG.subsampling) ?? [2, 2];
	return [1, 2, 4].includes(across!) && [1, 2, 4].includes(down!) ? [across!, down!] : fail();
}
/** Stored units hold their luma samples, then one of each colour difference. */
function spreadUnits(raw: Uint8Array, stride: number, [across, down]: readonly [number, number], columns: number, rows: number, put: (x: number, y: number, s: number, value: number) => void): void {
	const size = across * down + 2;
	for (let y = 0; y < rows; y++)
		for (let x = 0; x < columns; x++) {
			const unit = Math.floor(y / down) * stride + Math.floor(x / across) * size;
			put(x, y, 0, raw[unit + (y % down) * across + (x % across)]!);
			put(x, y, 1, raw[unit + size - 2]!);
			put(x, y, 2, raw[unit + size - 1]!);
		}
}

/** Width and height that the frame header of a JPEG states. */
function jpegSize(data: Uint8Array): readonly [number, number] {
	for (let at = 2; at + 9 < data.length && data[at] === 0xff; at += 2 + ((data[at + 2]! << 8) | data[at + 3]!)) {
		const marker = data[at + 1]!;
		if (marker >= 0xc0 && marker <= 0xc2) return [(data[at + 7]! << 8) | data[at + 8]!, (data[at + 5]! << 8) | data[at + 6]!];
	}
	return fail();
}

/** A picture from several JPEG pictures, or from one that is not in the colours of a JPEG file. */
function fromJpegs(grid: Grid, tags: Tags, piece: (i: number) => Uint8Array, photometric: number): RasterImage {
	const { width, height, samples, across, down, chunkWidth, chunkHeight, chunks, tiled, planar } = grid, channels = planar ? samples : samples === 1 ? 1 : 3;
	if (chunkWidth * Math.min(chunkHeight, tiled ? chunkHeight : height) * chunks > MAX_SAMPLES || (!planar && samples !== (photometric === 5 ? 4 : photometric < 2 ? 1 : 3))) fail();
	const pixels = new Uint8Array(width * height * channels);
	for (let i = 0; i < chunks; i++) {
		const plane = planar ? Math.floor(i / (across * down)) : 0, place = i % (across * down), left = (place % across) * chunkWidth, top = Math.floor(place / across) * chunkHeight;
		const columns = Math.min(chunkWidth, width - left), rows = Math.min(chunkHeight, height - top);
		const data = piece(i), [wide, high] = jpegSize(data);
		// A small piece can claim to be a huge picture, and there can be many of them.
		if (wide > chunkWidth + 64 || high > chunkHeight + 64) fail();
		const image = decodeJpeg(data, photometric === 6 ? 'ycc' : photometric === 5 ? 'cmyk' : 'rgb') ?? fail();
		// The last strip may be stored in full height, and a tile always is.
		if (image.width < columns || image.height < rows) fail();
		for (let y = 0; y < rows; y++)
			for (let x = 0; x < columns; x++) {
				const from = (y * image.width + x) * 4, to = ((top + y) * width + left + x) * channels;
				if (channels === 1 || planar) pixels[to + plane] = image.rgba[from]!;
				else for (let c = 0; c < 3; c++) pixels[to + c] = image.rgba[from + c]!;
			}
	}
	return toRaster(pixels, { width, height, samples: channels, depth: 8, photometric: planar || channels === 1 ? photometric : 2, tags });
}

/** JPEG data as TIFF 6.0 first had it: a whole file somewhere, or tables here and there around bare scans. */
function oldJpeg({ bytes, tags }: TiffFile, grid: Grid, chunk: (i: number) => Uint8Array): Uint8Array | ((i: number) => Uint8Array) {
	const { width, height, samples, chunkWidth, chunkHeight, chunks, tiled, planar } = grid, start = tags.get(TAG.oldJpegFile)?.[0], one = (tag: number, fallback: number): number => tags.get(tag)?.[0] ?? fallback;
	if (planar || (samples !== 1 && samples !== 3)) fail();
	if (start) {
		const file = bytes.subarray(start, Math.min(bytes.length, start + one(TAG.oldJpegSize, bytes.length - start))), marked = file[0] === 0xff && file[1] === 0xd8 ? file : new Uint8Array(0);
		for (const candidate of [marked, ...(chunks === 1 ? [joined(marked[marked.length - 2] === 0xff && marked[marked.length - 1] === 0xd9 ? marked.subarray(0, -2) : marked, chunk(0))] : [])]) {
			const image = candidate.length ? decodeJpeg(candidate) : undefined;
			if (image?.width === width && image.height === height) return new Uint8Array(candidate);
		}
	}
	const table = (at: number | undefined, size: number): Uint8Array => at === undefined || at + size > bytes.length ? fail() : bytes.subarray(at, at + size);
	const codes = (at: number | undefined): Uint8Array => { const counts = table(at, 16); return table(at, 16 + counts.reduce((sum, value) => sum + value, 0)); };
	if (one(TAG.oldJpegProcess, 1) !== 1) fail();
	const channels = Array.from({ length: samples }, (_, i) => i), [across, down] = samples === 3 ? unitsOf(tags) : [1, 1], restart = one(TAG.oldJpegRestart, 0);
	const segment = (marker: number, ...parts: ArrayLike<number>[]): Uint8Array => { const body = joined(...parts), size = body.length + 2; return joined([0xff, marker, size >> 8, size & 255], body); };
	const tables = joined(...channels.map((i) => segment(0xdb, [i], table(tags.get(TAG.oldJpegQuant)?.[i], 64))), ...channels.flatMap((i) => [segment(0xc4, [i], codes(tags.get(TAG.oldJpegDc)?.[i])), segment(0xc4, [0x10 | i], codes(tags.get(TAG.oldJpegAc)?.[i]))]));
	return (i) => {
		const rows = tiled ? chunkHeight : Math.min(chunkHeight, height - (i % grid.down) * chunkHeight);
		return joined([0xff, 0xd8], tables, segment(0xc0, [8, rows >> 8, rows & 255, chunkWidth >> 8, chunkWidth & 255, samples], ...channels.map((c) => [c + 1, c ? 0x11 : (across << 4) | down, c])),
			restart ? segment(0xdd, [restart >> 8, restart & 255]) : [], segment(0xda, [samples], ...channels.map((c) => [c + 1, (c << 4) | c]), [0, 63, 0]), chunk(i), [0xff, 0xd9]);
	};
}
function joined(...parts: ArrayLike<number>[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
	let at = 0;
	for (const part of parts) { out.set(part, at); at += part.length; }
	return out;
}

interface Layout { width: number; height: number; samples: number; depth: number; photometric: number; tags: Tags; palette?: boolean }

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
		if (layout.palette === false || map.length < size * 3) fail();
		// Further samples of a pixel have no colour; Office does not take them for opacity here.
		const indexes = samples === 1 ? pixels : pixels.filter((_, i) => i % samples === 0);
		// Some writers store 8-bit values in the 16-bit colour map.
		const shift = map.some((value) => value > 255) ? 8 : 0;
		const palette = Uint8Array.from({ length: size * 3 }, (_, i) => map[(i % 3) * size + Math.floor(i / 3)]! >> shift);
		return { ...base, channels: 1, depth, samples: indexes, palette };
	}
	if (photometric === 6) {
		if (samples !== 3) fail();
		ycbcrToRgb(pixels, 3, { luma: tags.get(TAG.luma) ?? [0.299, 0.587, 0.114], range: tags.get(TAG.blackWhite) ?? [0, 255, 128, 255, 128, 255] });
		return { ...base, channels: 3, depth: 8, samples: pixels };
	}
	if (photometric === 8 || photometric === 9) {
		if (samples !== 1 && samples !== 3) fail();
		const out = new Uint8Array(count * 3);
		// CIELab has signed colour channels; ICCLab stores them with 128 added.
		const channel = (value: number): number => (photometric === 9 ? value - 128 : (value << 24) >> 24);
		for (let i = 0; i < count; i++) out.set(labToRgb((pixels[i * samples]! * 100) / 255, samples === 1 ? 0 : channel(pixels[i * 3 + 1]!), samples === 1 ? 0 : channel(pixels[i * 3 + 2]!)), i * 3);
		return { ...base, channels: 3, depth: 8, samples: out };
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
