/**
 * Decodes JPEG files, for pictures that have to become bitmaps of a metafile:
 * Huffman-coded ones of 8 bits per sample, sequential or progressive, in grey,
 * YCbCr, RGB, CMYK or YCCK. Lossless, arithmetic-coded and 12-bit files are
 * not decoded, and a colour profile is not applied.
 *
 * @module utils/jpeg-decoder
 */

const MAX_PIXELS = 1 << 26;
/** Blocks of 8 by 8 samples decoded over all scans; a hostile file repeats scans of a large picture. */
const MAX_BLOCK_VISITS = 1 << 25;
const MAX_SCANS = 1000;

const ZIGZAG = Uint8Array.from([
	0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20, 13, 6, 7, 14, 21, 28,
	35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59, 52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
]);
/** `COSINES[x * 8 + u]`: share of frequency `u` in sample `x`. */
const COSINES = Float64Array.from({ length: 64 }, (_, i) => {
	const [x, u] = [i >> 3, i & 7];
	return (Math.cos(((2 * x + 1) * u * Math.PI) / 16) * (u ? 1 : Math.SQRT1_2)) / 2;
});

/** Codes by length: the first code of each, the last one, and where their values start. */
interface Huffman {
	first: Int32Array;
	last: Int32Array;
	start: Int32Array;
	values: Uint8Array;
}
interface Component {
	id: number;
	/** Blocks across and down in one unit of an interleaved scan. */
	h: number;
	v: number;
	quant: number;
	/** Blocks that hold samples, and blocks that are stored in a row. */
	wide: number;
	high: number;
	stride: number;
	blocks: Int16Array;
	dc?: Huffman | undefined;
	ac?: Huffman | undefined;
	predicted: number;
}

class Damaged extends Error {}
/** The data ended or a marker came; what was decoded so far is kept. */
class Ended extends Error {}

class Bits {
	#held = 0;
	#count = 0;
	constructor(
		readonly data: Uint8Array,
		public at: number,
	) {}
	bit(): number {
		if (!this.#count) {
			const byte = this.data[this.at];
			if (byte === undefined) throw new Ended();
			if (byte === 0xff) {
				if (this.data[this.at + 1] !== 0) throw new Ended();
				this.at++;
			}
			this.at++;
			this.#held = byte;
			this.#count = 8;
		}
		return (this.#held >> --this.#count) & 1;
	}
	bits(count: number): number {
		let value = 0;
		while (count-- > 0) value = (value << 1) | this.bit();
		return value;
	}
	/** A number of `count` bits whose first bit tells its sign. */
	signed(count: number): number {
		if (!count) return 0;
		const value = this.bits(count);
		return value < 1 << (count - 1) ? value - (1 << count) + 1 : value;
	}
	symbol({ first, last, start, values }: Huffman): number {
		let code = 0;
		for (let length = 1; length <= 16; length++) {
			code = (code << 1) | this.bit();
			if (code <= last[length]!) return values[start[length]! + code - first[length]!] ?? 0;
		}
		throw new Damaged();
	}
	/** Skip to a restart marker; false when there is none. */
	restart(): boolean {
		this.#count = 0;
		while (this.data[this.at] === 0xff && this.data[this.at + 1] === 0xff) this.at++;
		const marker = this.data[this.at] === 0xff ? this.data[this.at + 1]! : 0;
		if (marker < 0xd0 || marker > 0xd7) return false;
		this.at += 2;
		return true;
	}
}

function huffman(data: Uint8Array): { table: Huffman; size: number } {
	const [first, last, start] = [new Int32Array(17), new Int32Array(17).fill(-1), new Int32Array(17)];
	let [code, total] = [0, 0];
	for (let length = 1; length <= 16; length++) {
		const count = data[length - 1]!;
		first[length] = code;
		start[length] = total;
		if (count) last[length] = code + count - 1;
		code = (code + count) << 1;
		total += count;
	}
	if (total > 256 || data.length < 16 + total) throw new Damaged();
	return { table: { first, last, start, values: data.slice(16, 16 + total) }, size: 16 + total };
}

interface Scan {
	from: number;
	to: number;
	/** Bit positions of the previous and of this pass of a progressive file. */
	high: number;
	low: number;
	progressive: boolean;
}

/** Decodes the coefficients of the blocks of one scan. */
class ScanReader {
	/** Blocks still to come without new coefficients. */
	#skip = 0;
	constructor(
		readonly bits: Bits,
		readonly scan: Scan,
	) {}
	reset(): void {
		this.#skip = 0;
	}
	block(part: Component, at: number): void {
		const { scan, bits } = this;
		if (!scan.progressive) {
			this.#dc(part, at);
			this.#spectrum(part, at, 1, 63);
		} else if (scan.from === 0) {
			if (!scan.high) this.#dc(part, at);
			else if (bits.bit()) part.blocks[at]! |= 1 << scan.low;
		} else if (!scan.high) this.#spectrum(part, at, scan.from, scan.to);
		else this.#refine(part, at);
	}
	#dc(part: Component, at: number): void {
		if (!part.dc) throw new Damaged();
		const size = this.bits.symbol(part.dc);
		if (size > 15) throw new Damaged();
		part.predicted += this.bits.signed(size);
		part.blocks[at] = part.predicted * (1 << this.scan.low);
	}
	#spectrum(part: Component, at: number, from: number, to: number): void {
		if (this.#skip) {
			this.#skip--;
			return;
		}
		if (!part.ac) throw new Damaged();
		for (let k = from; k <= to; k++) {
			const symbol = this.bits.symbol(part.ac);
			const [zeros, size] = [symbol >> 4, symbol & 15];
			if (size) {
				k += zeros;
				if (k > 63) throw new Damaged();
				part.blocks[at + ZIGZAG[k]!] = this.bits.signed(size) * (1 << this.scan.low);
			} else if (zeros === 15) k += 15;
			else {
				if (zeros) this.#skip = (1 << zeros) - 1 + this.bits.bits(zeros);
				return;
			}
		}
	}
	/** One more bit of the coefficients that are known, and new ones of one unit. */
	#refine(part: Component, at: number): void {
		const { bits, scan } = this;
		const { blocks } = part;
		if (!part.ac) throw new Damaged();
		const unit = 1 << scan.low;
		const more = (index: number): void => {
			const value = blocks[index]!;
			if (bits.bit() && !(Math.abs(value) & unit)) blocks[index] = value + (value > 0 ? unit : -unit);
		};
		let k = scan.from;
		if (!this.#skip)
			for (; k <= scan.to; k++) {
				const symbol = bits.symbol(part.ac);
				let zeros = symbol >> 4;
				const size = symbol & 15;
				if (size > 1) throw new Damaged();
				if (!size && zeros < 15) {
					this.#skip = (1 << zeros) + (zeros ? bits.bits(zeros) : 0);
					break;
				}
				const fresh = size ? (bits.bit() ? unit : -unit) : 0;
				for (; k <= scan.to; k++) {
					const index = at + ZIGZAG[k]!;
					if (blocks[index]) more(index);
					else if (zeros-- === 0) {
						if (fresh) blocks[index] = fresh;
						break;
					}
				}
			}
		if (!this.#skip) return;
		for (; k <= scan.to; k++) {
			const index = at + ZIGZAG[k]!;
			if (blocks[index]) more(index);
		}
		this.#skip--;
	}
}

/** The samples of a component, `stride * 8` in a row. */
function samplesOf({ blocks, stride, high }: Component, quant: Uint16Array): Uint8ClampedArray {
	const row = stride * 8;
	const out = new Uint8ClampedArray(row * high * 8);
	const half = new Float64Array(64);
	for (let y = 0; y < high; y++)
		for (let x = 0; x < stride; x++) {
			const at = (y * stride + x) * 64;
			const to = y * 8 * row + x * 8;
			let flat = true;
			for (let i = 1; i < 64 && flat; i++) flat = !blocks[at + i];
			if (flat) {
				const value = (blocks[at]! * quant[0]!) / 8 + 128;
				for (let i = 0; i < 8; i++) out.fill(value, to + i * row, to + i * row + 8);
				continue;
			}
			for (let v = 0; v < 8; v++)
				for (let i = 0; i < 8; i++) {
					let sum = 0;
					for (let u = 0; u < 8; u++) sum += blocks[at + v * 8 + u]! * quant[v * 8 + u]! * COSINES[i * 8 + u]!;
					half[v * 8 + i] = sum;
				}
			for (let j = 0; j < 8; j++)
				for (let i = 0; i < 8; i++) {
					let sum = 128;
					for (let v = 0; v < 8; v++) sum += half[v * 8 + i]! * COSINES[j * 8 + v]!;
					out[to + j * row + i] = sum;
				}
		}
	return out;
}

/**
 * Pixels of four bytes, top row first. Undefined for damaged files and kinds
 * that are not decoded. `color` says what the channels are where the file
 * around the picture tells that, as in a TIFF.
 */
export function decodeJpeg(data: Uint8Array, color?: 'ycc' | 'rgb' | 'cmyk'): { width: number; height: number; rgba: Uint8Array } | undefined {
	try {
		return decode(data, color);
	} catch (error) {
		if (error instanceof Damaged || error instanceof RangeError) return undefined;
		throw error;
	}
}

function decode(data: Uint8Array, color?: 'ycc' | 'rgb' | 'cmyk'): { width: number; height: number; rgba: Uint8Array } | undefined {
	if (data[0] !== 0xff || data[1] !== 0xd8) return undefined;
	const u16 = (at: number): number => ((data[at] ?? 0) << 8) | (data[at + 1] ?? 0);
	const quants: (Uint16Array | undefined)[] = [];
	const tables: { dc: Huffman[]; ac: Huffman[] } = { dc: [], ac: [] };
	let parts: Component[] = [];
	let [width, height, unitsWide, unitsHigh, interval, scans, visits] = [0, 0, 0, 0, 0, 0, 0];
	let progressive = false;
	let transform: number | undefined;
	let at = 2;
	while (at + 4 <= data.length) {
		if (data[at] !== 0xff) {
			at++;
			continue;
		}
		const marker = data[at + 1]!;
		if (marker === 0xff) {
			at++;
			continue;
		}
		if (marker === 0xd9) break;
		if (marker === 0 || marker === 1 || (marker >= 0xd0 && marker <= 0xd8)) {
			at += 2;
			continue;
		}
		const end = at + 2 + u16(at + 2);
		if (end < at + 4 || end > data.length) break;
		const body = data.subarray(at + 4, end);
		at = end;
		if (marker === 0xdb)
			for (let i = 0; i < body.length; ) {
				const wide = body[i]! >> 4;
				const table = new Uint16Array(64);
				if (body.length < i + 1 + 64 * (wide ? 2 : 1)) throw new Damaged();
				for (let k = 0; k < 64; k++) table[ZIGZAG[k]!] = wide ? (body[i + 1 + k * 2]! << 8) | body[i + 2 + k * 2]! : body[i + 1 + k]!;
				quants[body[i]! & 15] = table;
				i += 1 + 64 * (wide ? 2 : 1);
			}
		else if (marker === 0xc4)
			for (let i = 0; i + 17 <= body.length; ) {
				const { table, size } = huffman(body.subarray(i + 1));
				(body[i]! >> 4 ? tables.ac : tables.dc)[body[i]! & 15] = table;
				i += 1 + size;
			}
		else if (marker === 0xdd) interval = body.length >= 2 ? (body[0]! << 8) | body[1]! : 0;
		else if (marker === 0xee && String.fromCharCode(...body.subarray(0, 5)) === 'Adobe') transform = body[11];
		else if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc8 && marker !== 0xcc) {
			// Only one frame of 8 bits, sequential or progressive, with Huffman codes.
			if (marker > 0xc2 || parts.length || body.length < 6 || body[0] !== 8) return undefined;
			progressive = marker === 0xc2;
			[height, width] = [(body[1]! << 8) | body[2]!, (body[3]! << 8) | body[4]!];
			const count = body[5]!;
			if (!width || !height || width * height > MAX_PIXELS || ![1, 3, 4].includes(count) || body.length < 6 + count * 3) return undefined;
			parts = Array.from({ length: count }, (_, i) => ({ id: body[6 + i * 3]!, h: body[7 + i * 3]! >> 4, v: body[7 + i * 3]! & 15, quant: body[8 + i * 3]!, wide: 0, high: 0, stride: 0, blocks: new Int16Array(), predicted: 0 }));
			if (parts.some(({ h, v }) => h < 1 || h > 4 || v < 1 || v > 4)) throw new Damaged();
			const [h, v] = [Math.max(...parts.map((part) => part.h)), Math.max(...parts.map((part) => part.v))];
			[unitsWide, unitsHigh] = [Math.ceil(width / (8 * h)), Math.ceil(height / (8 * v))];
			for (const part of parts) {
				part.wide = Math.ceil((width * part.h) / (8 * h));
				part.high = unitsHigh * part.v;
				part.stride = unitsWide * part.h;
				part.blocks = new Int16Array(part.stride * part.high * 64);
			}
		} else if (marker === 0xda) {
			const count = body[0] ?? 0;
			if (!parts.length || body.length < 4 + count * 2 || ++scans > MAX_SCANS) throw new Damaged();
			const chosen = Array.from({ length: count }, (_, i) => {
				const part = parts.find(({ id }) => id === body[1 + i * 2]);
				if (!part) throw new Damaged();
				part.dc = tables.dc[body[2 + i * 2]! >> 4];
				part.ac = tables.ac[body[2 + i * 2]! & 15];
				return part;
			});
			const last = body.subarray(1 + count * 2);
			const scan: Scan = progressive ? { from: last[0]!, to: last[1]!, high: last[2]! >> 4, low: last[2]! & 15, progressive } : { from: 0, to: 63, high: 0, low: 0, progressive };
			if (!count || scan.to > 63 || scan.from > scan.to || scan.low > 13 || (progressive && scan.from > 0 && count > 1)) throw new Damaged();
			// A scan of one component leaves out the blocks that only fill up units.
			const [alone] = chosen;
			const down = count === 1 ? Math.ceil((height * alone!.v) / (8 * Math.max(...parts.map(({ v }) => v)))) : unitsHigh;
			const across = count === 1 ? alone!.wide : unitsWide;
			visits += across * down * chosen.reduce((sum, { h, v }) => sum + (count === 1 ? 1 : h * v), 0);
			if (visits > MAX_BLOCK_VISITS) throw new Damaged();
			const bits = new Bits(data, end);
			const reader = new ScanReader(bits, scan);
			for (const part of chosen) part.predicted = 0;
			try {
				for (let unit = 0; unit < across * down; unit++) {
					if (interval && unit && unit % interval === 0) {
						if (!bits.restart()) break;
						reader.reset();
						for (const part of chosen) part.predicted = 0;
					}
					const [x, y] = [unit % across, Math.floor(unit / across)];
					if (count === 1) reader.block(alone!, (y * alone!.stride + x) * 64);
					else for (const part of chosen) for (let j = 0; j < part.v; j++) for (let i = 0; i < part.h; i++) reader.block(part, ((y * part.v + j) * part.stride + x * part.h + i) * 64);
				}
			} catch (error) {
				if (!(error instanceof Ended)) throw error;
			}
			at = bits.at;
		}
	}
	if (!scans) return undefined;
	const planes = parts.map((part) => {
		const quant = quants[part.quant];
		if (!quant) throw new Damaged();
		return samplesOf(part, quant);
	});
	return { width, height, rgba: pixelsOf(parts, planes, width, height, color ? { ycc: 1, rgb: 0, cmyk: undefined }[color] : transform) };
}

function pixelsOf(parts: readonly Component[], planes: readonly Uint8ClampedArray[], width: number, height: number, transform: number | undefined): Uint8Array {
	const out = new Uint8ClampedArray(width * height * 4);
	const [h, v] = [Math.max(...parts.map((part) => part.h)), Math.max(...parts.map((part) => part.v))];
	const rgbNames = parts.map(({ id }) => String.fromCharCode(id)).join('') === 'RGB';
	const coded = parts.length === 3 ? (transform === undefined ? !rgbNames : transform !== 0) : parts.length === 4 && transform === 2;
	// Adobe programs store CMYK upside down.
	const inverted = parts.length === 4 && transform !== undefined;
	const value = [0, 0, 0, 0];
	/** For each pixel of a row, the two samples around it and the share of the second. */
	const columns = parts.map((part) => positions(width, part.h / h, Math.ceil((width * part.h) / h)));
	const rows = parts.map((part) => positions(height, part.v / v, Math.ceil((height * part.v) / v)));
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			for (let c = 0; c < parts.length; c++) {
				const plane = planes[c]!;
				const row = parts[c]!.stride * 8;
				const [column, line] = [columns[c]!, rows[c]!];
				const [x0, x1, sx] = [column[x * 3]!, column[x * 3 + 1]!, column[x * 3 + 2]!];
				const [y0, y1, sy] = [line[y * 3]! * row, line[y * 3 + 1]! * row, line[y * 3 + 2]!];
				value[c] = sx || sy ? (plane[y0 + x0]! * (1 - sx) + plane[y0 + x1]! * sx) * (1 - sy) + (plane[y1 + x0]! * (1 - sx) + plane[y1 + x1]! * sx) * sy : plane[y0 + x0]!;
			}
			let [a, b, c] = value as [number, number, number];
			if (parts.length === 1) b = c = a;
			else if (coded) {
				const [cb, cr] = [b - 128, c - 128];
				[a, b, c] = [a + 1.402 * cr, a - 0.344136 * cb - 0.714136 * cr, a + 1.772 * cb];
			}
			if (parts.length === 4) {
				// YCCK holds the complement of its colours, which is what is wanted here.
				const light = (inverted ? value[3]! : 255 - value[3]!) / 255;
				const ink = (part: number): number => Math.max(0, Math.min(255, inverted ? part : 255 - part)) * light;
				[a, b, c] = [ink(a), ink(b), ink(c)];
			}
			const to = (y * width + x) * 4;
			out[to] = a;
			out[to + 1] = b;
			out[to + 2] = c;
			out[to + 3] = 255;
		}
	return new Uint8Array(out.buffer);
}
/** Samples of a component that has fewer of them than the picture lie in the middle of the pixels they cover. */
function positions(length: number, scale: number, count: number): Float64Array {
	const out = new Float64Array(length * 3);
	for (let i = 0; i < length; i++) {
		const at = Math.max(0, Math.min(count - 1, (i + 0.5) * scale - 0.5));
		const low = Math.floor(at);
		out.set([low, Math.min(count - 1, low + 1), at - low], i * 3);
	}
	return out;
}
