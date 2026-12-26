/**
 * Decodes a baseline or progressive JPEG file into RGBA pixels, for formats
 * that store only plain bitmaps.
 *
 * @module utils/jpeg-decoder
 */
import type { PngPixels } from './png-decoder.js';

const MAX_PIXELS = 1 << 24;
/** Scans of one file; more than any encoder writes. */
const MAX_SCANS = 100;
const ZIGZAG = Uint8Array.of(
	0, 1, 8, 16, 9, 2, 3, 10, 17, 24, 32, 25, 18, 11, 4, 5, 12, 19, 26, 33, 40, 48, 41, 34, 27, 20, 13, 6, 7, 14, 21, 28,
	35, 42, 49, 56, 57, 50, 43, 36, 29, 22, 15, 23, 30, 37, 44, 51, 58, 59, 52, 45, 38, 31, 39, 46, 53, 60, 61, 54, 47, 55, 62, 63,
);
/** Row k holds the cosines of frequency k, scaled for the inverse transform. */
const COSINES = Float32Array.from({ length: 64 }, (_, i) => {
	const frequency = i >> 3;
	return (frequency ? 0.5 : Math.SQRT1_2 / 2) * Math.cos(((2 * (i & 7) + 1) * frequency * Math.PI) / 16);
});

class JpegError extends Error {}
const damaged = (): never => {
	throw new JpegError();
};

interface Codes {
	/** For each code length: first code, end of codes, and offset to the values. */
	readonly first: Int32Array;
	readonly end: Int32Array;
	readonly offset: Int32Array;
	readonly values: Uint8Array;
}
interface Component {
	readonly id: number;
	readonly h: number;
	readonly v: number;
	readonly quantizer: number;
	/** Blocks that the picture needs, and blocks that are stored for whole units. */
	columns: number;
	rows: number;
	stride: number;
	blocks: Int16Array;
	table?: Uint16Array;
	previous: number;
}
interface Frame {
	readonly width: number;
	readonly height: number;
	readonly progressive: boolean;
	readonly components: readonly Component[];
	readonly unitsAcross: number;
	readonly unitsDown: number;
	readonly maxH: number;
	readonly maxV: number;
}

function readCodes(counts: Uint8Array, values: Uint8Array): Codes {
	const first = new Int32Array(17), end = new Int32Array(17), offset = new Int32Array(17);
	let code = 0, used = 0;
	for (let length = 1; length <= 16; length++) {
		first[length] = code;
		offset[length] = used - code;
		code += counts[length - 1]!;
		used += counts[length - 1]!;
		end[length] = code;
		if (code > 1 << length) damaged();
		code <<= 1;
	}
	return { first, end, offset, values };
}

/** Bits of a scan. After the data ends it gives zeros, as other decoders do for a cut file. */
class ScanBits {
	at: number;
	#bits = 0;
	#count = 0;
	constructor(
		readonly file: Uint8Array,
		start: number,
	) {
		this.at = start;
	}
	bit(): number {
		if (!this.#count) {
			const { file } = this;
			let byte = file[this.at];
			if (byte === 0xff) {
				if (file[this.at + 1] === 0) this.at += 2;
				else byte = 0;
			} else if (byte !== undefined) this.at++;
			this.#bits = byte ?? 0;
			this.#count = 8;
		}
		return (this.#bits >> --this.#count) & 1;
	}
	take(length: number): number {
		let value = 0;
		for (let i = 0; i < length; i++) value = (value << 1) | this.bit();
		return value;
	}
	/** A number whose sign is in its first bit. */
	signed(length: number): number {
		if (!length) return 0;
		const value = this.take(length);
		return value < 1 << (length - 1) ? value - (1 << length) + 1 : value;
	}
	symbol(codes: Codes): number {
		let code = 0;
		for (let length = 1; length <= 16; length++) {
			code = (code << 1) | this.bit();
			if (code < codes.end[length]!) return codes.values[code + codes.offset[length]!] ?? damaged();
		}
		return damaged();
	}
	/** Go on behind the next restart mark, if that is what follows. */
	restart(): void {
		this.#count = 0;
		const { file } = this;
		while (this.at + 1 < file.length && !(file[this.at] === 0xff && file[this.at + 1]! !== 0 && file[this.at + 1]! !== 0xff)) this.at++;
		const mark = file[this.at + 1];
		if (mark !== undefined && mark >= 0xd0 && mark <= 0xd7) this.at += 2;
	}
}

interface Scan {
	readonly parts: readonly { readonly component: Component; readonly dc?: Codes; readonly ac?: Codes }[];
	readonly from: number;
	readonly to: number;
	readonly high: number;
	readonly low: number;
}

function readScan(file: Uint8Array, start: number, frame: Frame, scan: Scan, interval: number): number {
	const bits = new ScanBits(file, start);
	const { from, to, high, low } = scan;
	let run = 0;
	const dc = (part: Scan['parts'][number], at: number): void => {
		const { component } = part;
		if (high) {
			if (bits.bit()) component.blocks[at]! |= 1 << low;
			return;
		}
		component.previous += bits.signed(Math.min(16, bits.symbol(part.dc ?? damaged())));
		component.blocks[at] = component.previous * (1 << low);
	};
	const first = (blocks: Int16Array, codes: Codes, at: number): void => {
		if (run) {
			run--;
			return;
		}
		for (let k = Math.max(1, from); k <= to; k++) {
			const symbol = bits.symbol(codes);
			const size = symbol & 15, zeros = symbol >> 4;
			if (!size) {
				if (zeros < 15) {
					run = (1 << zeros) - 1 + bits.take(zeros);
					return;
				}
				k += 15;
				continue;
			}
			k += zeros;
			if (k > 63) damaged();
			blocks[at + ZIGZAG[k]!] = bits.signed(size) * (1 << low);
		}
	};
	const refine = (blocks: Int16Array, codes: Codes, at: number): void => {
		const step = 1 << low;
		const improve = (place: number): void => {
			const value = blocks[place]!;
			if (bits.bit() && !(Math.abs(value) & step)) blocks[place] = value + (value < 0 ? -step : step);
		};
		let k = from;
		if (!run)
			for (; k <= to; k++) {
				const symbol = bits.symbol(codes);
				let zeros = symbol >> 4;
				let value = 0;
				if (symbol & 15) value = bits.bit() ? step : -step;
				else if (zeros < 15) {
					run = (1 << zeros) + bits.take(zeros);
					break;
				}
				for (; k <= to; k++) {
					const place = at + ZIGZAG[k]!;
					if (blocks[place]) improve(place);
					else if (!zeros--) {
						if (value) blocks[place] = value;
						break;
					}
				}
			}
		if (run) {
			for (; k <= to; k++) if (blocks[at + ZIGZAG[k]!]) improve(at + ZIGZAG[k]!);
			run--;
		}
	};
	const block = (part: Scan['parts'][number], column: number, row: number): void => {
		const { component } = part;
		const at = (row * component.stride + column) * 64;
		if (!from) dc(part, at);
		if (to) (high ? refine : first)(component.blocks, part.ac ?? damaged(), at);
	};
	const [single] = scan.parts;
	const alone = scan.parts.length === 1;
	const across = alone ? single!.component.columns : frame.unitsAcross;
	const units = across * (alone ? single!.component.rows : frame.unitsDown);
	for (let unit = 0; unit < units; unit++) {
		if (interval && unit % interval === 0) {
			if (unit) bits.restart();
			run = 0;
			for (const { component } of scan.parts) component.previous = 0;
		}
		// A cut file ends here; what was read so far is shown.
		if (bits.at >= file.length) return file.length;
		const x = unit % across, y = Math.floor(unit / across);
		if (alone) block(single!, x, y);
		else
			for (const part of scan.parts)
				for (let v = 0; v < part.component.v; v++) for (let h = 0; h < part.component.h; h++) block(part, x * part.component.h + h, y * part.component.v + v);
	}
	return bits.at;
}

function readFrame(data: Uint8Array, progressive: boolean): Frame {
	const height = (data[1]! << 8) | data[2]!, width = (data[3]! << 8) | data[4]!, count = data[5]!;
	if (data[0] !== 8 || !width || !height || width * height > MAX_PIXELS || ![1, 3, 4].includes(count) || data.length < 6 + 3 * count) damaged();
	const read = Array.from({ length: count }, (_, i) => {
		const [id, size, quantizer] = data.subarray(6 + 3 * i, 9 + 3 * i) as unknown as [number, number, number];
		const h = size >> 4, v = size & 15;
		if (h < 1 || h > 4 || v < 1 || v > 4 || quantizer > 3) damaged();
		// The only component of a file is stored block by block, whatever its factors say.
		return { id, h: count === 1 ? 1 : h, v: count === 1 ? 1 : v, quantizer };
	});
	const maxH = Math.max(...read.map((item) => item.h)), maxV = Math.max(...read.map((item) => item.v));
	const unitsAcross = Math.ceil(width / (8 * maxH)), unitsDown = Math.ceil(height / (8 * maxV));
	const components = read.map((item): Component => {
		const stride = unitsAcross * item.h;
		return {
			...item,
			columns: Math.ceil(Math.ceil((width * item.h) / maxH) / 8),
			rows: Math.ceil(Math.ceil((height * item.v) / maxV) / 8),
			stride,
			blocks: new Int16Array(stride * unitsDown * item.v * 64),
			previous: 0,
		};
	});
	return { width, height, progressive, components, unitsAcross, unitsDown, maxH, maxV };
}

/** Samples of a component, `stride * 8` in a line. */
function samplesOf({ blocks, stride, table }: Component): Uint8ClampedArray {
	const quantizer = table ?? damaged();
	const line = stride * 8;
	const samples = new Uint8ClampedArray(blocks.length);
	const middle = new Float32Array(64);
	for (let at = 0; at < blocks.length; at += 64) {
		const index = at / 64;
		const to = Math.floor(index / stride) * line * 8 + (index % stride) * 8;
		middle.fill(0);
		for (let v = 0; v < 8; v++)
			for (let u = 0; u < 8; u++) {
				const value = blocks[at + v * 8 + u]!;
				if (!value) continue;
				const scaled = value * quantizer[v * 8 + u]!;
				for (let x = 0; x < 8; x++) middle[v * 8 + x]! += scaled * COSINES[u * 8 + x]!;
			}
		for (let y = 0; y < 8; y++)
			for (let x = 0; x < 8; x++) {
				let sum = 128;
				for (let v = 0; v < 8; v++) sum += middle[v * 8 + x]! * COSINES[v * 8 + y]!;
				samples[to + y * line + x] = sum;
			}
	}
	return samples;
}

function toPixels(frame: Frame, adobe: number | undefined): PngPixels {
	const { width, height, components, maxH, maxV } = frame;
	const planes = components.map(samplesOf);
	const rgba = new Uint8ClampedArray(width * height * 4);
	const named = components.map(({ id }) => String.fromCharCode(id)).join('');
	const mixed = components.length === 4 ? adobe === 2 : components.length === 3 && adobe !== 0 && !(adobe === undefined && named === 'RGB');
	const color = [0, 0, 0, 0];
	for (let y = 0, to = 0; y < height; y++)
		for (let x = 0; x < width; x++, to += 4) {
			for (let i = 0; i < components.length; i++) {
				const { h, v, stride } = components[i]!;
				color[i] = planes[i]![Math.floor((y * v) / maxV) * stride * 8 + Math.floor((x * h) / maxH)]!;
			}
			let [red, green, blue] = color as [number, number, number, number];
			if (components.length === 1) green = blue = red;
			if (mixed) {
				const light = red, cb = green - 128, cr = blue - 128;
				red = light + 1.402 * cr;
				green = light - 0.344136 * cb - 0.714136 * cr;
				blue = light + 1.772 * cb;
			}
			if (components.length === 4) {
				// Adobe stores ink the other way round: 255 is none.
				const limit = (value: number): number => Math.min(255, Math.max(0, value));
				const rest = (value: number): number => (adobe === undefined ? 255 - limit(value) : limit(value));
				const black = rest(color[3]!) / 255;
				red = rest(red) * black;
				green = rest(green) * black;
				blue = rest(blue) * black;
			}
			rgba[to] = red;
			rgba[to + 1] = green;
			rgba[to + 2] = blue;
			rgba[to + 3] = 255;
		}
	return { width, height, rgba: new Uint8Array(rgba.buffer) };
}

function decode(file: Uint8Array): PngPixels {
	const quantizers: (Uint16Array | undefined)[] = [];
	const codes = new Map<number, Codes>();
	let frame: Frame | undefined;
	let interval = 0, scans = 0;
	let adobe: number | undefined;
	for (let at = 2; at + 4 <= file.length; ) {
		if (file[at] !== 0xff) {
			at++;
			continue;
		}
		const mark = file[at + 1]!;
		if (mark === 0xff) {
			at++;
			continue;
		}
		if (mark === 0xd9) break;
		if (mark < 0xc0 || (mark >= 0xd0 && mark <= 0xd8)) {
			at += 2;
			continue;
		}
		const length = (file[at + 2]! << 8) | file[at + 3]!;
		if (length < 2 || at + 2 + length > file.length) damaged();
		const data = file.subarray(at + 4, at + 2 + length);
		at += 2 + length;
		if (mark === 0xdb)
			for (let p = 0; p < data.length; ) {
				const wide = data[p]! >> 4, place = data[p]! & 15;
				const size = wide ? 128 : 64;
				if (wide > 1 || place > 3 || p + 1 + size > data.length) damaged();
				const table = new Uint16Array(64);
				for (let k = 0; k < 64; k++) table[ZIGZAG[k]!] = wide ? (data[p + 1 + 2 * k]! << 8) | data[p + 2 + 2 * k]! : data[p + 1 + k]!;
				quantizers[place] = table;
				p += 1 + size;
			}
		else if (mark === 0xc4)
			for (let p = 0; p < data.length; ) {
				const counts = data.subarray(p + 1, p + 17);
				const total = counts.reduce((sum, count) => sum + count, 0);
				if (counts.length < 16 || total > 256 || p + 17 + total > data.length) damaged();
				codes.set(data[p]!, readCodes(counts, data.subarray(p + 17, p + 17 + total)));
				p += 17 + total;
			}
		else if (mark >= 0xc0 && mark <= 0xc2) {
			if (frame || data.length < 6) damaged();
			frame = readFrame(data, mark === 0xc2);
		} else if (mark >= 0xc3 && mark <= 0xcf) damaged();
		else if (mark === 0xdd) interval = (data[0]! << 8) | data[1]!;
		else if (mark === 0xee && String.fromCharCode(...data.subarray(0, 5)) === 'Adobe') adobe = data[11];
		else if (mark === 0xda) {
			const count = data[0]!;
			if (!frame || count < 1 || count > 4 || data.length < 4 + 2 * count || ++scans > MAX_SCANS) return damaged();
			const known = frame.components;
			const parts = Array.from({ length: count }, (_, i) => {
				const component = known.find((item) => item.id === data[1 + 2 * i]) ?? damaged();
				component.table ??= quantizers[component.quantizer];
				const tables = data[2 + 2 * i]!;
				return { component, dc: codes.get(tables >> 4), ac: codes.get(16 | (tables & 15)) };
			});
			const [from, to, bits] = frame.progressive ? (data.subarray(1 + 2 * count) as unknown as [number, number, number]) : [0, 63, 0];
			const high = bits >> 4, low = bits & 15;
			if (from > to || to > 63 || low > 13 || (from && count > 1) || (frame.progressive && !from && to)) damaged();
			at = readScan(file, at, frame, { parts, from, to, high, low }, interval);
		}
	}
	if (!frame || !scans) return damaged();
	return toPixels(frame, adobe);
}

/** Pixels of a JPEG file; undefined when it is damaged, too large or uses a rare variant such as arithmetic coding. */
export function decodeJpeg(file: Uint8Array): PngPixels | undefined {
	if (file[0] !== 0xff || file[1] !== 0xd8) return undefined;
	try {
		return decode(file);
	} catch (error) {
		if (error instanceof JpegError) return undefined;
		throw error;
	}
}
