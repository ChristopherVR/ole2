/**
 * Samples of a TIFF row as bytes: any integer depth up to 32 bits, floating
 * point of 16, 32 and 64 bits, and the colour spaces that need arithmetic.
 *
 * @module utils/tiff-samples
 */

/** Light in proportion to its intensity, as a byte of the sRGB scale. Windows and Office take floating-point samples for that. */
export function srgbByte(light: number): number {
	// Written so that not-a-number becomes black.
	const value = light > 0 ? Math.min(1, light) : 0;
	return Math.round((value <= 0.0031308 ? value * 12.92 : 1.055 * value ** (1 / 2.4) - 0.055) * 255);
}

function half(bits: number): number {
	const sign = bits & 0x8000 ? -1 : 1, exponent = (bits >> 10) & 31, fraction = bits & 1023;
	return sign * (exponent ? (exponent === 31 ? (fraction ? NaN : Infinity) : 2 ** (exponent - 25) * (1024 + fraction)) : fraction * 2 ** -24);
}

/** How the samples of one row are stored. */
export interface SampleRow {
	/** Bits of each sample of a pixel, or of the one sample of a plane. */
	readonly depths: readonly number[];
	readonly float: boolean;
	readonly little: boolean;
	/** For a float: what to make of sample `s` of a pixel. */
	readonly convert: (value: number, s: number) => number;
}

/** Read `count` samples from `line` on, as bytes; integers are scaled so that the largest value is 255. */
export function readRow(raw: Uint8Array, line: number, count: number, { depths, float, little, convert }: SampleRow, out: Uint8Array): void {
	const view = new DataView(raw.buffer, raw.byteOffset, raw.byteLength), step = depths.length, depth = depths[0]!;
	if (float) {
		for (let n = 0; n < count; n++) {
			const at = line + (n * depth) / 8, value = depth === 16 ? half(view.getUint16(at, little)) : depth === 32 ? view.getFloat32(at, little) : view.getFloat64(at, little);
			out[n] = convert(value, n % step);
		}
		return;
	}
	if (depths.every((value) => value === depth) && (depth === 16 || depth === 24 || depth === 32)) {
		const size = depth / 8;
		for (let n = 0, at = line + (little ? size - 1 : 0); n < count; n++, at += size) out[n] = raw[at]!;
		return;
	}
	// Samples of other depths follow each other without gaps, highest bit first.
	for (let n = 0, bit = line * 8; n < count; n++) {
		const size = depths[n % step]!;
		let value = 0;
		for (let left = size; left > 0; ) {
			const take = Math.min(left, 8 - (bit & 7));
			value = value * 2 ** take + ((raw[bit >> 3]! >> (8 - (bit & 7) - take)) & ((1 << take) - 1));
			bit += take;
			left -= take;
		}
		out[n] = Math.round((value * 255) / (2 ** size - 1));
	}
}

/** Undo the differences of floating-point rows (TIFF Technical Note 3): bytes in planes, highest first, each less its neighbour. */
export function undoFloatPredictor(data: Uint8Array, stride: number, step: number, depth: number, little: boolean): void {
	const size = depth / 8, count = stride / size, row = new Uint8Array(stride);
	for (let start = 0; start + stride <= data.length; start += stride) {
		for (let i = step; i < stride; i++) data[start + i]! += data[start + i - step]!;
		for (let n = 0; n < count; n++) for (let b = 0; b < size; b++) row[n * size + (little ? size - 1 - b : b)] = data[start + b * count + n]!;
		data.set(row, start);
	}
}

/** CIE L*a*b* under D50, as TIFF has it, to an sRGB triple. `l` runs from 0 to 100. */
export function labToRgb(l: number, a: number, b: number): [number, number, number] {
	const fy = (l + 16) / 116, inverse = (f: number): number => (f > 6 / 29 ? f ** 3 : (f - 4 / 29) * (108 / 841));
	const x = 0.9642 * inverse(fy + a / 500), y = inverse(fy), z = 0.8249 * inverse(fy - b / 200);
	// XYZ under D50 to linear sRGB, with Bradford adaptation to D65.
	return [srgbByte(3.1338561 * x - 1.6168667 * y - 0.4906146 * z), srgbByte(-0.9787684 * x + 1.9161415 * y + 0.033454 * z), srgbByte(0.0719453 * x - 0.2289914 * y + 1.4052427 * z)];
}

/** Luma coefficients, and the codes of black and white of each channel. */
export interface YcbcrScale { readonly luma: readonly number[]; readonly range: readonly number[] }

/** Colours of pixels that hold luma and two colour differences, in place. */
export function ycbcrToRgb(pixels: Uint8Array, samples: number, { luma, range }: YcbcrScale): void {
	const [red, green, blue] = luma as [number, number, number], scale = (code: number, c: number): number => ((code - range[c * 2]!) * (c ? 127 : 255)) / (range[c * 2 + 1]! - range[c * 2]! || 1);
	const byte = (value: number): number => Math.max(0, Math.min(255, Math.round(value)));
	for (let at = 0; at + 2 < pixels.length; at += samples) {
		const y = scale(pixels[at]!, 0), cb = scale(pixels[at + 1]!, 1), cr = scale(pixels[at + 2]!, 2);
		const r = y + cr * (2 - 2 * red), b = y + cb * (2 - 2 * blue);
		pixels[at] = byte(r);
		pixels[at + 1] = byte((y - red * r - blue * b) / green);
		pixels[at + 2] = byte(b);
	}
}
