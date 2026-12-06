/**
 * [MS-OVBA] 2.4.1 compression and decompression of a CompressedContainer.
 *
 * The compressor follows the specification's pseudocode (chunking, token
 * sequences, the greedy nearest-longest match, the copy-token bit count and
 * the raw-chunk fallback), and its output matches the examples of
 * [MS-OVBA] 3.2 byte for byte. Matching walks a three-byte hash chain, which
 * holds exactly the candidates the specification's backward scan could
 * accept (a match needs three equal bytes), nearest first. To bound the
 * work on hostile input the walk stops at the first candidate that reaches
 * the longest length a copy token can encode, and after 256 candidates.
 * Either bound can pick a different (still valid) copy token than the
 * unbounded scan, only for long or highly repetitive input; any conforming
 * decompressor reads the result.
 *
 * @module vba-compression
 */

import { DEFAULT_VBA_LIMITS, VbaError, asVbaBytes } from './vba-limits.js';

const CHUNK = 4096;
const MAX_COMPRESSED_CHUNK = 4098;
/** Hash-chain candidates examined per position. */
const MAX_CHAIN = 256;

/** Options for `decompressVbaContainer`. */
export interface VbaDecompressOptions {
	/** Largest decompressed output accepted; defaults to `DEFAULT_VBA_LIMITS.maxStreamBytes`. */
	readonly maxBytes?: number;
}

const fail = (message: string): never => {
	throw new VbaError('malformed-compression', message);
};

/** [MS-OVBA] 2.4.1.3.19.1 CopyToken Help: bit count for a chunk position. */
function bitCount(difference: number): number {
	let count = 0;
	while (1 << count < difference) count++;
	return Math.max(count, 4);
}

/**
 * Decompress an [MS-OVBA] CompressedContainer (2.4.1.1.1). Malformed input
 * and output beyond `maxBytes` throw `VbaError`.
 */
export function decompressVbaContainer(
	input: Uint8Array,
	options: VbaDecompressOptions = {},
): Uint8Array {
	const maxBytes = options.maxBytes ?? DEFAULT_VBA_LIMITS.maxStreamBytes;
	const bytes = asVbaBytes(input) ?? fail('Compressed container must be a Uint8Array');
	if (bytes.length < 1 || bytes[0] !== 0x01) fail('Compressed container signature byte must be 0x01');
	// Output grows in chunks; a chunk never decompresses to more than 4096 bytes.
	let out = new Uint8Array(Math.min(maxBytes, Math.max(CHUNK, bytes.length * 2)));
	let length = 0;
	const reserve = (extra: number) => {
		const needed = length + extra;
		if (needed > maxBytes) throw new VbaError('limit-exceeded', `Decompressed VBA data exceeds ${maxBytes} bytes`);
		if (needed <= out.length) return;
		const grown = new Uint8Array(Math.min(maxBytes, Math.max(needed, out.length * 2)));
		grown.set(out.subarray(0, length));
		out = grown;
	};
	let current = 1;
	while (current < bytes.length) {
		const chunkStart = current;
		if (chunkStart + 2 > bytes.length) fail('Truncated compressed chunk header');
		const header = bytes[chunkStart]! | (bytes[chunkStart + 1]! << 8);
		const size = (header & 0x0fff) + 3;
		if (((header >> 12) & 0x7) !== 0b011) fail('Compressed chunk signature must be 0b011');
		const compressed = (header & 0x8000) !== 0;
		const chunkEnd = Math.min(bytes.length, chunkStart + size);
		const decompressedChunkStart = length;
		current = chunkStart + 2;
		if (!compressed) {
			if (size !== MAX_COMPRESSED_CHUNK) fail('Raw chunk size must be 4096 bytes');
			if (current + CHUNK > bytes.length) fail('Truncated raw chunk');
			reserve(CHUNK);
			out.set(bytes.subarray(current, current + CHUNK), length);
			length += CHUNK;
			current += CHUNK;
			continue;
		}
		while (current < chunkEnd) {
			const flags = bytes[current++]!;
			for (let bit = 0; bit < 8 && current < chunkEnd; bit++) {
				if ((flags & (1 << bit)) === 0) {
					reserve(1);
					out[length++] = bytes[current++]!;
					continue;
				}
				if (current + 2 > chunkEnd) fail('Truncated copy token');
				const token = bytes[current]! | (bytes[current + 1]! << 8);
				current += 2;
				const difference = length - decompressedChunkStart;
				const count = bitCount(difference);
				const lengthMask = 0xffff >> count;
				const copyLength = (token & lengthMask) + 3;
				const offset = ((token & ~lengthMask & 0xffff) >> (16 - count)) + 1;
				if (offset > difference) fail('Copy token refers before the chunk start');
				if (difference + copyLength > CHUNK) fail('Copy token overruns the 4096-byte chunk');
				reserve(copyLength);
				// Byte by byte: a copy may overlap the bytes it produces.
				for (let index = 0; index < copyLength; index++) out[length + index] = out[length - offset + index]!;
				length += copyLength;
			}
		}
		current = chunkEnd;
	}
	return out.slice(0, length);
}

/** Growable output with the specification's CompressedCurrent cursor. */
class Output {
	bytes: Uint8Array;
	constructor(capacity: number) {
		this.bytes = new Uint8Array(capacity);
	}
	ensure(size: number): void {
		if (size <= this.bytes.length) return;
		const grown = new Uint8Array(Math.max(size, this.bytes.length * 2));
		grown.set(this.bytes);
		this.bytes = grown;
	}
}

const hash3 = (data: Uint8Array, at: number) => ((data[at]! << 16) | (data[at + 1]! << 8) | data[at + 2]!) >>> 0;

/** [MS-OVBA] 2.4.1.3.7 Compressing a DecompressedChunk. Returns the new CompressedCurrent. */
function compressChunk(data: Uint8Array, start: number, output: Output, chunkStart: number): number {
	const compressedEnd = chunkStart + MAX_COMPRESSED_CHUNK;
	const decompressedEnd = Math.min(data.length, start + CHUNK);
	output.ensure(compressedEnd);
	const out = output.bytes;
	let compressedCurrent = chunkStart + 2;
	let current = start;
	// Three-byte hash chains: head maps a prefix to its latest position, previous links older ones.
	const head = new Map<number, number>();
	const previous = new Int32Array(decompressedEnd - start).fill(-1);
	let indexed = start;
	const indexUpTo = (limit: number) => {
		for (; indexed < limit; indexed++) {
			if (indexed + 3 > decompressedEnd) continue;
			const key = hash3(data, indexed);
			previous[indexed - start] = head.get(key) ?? -1;
			head.set(key, indexed);
		}
	};
	const match = (): { offset: number; length: number } => {
		indexUpTo(current);
		if (current + 3 > decompressedEnd) return { offset: 0, length: 0 };
		const maximumLength = (0xffff >> bitCount(current - start)) + 3;
		// Nothing longer than the token can encode is useful, so compare only that far.
		const most = Math.min(decompressedEnd - current, maximumLength);
		let bestLength = 0;
		let bestCandidate = -1;
		let visited = 0;
		for (let candidate = head.get(hash3(data, current)) ?? -1; candidate >= start && visited < MAX_CHAIN; candidate = previous[candidate - start]!, visited++) {
			let length = 0;
			while (length < most && data[current + length] === data[candidate + length]) length++;
			if (length > bestLength) {
				bestLength = length;
				bestCandidate = candidate;
				if (length === most) break;
			}
		}
		if (bestLength < 3) return { offset: 0, length: 0 };
		return { offset: current - bestCandidate, length: bestLength };
	};
	// [MS-OVBA] 2.4.1.3.8 Compressing a TokenSequence.
	while (current < decompressedEnd && compressedCurrent < compressedEnd) {
		const flagIndex = compressedCurrent++;
		let flags = 0;
		for (let index = 0; index < 8; index++) {
			if (!(current < decompressedEnd && compressedCurrent < compressedEnd)) continue;
			// [MS-OVBA] 2.4.1.3.9 Compressing a Token.
			const found = match();
			if (found.offset !== 0) {
				if (compressedCurrent + 1 < compressedEnd) {
					const count = bitCount(current - start);
					const token = ((found.offset - 1) << (16 - count)) | (found.length - 3);
					out[compressedCurrent] = token & 0xff;
					out[compressedCurrent + 1] = (token >> 8) & 0xff;
					flags |= 1 << index;
					compressedCurrent += 2;
					current += found.length;
				} else compressedCurrent = compressedEnd;
			} else if (compressedCurrent < compressedEnd) {
				out[compressedCurrent++] = data[current++]!;
			} else compressedCurrent = compressedEnd;
		}
		out[flagIndex] = flags;
	}
	let flag = 1;
	if (current < decompressedEnd) {
		// [MS-OVBA] 2.4.1.3.10 Compressing a RawChunk: 4096 bytes, zero padded.
		flag = 0;
		out.fill(0, chunkStart + 2, chunkStart + 2 + CHUNK);
		out.set(data.subarray(start, decompressedEnd), chunkStart + 2);
		compressedCurrent = chunkStart + 2 + CHUNK;
	}
	const size = compressedCurrent - chunkStart;
	const header = ((size - 3) & 0x0fff) | (0b011 << 12) | (flag << 15);
	out[chunkStart] = header & 0xff;
	out[chunkStart + 1] = header >> 8;
	return compressedCurrent;
}

/**
 * Compress bytes into an [MS-OVBA] CompressedContainer (2.4.1.3.6). Empty
 * input yields the bare signature byte.
 */
export function compressVbaContainer(input: Uint8Array): Uint8Array {
	const bytes = asVbaBytes(input);
	if (!bytes) throw new VbaError('invalid-model', 'Input must be a Uint8Array');
	const output = new Output(Math.max(16, Math.ceil(bytes.length * 1.15) + 8));
	output.bytes[0] = 0x01;
	let compressedCurrent = 1;
	for (let start = 0; start < bytes.length; start += CHUNK) {
		compressedCurrent = compressChunk(bytes, start, output, compressedCurrent);
	}
	return output.bytes.slice(0, compressedCurrent);
}
