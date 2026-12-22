/**
 * A small DEFLATE compressor (RFC 1950, 1951): matches with fixed codes, and
 * stored blocks where they are shorter. Word reads an encrypted document's
 * embedded objects only when their compressed form is smaller.
 *
 * @module utils/deflate
 */

const LENGTH_BASE = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
const DISTANCE_BASE = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
const lengthExtra = (i: number) => (i < 8 || i === 28 ? 0 : (i >> 2) - 1);
const distanceExtra = (i: number) => (i < 4 ? 0 : (i >> 1) - 1);

const WINDOW = 0x8000;
const MAX_MATCH = 258;
const BLOCK = 0xffff;
const HASH = 0x7fff;
/** Earlier positions tried for each match. */
const CHAIN = 32;

const reverse = (code: number, bits: number): number => {
	let out = 0;
	for (let i = 0; i < bits; i++) out |= ((code >>> i) & 1) << (bits - 1 - i);
	return out;
};
/** Fixed literal and length codes (RFC 1951, 3.2.6), as [code, bits]. */
const LITERALS = Array.from({ length: 288 }, (_, i): readonly [number, number] =>
	i < 144 ? [reverse(0x30 + i, 8), 8] : i < 256 ? [reverse(0x190 + i - 144, 9), 9] : i < 280 ? [reverse(i - 256, 7), 7] : [reverse(0xc0 + i - 280, 8), 8]);
const DISTANCES = Array.from({ length: 30 }, (_, i) => reverse(i, 5));
const indexOf = (bases: readonly number[], value: number): number => {
	let i = bases.length - 1;
	while (bases[i]! > value) i--;
	return i;
};

/** Bits written from the lowest up. */
class BitWriter {
	bytes: Uint8Array;
	size = 0;
	#bits = 0;
	#count = 0;
	constructor(capacity: number) {
		this.bytes = new Uint8Array(capacity);
	}
	#byte(value: number): void {
		if (this.size === this.bytes.length) {
			const grown = new Uint8Array(this.bytes.length * 2 + 64);
			grown.set(this.bytes);
			this.bytes = grown;
		}
		this.bytes[this.size++] = value;
	}
	put(value: number, count: number): void {
		this.#bits |= value << this.#count;
		this.#count += count;
		while (this.#count >= 8) {
			this.#byte(this.#bits & 255);
			this.#bits >>>= 8;
			this.#count -= 8;
		}
	}
	align(): void {
		if (this.#count) this.put(0, 8 - this.#count);
	}
	append(data: Uint8Array): void {
		for (const byte of data) this.#byte(byte);
	}
}

/** Compress into a zlib stream. */
export function zlibCompress(data: Uint8Array): Uint8Array {
	const out = new BitWriter((data.length >> 1) + 64);
	out.append(Uint8Array.of(0x78, 0x9c));
	const head = new Int32Array(HASH + 1).fill(-1);
	const previous = new Int32Array(WINDOW).fill(-1);
	const insert = (at: number): void => {
		if (at + 2 >= data.length) return;
		const key = ((data[at]! << 10) ^ (data[at + 1]! << 5) ^ data[at + 2]!) & HASH;
		previous[at & (WINDOW - 1)] = head[key]!;
		head[key] = at;
	};
	let start = 0;
	do {
		const end = Math.min(data.length, start + BLOCK);
		// [literal] or [length, distance]; distance 0 marks a literal.
		const symbols: number[] = [];
		let bits = 10;
		for (let at = start; at < end;) {
			let length = 0;
			let distance = 0;
			if (at + 2 < end) {
				const key = ((data[at]! << 10) ^ (data[at + 1]! << 5) ^ data[at + 2]!) & HASH;
				const limit = Math.min(MAX_MATCH, end - at);
				let from = head[key]!;
				for (let n = 0; n < CHAIN && from >= 0 && at - from <= WINDOW; n++) {
					let same = 0;
					while (same < limit && data[from + same] === data[at + same]) same++;
					if (same > length) {
						length = same;
						distance = at - from;
						if (same === limit) break;
					}
					const next = previous[from & (WINDOW - 1)]!;
					if (next >= from) break;
					from = next;
				}
			}
			if (length < 3) {
				length = 1;
				distance = 0;
				symbols.push(data[at]!, 0);
				bits += LITERALS[data[at]!]![1];
			} else {
				symbols.push(length, distance);
				const l = indexOf(LENGTH_BASE, length), d = indexOf(DISTANCE_BASE, distance);
				bits += LITERALS[257 + l]![1] + lengthExtra(l) + 5 + distanceExtra(d);
			}
			for (let i = 0; i < length; i++) insert(at + i);
			at += length;
		}
		const last = end === data.length ? 1 : 0;
		if (bits >= (end - start + 5) * 8) {
			out.put(last, 3);
			out.align();
			const size = end - start;
			out.append(Uint8Array.of(size & 255, size >>> 8, ~size & 255, (~size >>> 8) & 255));
			out.append(data.subarray(start, end));
		} else {
			out.put(last | 2, 3);
			for (let i = 0; i < symbols.length; i += 2) {
				const value = symbols[i]!, distance = symbols[i + 1]!;
				if (!distance) {
					out.put(...LITERALS[value]!);
					continue;
				}
				const l = indexOf(LENGTH_BASE, value), d = indexOf(DISTANCE_BASE, distance);
				out.put(...LITERALS[257 + l]!);
				out.put(value - LENGTH_BASE[l]!, lengthExtra(l));
				out.put(DISTANCES[d]!, 5);
				out.put(distance - DISTANCE_BASE[d]!, distanceExtra(d));
			}
			out.put(...LITERALS[256]!);
		}
		start = end;
	} while (start < data.length);
	out.align();
	let a = 1;
	let b = 0;
	for (const byte of data) {
		a = (a + byte) % 65521;
		b = (b + a) % 65521;
	}
	out.append(Uint8Array.of(b >>> 8, b & 255, a >>> 8, a & 255));
	return out.bytes.slice(0, out.size);
}
