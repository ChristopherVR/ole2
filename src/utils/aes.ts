/**
 * AES (FIPS 197) with 128, 192 and 256-bit keys, in the modes that encrypted
 * Office packages use: ECB, CBC and CFB with an 8-bit window. Synchronous and
 * without padding, unlike Web Crypto.
 *
 * @module utils/aes
 */

const BLOCK = 16;

interface Tables {
	readonly sbox: Uint8Array;
	readonly inverse: Uint8Array;
	/** SubBytes, ShiftRows and MixColumns of one byte, and their inverses. */
	readonly encrypt: readonly Uint32Array[];
	readonly decrypt: readonly Uint32Array[];
}
let cached: Tables | undefined;

const double = (x: number): number => ((x << 1) ^ (x & 0x80 ? 0x11b : 0)) & 0xff;
const times = (x: number, by: number): number => {
	let out = 0;
	for (let value = x, bits = by; bits; bits >>= 1, value = double(value)) if (bits & 1) out ^= value;
	return out;
};

function tables(): Tables {
	if (cached) return cached;
	const sbox = new Uint8Array(256), inverse = new Uint8Array(256);
	// 3 generates the field, and 0xf6 is its inverse.
	for (let p = 1, q = 1, first = true; first || p !== 1; first = false) {
		p = p ^ double(p);
		q = times(q, 0xf6);
		const rotated = q ^ (q << 1) ^ (q << 2) ^ (q << 3) ^ (q << 4);
		const value = ((rotated ^ (rotated >> 8)) & 0xff) ^ 0x63;
		sbox[p] = value;
		inverse[value] = p;
	}
	sbox[0] = 0x63;
	inverse[0x63] = 0;
	const columns = (source: Uint8Array, factors: readonly [number, number, number, number]) =>
		[0, 8, 16, 24].map((turn) =>
			Uint32Array.from(source, (byte) => {
				const word = factors.reduce((out, factor) => ((out << 8) | times(byte, factor)) >>> 0, 0);
				return turn ? (word >>> turn) | (word << (32 - turn)) : word;
			}),
		);
	return (cached = { sbox, inverse, encrypt: columns(sbox, [2, 1, 1, 3]), decrypt: columns(inverse, [14, 9, 13, 11]) });
}

/** An AES key, ready for either direction. */
export class AesKey {
	readonly #rounds: number;
	readonly #forward: Uint32Array;
	readonly #backward: Uint32Array;

	constructor(key: Uint8Array) {
		if (![16, 24, 32].includes(key.length)) throw new RangeError('AES keys have 128, 192 or 256 bits');
		const { sbox, decrypt } = tables(), size = key.length / 4;
		this.#rounds = size + 6;
		const words = new Uint32Array(4 * (this.#rounds + 1)), view = new DataView(key.buffer, key.byteOffset, key.byteLength);
		const substitute = (w: number): number => ((sbox[w >>> 24]! << 24) | (sbox[(w >>> 16) & 255]! << 16) | (sbox[(w >>> 8) & 255]! << 8) | sbox[w & 255]!) >>> 0;
		for (let i = 0, constant = 1; i < words.length; i++) {
			if (i < size) {
				words[i] = view.getUint32(i * 4);
				continue;
			}
			let word = words[i - 1]!;
			if (i % size === 0) {
				word = substitute((word << 8) | (word >>> 24)) ^ (constant << 24);
				constant = double(constant);
			} else if (size > 6 && i % size === 4) word = substitute(word);
			words[i] = words[i - size]! ^ word;
		}
		this.#forward = words;
		this.#backward = words.map((_, i) => {
			const round = this.#rounds - (i >> 2), word = words[round * 4 + (i & 3)]!;
			if (round === 0 || round === this.#rounds) return word;
			return decrypt[0]![sbox[word >>> 24]!]! ^ decrypt[1]![sbox[(word >>> 16) & 255]!]! ^ decrypt[2]![sbox[(word >>> 8) & 255]!]! ^ decrypt[3]![sbox[word & 255]!]!;
		});
	}

	/** Transform the four words in `s`. The rows shift to the left when encrypting and to the right when decrypting. */
	#block(s: Uint32Array, backward: boolean): void {
		const { sbox, inverse, encrypt, decrypt } = tables();
		const keys = backward ? this.#backward : this.#forward, [t0, t1, t2, t3] = (backward ? decrypt : encrypt) as [Uint32Array, Uint32Array, Uint32Array, Uint32Array];
		const last = backward ? inverse : sbox;
		let a = s[0]! ^ keys[0]!, b = s[1]! ^ keys[1]!, c = s[2]! ^ keys[2]!, d = s[3]! ^ keys[3]!, k = 4;
		for (let round = 1; round < this.#rounds; round++, k += 4) {
			const [x, z] = backward ? [d, b] : [b, d], [y, w] = backward ? [a, c] : [c, a];
			const na = t0[a >>> 24]! ^ t1[(x >>> 16) & 255]! ^ t2[(c >>> 8) & 255]! ^ t3[z & 255]! ^ keys[k]!;
			const nb = t0[b >>> 24]! ^ t1[(y >>> 16) & 255]! ^ t2[(d >>> 8) & 255]! ^ t3[w & 255]! ^ keys[k + 1]!;
			const nc = t0[c >>> 24]! ^ t1[(z >>> 16) & 255]! ^ t2[(a >>> 8) & 255]! ^ t3[x & 255]! ^ keys[k + 2]!;
			const nd = t0[d >>> 24]! ^ t1[(w >>> 16) & 255]! ^ t2[(b >>> 8) & 255]! ^ t3[y & 255]! ^ keys[k + 3]!;
			a = na; b = nb; c = nc; d = nd;
		}
		const [x, z] = backward ? [d, b] : [b, d], [y, w] = backward ? [a, c] : [c, a];
		const join = (p: number, q: number, r: number, t: number): number => (last[p >>> 24]! << 24) | (last[(q >>> 16) & 255]! << 16) | (last[(r >>> 8) & 255]! << 8) | last[t & 255]!;
		s[0] = join(a, x, c, z) ^ keys[k]!;
		s[1] = join(b, y, d, w) ^ keys[k + 1]!;
		s[2] = join(c, z, a, x) ^ keys[k + 2]!;
		s[3] = join(d, w, b, y) ^ keys[k + 3]!;
	}

	#run(data: Uint8Array, backward: boolean, iv?: Uint8Array): Uint8Array {
		if (data.length % BLOCK) throw new RangeError('AES data must consist of whole blocks');
		const out = new Uint8Array(data.length), from = new DataView(data.buffer, data.byteOffset, data.byteLength), to = new DataView(out.buffer);
		const state = new Uint32Array(4), chain = new Uint32Array(4);
		if (iv) for (let i = 0; i < 4; i++) chain[i] = new DataView(iv.buffer, iv.byteOffset, BLOCK).getUint32(i * 4);
		for (let at = 0; at < data.length; at += BLOCK) {
			for (let i = 0; i < 4; i++) state[i] = from.getUint32(at + i * 4) ^ (iv && !backward ? chain[i]! : 0);
			this.#block(state, backward);
			for (let i = 0; i < 4; i++) {
				const word = state[i]! ^ (iv && backward ? chain[i]! : 0);
				to.setUint32(at + i * 4, word);
				if (iv) chain[i] = backward ? from.getUint32(at + i * 4) : word;
			}
		}
		return out;
	}

	encryptEcb(data: Uint8Array): Uint8Array { return this.#run(data, false); }
	decryptEcb(data: Uint8Array): Uint8Array { return this.#run(data, true); }
	encryptCbc(data: Uint8Array, iv: Uint8Array): Uint8Array { return this.#run(data, false, iv); }
	decryptCbc(data: Uint8Array, iv: Uint8Array): Uint8Array { return this.#run(data, true, iv); }

	/** CFB with an 8-bit window: one block of key stream for every byte. */
	cfb8(data: Uint8Array, iv: Uint8Array, mode: 'encrypt' | 'decrypt'): Uint8Array {
		const out = new Uint8Array(data.length), register = new Uint8Array(iv.subarray(0, BLOCK));
		for (let i = 0; i < data.length; i++) {
			out[i] = data[i]! ^ this.encryptEcb(register)[0]!;
			register.copyWithin(0, 1);
			register[BLOCK - 1] = (mode === 'encrypt' ? out : data)[i]!;
		}
		return out;
	}
}
