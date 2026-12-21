/**
 * SHA-1 message digest (RFC 3174). Web Crypto offers SHA-1 only
 * asynchronously; the legacy Office parse functions are synchronous, and the
 * "RC4 CryptoAPI" scheme ([MS-OFFCRYPTO] 2.3.5) derives its keys with it.
 *
 * @module digests/sha1
 */
import { add32, rotl32 } from './bit-ops.js';

/** The 20-byte SHA-1 digest of `message`. */
export function sha1(message: Uint8Array): Uint8Array {
	const padded = new Uint8Array((message.length + 9 + 63) & ~63);
	padded.set(message);
	padded[message.length] = 0x80;
	const view = new DataView(padded.buffer);
	view.setBigUint64(padded.length - 8, BigInt(message.length) * 8n);
	const state = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476, 0xc3d2e1f0];
	const w = new Uint32Array(80);
	for (let block = 0; block < padded.length; block += 64) {
		for (let i = 0; i < 16; i++) w[i] = view.getUint32(block + i * 4);
		for (let i = 16; i < 80; i++)
			w[i] = rotl32(w[i - 3]! ^ w[i - 8]! ^ w[i - 14]! ^ w[i - 16]!, 1);
		let [a, b, c, d, e] = state as [number, number, number, number, number];
		for (let i = 0; i < 80; i++) {
			const [f, k] =
				i < 20
					? [(b & c) | (~b & d), 0x5a827999]
					: i < 40
						? [b ^ c ^ d, 0x6ed9eba1]
						: i < 60
							? [(b & c) | (b & d) | (c & d), 0x8f1bbcdc]
							: [b ^ c ^ d, 0xca62c1d6];
			const next = add32(rotl32(a, 5), f, e, k, w[i]!);
			[e, d, c, b, a] = [d, c, rotl32(b, 30), a, next];
		}
		[a, b, c, d, e].forEach((value, i) => (state[i] = add32(state[i]!, value)));
	}
	const out = new Uint8Array(20);
	const outView = new DataView(out.buffer);
	state.forEach((value, i) => outView.setUint32(i * 4, value));
	return out;
}
