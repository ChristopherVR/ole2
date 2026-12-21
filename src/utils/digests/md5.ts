/**
 * MD5 message digest (RFC 1321). Web Crypto does not implement MD5, and the
 * 40-bit "Office binary document RC4" scheme ([MS-OFFCRYPTO] 2.3.6) derives
 * its keys with it. Synchronous, so the parse functions can stay synchronous.
 *
 * @module digests/md5
 */
import { add32, applyRotatingRoundWithFeedback, mdStyleDigest } from './bit-ops.js';

const INITIAL_STATE = [0x67452301, 0xefcdab89, 0x98badcfe, 0x10325476];

/** Word order (start, step) and shift cycle of each round, RFC 1321 section 3.4. */
const ROUNDS = [
	{ start: 0, step: 1, shifts: [7, 12, 17, 22] },
	{ start: 1, step: 5, shifts: [5, 9, 14, 20] },
	{ start: 5, step: 3, shifts: [4, 11, 16, 23] },
	{ start: 0, step: 7, shifts: [6, 10, 15, 21] },
].map(({ start, step, shifts }, round) =>
	Array.from({ length: 16 }, (_, i): [number, number, number] => [
		(start + step * i) & 15,
		shifts[i & 3]!,
		// T[i] = floor(2^32 * abs(sin(i))), i from 1 to 64.
		Math.floor(Math.abs(Math.sin(round * 16 + i + 1)) * 0x100000000),
	]),
);

const FUNCTIONS: ReadonlyArray<(x: number, y: number, z: number) => number> = [
	(x, y, z) => (x & y) | (~x & z),
	(x, y, z) => (x & z) | (y & ~z),
	(x, y, z) => x ^ y ^ z,
	(x, y, z) => y ^ (x | ~z),
];

/** The 16-byte MD5 digest of `message`. */
export function md5(message: Uint8Array): Uint8Array {
	return mdStyleDigest(message, INITIAL_STATE, (state, words) => {
		const registers = [...state];
		ROUNDS.forEach((ops, i) => applyRotatingRoundWithFeedback(registers, ops, FUNCTIONS[i]!, words));
		registers.forEach((value, i) => (state[i] = add32(state[i]!, value)));
	});
}
