/**
 * SHA-256, SHA-384 and SHA-512 (FIPS 180-4). Web Crypto offers them only
 * asynchronously; the parse functions are synchronous, and an encrypted Office
 * Open XML package needs 100,000 digests to turn its password into a key.
 *
 * @module digests/sha2
 */

/** Integer root of `value`, by Newton's method from above. */
function root(value: bigint, power: bigint): bigint {
	let x = 1n << BigInt(Math.ceil(value.toString(2).length / Number(power)));
	for (;;) {
		const next = ((power - 1n) * x + value / x ** (power - 1n)) / power;
		if (next >= x) return x;
		x = next;
	}
}

interface Constants {
	/** High and low halves of the round constants. */
	readonly high: Int32Array;
	readonly low: Int32Array;
	readonly start512: readonly number[];
	readonly start384: readonly number[];
	readonly start256: readonly number[];
}
let cached: Constants | undefined;

/** The standard takes its constants from the fractions of the square and cube roots of the first primes. */
function constants(): Constants {
	if (cached) return cached;
	const primes: bigint[] = [];
	for (let n = 2n; primes.length < 80; n++) if (primes.every((p) => n % p)) primes.push(n);
	const halves = (value: bigint): [number, number] => [Number((value >> 32n) & 0xffffffffn) | 0, Number(value & 0xffffffffn) | 0];
	const cubes = primes.map((p) => halves(root(p << 192n, 3n)));
	const squares = primes.slice(0, 16).map((p) => halves(root(p << 128n, 2n)));
	return (cached = {
		high: Int32Array.from(cubes, ([high]) => high),
		low: Int32Array.from(cubes, ([, low]) => low),
		start512: squares.slice(0, 8).flat(),
		start384: squares.slice(8).flat(),
		start256: squares.slice(0, 8).map(([high]) => high),
	});
}

/** The message with its padding: `block` bytes to a block, and the length in bits at the end. */
function padded(message: Uint8Array, block: number): DataView {
	const out = new Uint8Array(Math.ceil((message.length + 1 + block / 8) / block) * block), view = new DataView(out.buffer);
	out.set(message);
	out[message.length] = 0x80;
	view.setUint32(out.length - 8, Math.floor(message.length / 0x20000000));
	view.setUint32(out.length - 4, (message.length << 3) >>> 0);
	return view;
}

function output(state: Int32Array, size: number): Uint8Array {
	const out = new Uint8Array(state.length * 4), view = new DataView(out.buffer);
	state.forEach((word, i) => view.setInt32(i * 4, word));
	return out.subarray(0, size);
}

/** The 32-byte SHA-256 digest of `message`. */
export function sha256(message: Uint8Array): Uint8Array {
	const { high: K, start256 } = constants();
	const state = Int32Array.from(start256), view = padded(message, 64), w = new Int32Array(64);
	for (let block = 0; block < view.byteLength; block += 64) {
		for (let i = 0; i < 16; i++) w[i] = view.getInt32(block + i * 4);
		for (let i = 16; i < 64; i++) {
			const x = w[i - 15]!, y = w[i - 2]!;
			const s0 = ((x >>> 7) | (x << 25)) ^ ((x >>> 18) | (x << 14)) ^ (x >>> 3);
			const s1 = ((y >>> 17) | (y << 15)) ^ ((y >>> 19) | (y << 13)) ^ (y >>> 10);
			w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) | 0;
		}
		let a = state[0]!, b = state[1]!, c = state[2]!, d = state[3]!, e = state[4]!, f = state[5]!, g = state[6]!, h = state[7]!;
		for (let i = 0; i < 64; i++) {
			const s1 = ((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7));
			const t1 = (h + s1 + ((e & f) ^ (~e & g)) + K[i]! + w[i]!) | 0;
			const s0 = ((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10));
			const t2 = (s0 + ((a & b) ^ (a & c) ^ (b & c))) | 0;
			h = g; g = f; f = e; e = (d + t1) | 0;
			d = c; c = b; b = a; a = (t1 + t2) | 0;
		}
		state[0]! += a; state[1]! += b; state[2]! += c; state[3]! += d;
		state[4]! += e; state[5]! += f; state[6]! += g; state[7]! += h;
	}
	return output(state, 32);
}

/** SHA-512 over 64-bit words that are kept as two halves. */
function sha512Core(message: Uint8Array, start: readonly number[], size: number): Uint8Array {
	const { high: KH, low: KL } = constants();
	const state = Int32Array.from(start), view = padded(message, 128), wh = new Int32Array(80), wl = new Int32Array(80), v = new Int32Array(16);
	for (let block = 0; block < view.byteLength; block += 128) {
		for (let i = 0; i < 16; i++) {
			wh[i] = view.getInt32(block + i * 8);
			wl[i] = view.getInt32(block + i * 8 + 4);
		}
		for (let i = 16; i < 80; i++) {
			const xh = wh[i - 15]!, xl = wl[i - 15]!, yh = wh[i - 2]!, yl = wl[i - 2]!;
			const s0h = ((xh >>> 1) | (xl << 31)) ^ ((xh >>> 8) | (xl << 24)) ^ (xh >>> 7);
			const s0l = ((xl >>> 1) | (xh << 31)) ^ ((xl >>> 8) | (xh << 24)) ^ ((xl >>> 7) | (xh << 25));
			const s1h = ((yh >>> 19) | (yl << 13)) ^ ((yl >>> 29) | (yh << 3)) ^ (yh >>> 6);
			const s1l = ((yl >>> 19) | (yh << 13)) ^ ((yh >>> 29) | (yl << 3)) ^ ((yl >>> 6) | (yh << 26));
			const low = (wl[i - 16]! >>> 0) + (s0l >>> 0) + (wl[i - 7]! >>> 0) + (s1l >>> 0);
			wl[i] = low | 0;
			wh[i] = (wh[i - 16]! + s0h + wh[i - 7]! + s1h + Math.floor(low / 0x100000000)) | 0;
		}
		v.set(state);
		let ah = v[0]!, al = v[1]!, bh = v[2]!, bl = v[3]!, ch = v[4]!, cl = v[5]!, dh = v[6]!, dl = v[7]!;
		let eh = v[8]!, el = v[9]!, fh = v[10]!, fl = v[11]!, gh = v[12]!, gl = v[13]!, hh = v[14]!, hl = v[15]!;
		for (let i = 0; i < 80; i++) {
			const s1h = ((eh >>> 14) | (el << 18)) ^ ((eh >>> 18) | (el << 14)) ^ ((el >>> 9) | (eh << 23));
			const s1l = ((el >>> 14) | (eh << 18)) ^ ((el >>> 18) | (eh << 14)) ^ ((eh >>> 9) | (el << 23));
			const t1 = (hl >>> 0) + (s1l >>> 0) + (((el & fl) ^ (~el & gl)) >>> 0) + (KL[i]! >>> 0) + (wl[i]! >>> 0);
			const t1h = (hh + s1h + ((eh & fh) ^ (~eh & gh)) + KH[i]! + wh[i]! + Math.floor(t1 / 0x100000000)) | 0, t1l = t1 | 0;
			const s0h = ((ah >>> 28) | (al << 4)) ^ ((al >>> 2) | (ah << 30)) ^ ((al >>> 7) | (ah << 25));
			const s0l = ((al >>> 28) | (ah << 4)) ^ ((ah >>> 2) | (al << 30)) ^ ((ah >>> 7) | (al << 25));
			const t2 = (s0l >>> 0) + (((al & bl) ^ (al & cl) ^ (bl & cl)) >>> 0);
			const t2h = (s0h + ((ah & bh) ^ (ah & ch) ^ (bh & ch)) + Math.floor(t2 / 0x100000000)) | 0, t2l = t2 | 0;
			hh = gh; hl = gl; gh = fh; gl = fl; fh = eh; fl = el;
			const e = (dl >>> 0) + (t1l >>> 0);
			eh = (dh + t1h + Math.floor(e / 0x100000000)) | 0; el = e | 0;
			dh = ch; dl = cl; ch = bh; cl = bl; bh = ah; bl = al;
			const a = (t1l >>> 0) + (t2l >>> 0);
			ah = (t1h + t2h + Math.floor(a / 0x100000000)) | 0; al = a | 0;
		}
		v[0] = ah; v[1] = al; v[2] = bh; v[3] = bl; v[4] = ch; v[5] = cl; v[6] = dh; v[7] = dl;
		v[8] = eh; v[9] = el; v[10] = fh; v[11] = fl; v[12] = gh; v[13] = gl; v[14] = hh; v[15] = hl;
		for (let i = 0; i < 16; i += 2) {
			const low = (state[i + 1]! >>> 0) + (v[i + 1]! >>> 0);
			state[i + 1] = low | 0;
			state[i] = (state[i]! + v[i]! + Math.floor(low / 0x100000000)) | 0;
		}
	}
	return output(state, size);
}

/** The 64-byte SHA-512 digest of `message`. */
export const sha512 = (message: Uint8Array): Uint8Array => sha512Core(message, constants().start512, 64);
/** The 48-byte SHA-384 digest of `message`. */
export const sha384 = (message: Uint8Array): Uint8Array => sha512Core(message, constants().start384, 48);
