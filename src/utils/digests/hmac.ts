/**
 * HMAC (RFC 2104) over any digest, synchronously.
 *
 * @module digests/hmac
 */

/** `block` is the block size of the digest: 64 bytes, or 128 for SHA-384 and SHA-512. */
export function hmacSync(digest: (data: Uint8Array) => Uint8Array, block: number, key: Uint8Array, message: Uint8Array): Uint8Array {
	const secret = key.length > block ? digest(key) : key;
	const keyed = (mask: number, data: Uint8Array): Uint8Array => {
		const out = new Uint8Array(block + data.length).fill(mask, 0, block);
		secret.forEach((byte, i) => (out[i] = byte ^ mask));
		out.set(data, block);
		return digest(out);
	};
	return keyed(0x5c, keyed(0x36, message));
}
