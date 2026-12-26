/**
 * The public key of an X.509 certificate, and encryption with it: RSA with
 * PKCS #1 v1.5 padding (RFC 8017, 7.2.1), as Office uses for package keys.
 *
 * @module encryption/certificates
 */
import { Ole2PasswordError } from '../ole2-document-error.js';
import { base64Decode, getCrypto } from '../utils/ooxml-crypto-primitives.js';

const fail = (message: string): never => { throw new Ole2PasswordError('unsupported-encryption', message); };
interface Item { readonly tag: number; readonly body: Uint8Array; readonly end: number }

/** One DER element. */
function item(bytes: Uint8Array, at: number): Item {
	let size = bytes[at + 1] ?? NaN, start = at + 2;
	if (size >= 0x80) {
		const count = size & 0x7f;
		if (!count || count > 4) return fail('The certificate is damaged.');
		size = 0;
		for (let i = 0; i < count; i++) size = size * 256 + (bytes[start++] ?? NaN);
	}
	if (!(start + size <= bytes.length)) return fail('The certificate is damaged.');
	return { tag: bytes[at]!, body: bytes.subarray(start, start + size), end: start + size };
}
function items(bytes: Uint8Array): Item[] {
	const found: Item[] = [];
	for (let at = 0; at < bytes.length;) { const next = item(bytes, at); found.push(next); at = next.end; }
	return found;
}
const RSA = '42,134,72,134,247,13,1,1,1';

export interface RsaPublicKey { readonly modulus: Uint8Array; readonly exponent: Uint8Array }

/** DER bytes of a certificate that is given as DER or PEM. */
export function certificateBytes(input: Uint8Array | string): Uint8Array {
	const pem = typeof input === 'string' ? input : input[0] === 0x2d ? new TextDecoder().decode(input) : undefined;
	if (pem === undefined) return new Uint8Array(input as Uint8Array);
	const body = /-----BEGIN CERTIFICATE-----([\w+/=\s]+)-----END CERTIFICATE-----/.exec(pem);
	return body ? base64Decode(body[1]!.replace(/\s/g, '')) : fail('This is not a certificate.');
}

/** The RSA key of a certificate; undefined for a key of another kind. */
export function rsaPublicKey(certificate: Uint8Array): RsaPublicKey | undefined {
	const outer = item(certificate, 0), [body] = outer.tag === 0x30 ? items(outer.body) : [];
	if (body?.tag !== 0x30) return fail('This is not a certificate.');
	const fields = items(body.body), key = fields[fields[0]?.tag === 0xa0 ? 6 : 5];
	if (key?.tag !== 0x30) return fail('This is not a certificate.');
	const [algorithm, bits] = items(key.body);
	if (!algorithm || bits?.tag !== 3) return fail('The certificate is damaged.');
	if (items(algorithm.body)[0]?.body.join() !== RSA) return undefined;
	const [modulus, exponent] = items(item(bits.body, 1).body);
	if (modulus?.tag !== 2 || exponent?.tag !== 2) return fail('The certificate is damaged.');
	const trim = (bytes: Uint8Array): Uint8Array => bytes.subarray(bytes.findIndex((byte) => byte !== 0));
	return { modulus: trim(modulus.body), exponent: trim(exponent.body) };
}

const numberOf = (bytes: Uint8Array): bigint => bytes.reduce((value, byte) => (value << 8n) | BigInt(byte), 0n);

/** Encrypt a short message, such as a key, for the holder of the private key. */
export function rsaEncrypt({ modulus, exponent }: RsaPublicKey, message: Uint8Array): Uint8Array {
	const size = modulus.length;
	if (size < 128 || size > 2048 || exponent.length > 8) return fail('An RSA key has 1024 to 16384 bits.');
	if (message.length > size - 11) return fail('The RSA key is too short.');
	const block = new Uint8Array(size);
	block[1] = 2;
	const padding = block.subarray(2, size - message.length - 1);
	getCrypto().getRandomValues(padding);
	for (let i = 0; i < padding.length; i++) while (padding[i] === 0) getCrypto().getRandomValues(padding.subarray(i, i + 1));
	block.set(message, size - message.length);
	const n = numberOf(modulus);
	let result = 1n, base = numberOf(block);
	for (let power = numberOf(exponent); power; power >>= 1n) {
		if (power & 1n) result = (result * base) % n;
		base = (base * base) % n;
	}
	const out = new Uint8Array(size);
	for (let i = size - 1; i >= 0; i--, result >>= 8n) out[i] = Number(result & 0xffn);
	return out;
}
