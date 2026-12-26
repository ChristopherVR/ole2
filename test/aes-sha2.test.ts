import { createCipheriv, createHash, createHmac } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import { AesKey } from '../src/utils/aes.js';
import { hmacSync } from '../src/utils/digests/hmac.js';
import { sha256, sha384, sha512 } from '../src/utils/digests/sha2.js';

/** Bytes that look random but are the same in every run. */
const bytes = (length: number, seed: number): Uint8Array => {
	const out = new Uint8Array(length);
	for (let i = 0, x = seed * 7919 + 1; i < length; i++) out[i] = (x = (x * 1103515245 + 12345) % 0x7fffffff) >>> 11;
	return out;
};
const plain = (value: Uint8Array): Uint8Array => new Uint8Array(value);

describe('synchronous SHA-2, HMAC and AES', () => {
	it.each([['sha256', sha256, 64], ['sha384', sha384, 128], ['sha512', sha512, 128]] as const)('%s agrees with OpenSSL at every padding length', (name, digest, block) => {
		for (let length = 0; length < 300; length++) {
			const data = bytes(length, length);
			expect(plain(digest(data))).toEqual(plain(createHash(name).update(data).digest()));
		}
		for (const size of [0, 20, block, block + 1])
			expect(plain(hmacSync(digest, block, bytes(size, 3), bytes(500, 4)))).toEqual(plain(createHmac(name, bytes(size, 3)).update(bytes(500, 4)).digest()));
	});

	it.each([128, 192, 256])('AES-%i agrees with OpenSSL', (bits) => {
		for (let seed = 0; seed < 20; seed++) {
			const key = bytes(bits / 8, seed), iv = bytes(16, seed + 50), data = bytes(16 * ((seed % 5) + 1), seed + 100), aes = new AesKey(key);
			const reference = (mode: string): Uint8Array => {
				const cipher = createCipheriv(`aes-${bits}-${mode}`, key, mode === 'ecb' ? null : iv);
				cipher.setAutoPadding(false);
				return plain(Buffer.concat([cipher.update(data), cipher.final()]));
			};
			expect(aes.encryptEcb(data)).toEqual(reference('ecb'));
			expect(aes.decryptEcb(reference('ecb'))).toEqual(data);
			expect(aes.encryptCbc(data, iv)).toEqual(reference('cbc'));
			expect(aes.decryptCbc(reference('cbc'), iv)).toEqual(data);
			expect(aes.cfb8(data, iv, 'encrypt')).toEqual(reference('cfb8'));
			expect(aes.cfb8(reference('cfb8'), iv, 'decrypt')).toEqual(data);
		}
		expect(() => new AesKey(new Uint8Array(15))).toThrow(RangeError);
	});
});
