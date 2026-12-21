import { createHash } from 'node:crypto';
import { describe, expect, it } from 'vitest';
import {
	createCipher, openRc4, openXor, readRc4Header, XorCipher, xorArray, xorKey, xorVerifier, type BlockCipher,
} from '../src/encryption/ciphers.js';
import { md5 } from '../src/utils/digests/md5.js';
import { sha1 } from '../src/utils/digests/sha1.js';

// Expected values come from a separate transcription of the [MS-OFFCRYPTO] pseudocode
// (2.3.5.2, 2.3.6.2, 2.3.7.1 to 2.3.7.6) in Python, with hashlib for the digests.
const PASSWORD = 'Test-Pass-1';
const DATA = Uint8Array.from({ length: 40 }, (_, i) => (i * 7) & 255);
const hex = (bytes: Uint8Array) => Buffer.from(bytes).toString('hex');
const bytes = (text: string) => new Uint8Array(Buffer.from(text, 'hex'));
const ascii = (text: string) => [...Buffer.from(text, 'latin1')];
const code = (run: () => unknown) => {
	try { run(); } catch (error) { return (error as { code?: string }).code; }
	return undefined;
};

describe('digests', () => {
	it('match the platform for every padding length', () => {
		for (const size of [0, 1, 3, 55, 56, 57, 63, 64, 65, 119, 120, 336, 1000]) {
			const data = Uint8Array.from({ length: size }, (_, i) => (i * 31) & 255);
			expect(hex(md5(data))).toBe(createHash('md5').update(data).digest('hex'));
			expect(hex(sha1(data))).toBe(createHash('sha1').update(data).digest('hex'));
		}
	});
});

describe('RC4 schemes', () => {
	const RC4 = '01000100000102030405060708090a0b0c0d0e0f9b2919befe784d0fe80dc87f05960633530f12364d463106c426951e71be3d62';
	const CRYPTO_API = [
		[40, '020002000c000000320000000c0000000000000001680000048000002800000001000000000000000000000054006500730074002000430053005000000010000000000102030405060708090a0b0c0d0e0fbda67dca3bc0fe4512b86a398301c6351400000024a1f8d659b91bd6808446dcf5c8097cbcb21455', '35367776ccc194243bf97281a0046e0b5be507c1bffe885df44a29c1da032dbe407496afee62be7b'],
		[56, '020002000c000000320000000c0000000000000001680000048000003800000001000000000000000000000054006500730074002000430053005000000010000000000102030405060708090a0b0c0d0e0fb1aaef9430d031a9b3e5fd7938c3eea014000000cd2713576f1c171670126424459e5bbcc3c40f45', '00c20534f39a1c11cbe21311929ecb450e09380a78024274707ff7023a06959f79e208a8a4371383'],
		[128, '020002000c000000320000000c0000000000000001680000048000008000000001000000000000000000000054006500730074002000430053005000000010000000000102030405060708090a0b0c0d0e0f3b1f2de25f5248c8179e2398cbd8f02b14000000d85cd968ef88a4c5df35ff164a4c607be59edd8e', '43d58c88599ecef8b49eadbd1361c970bc34f0c3bc6f5c2733b2c78e62e0975bef41a6bfe60a77d2'],
	] as const;
	it('opens a 40-bit Office binary RC4 header and derives its block keys', () => {
		const cipher = openRc4(bytes(RC4), PASSWORD);
		expect(cipher.parameters).toEqual({ scheme: 'rc4', keyBits: 40, encryptsProperties: false });
		expect(hex(cipher.block(DATA, 3))).toBe('a733af48adc47fb3f2ee304d75d8afe34fa7a0db27525832d958739f62c68c997c4da4a00edc5eef');
	});
	it.each(CRYPTO_API)('opens an RC4 CryptoAPI header with a %i-bit key', (keyBits, header, expected) => {
		const cipher = openRc4(bytes(header), PASSWORD);
		expect(cipher.parameters).toEqual({ scheme: 'rc4-cryptoapi', keyBits, encryptsProperties: false, version: 2, provider: 'Test CSP' });
		expect(hex(cipher.block(DATA, 3))).toBe(expected);
	});
	it('reads the example header of [MS-OFFCRYPTO] 3.10.1 and rejects a password that does not match', () => {
		const example = bytes('01000100c4dc85699113ec1cf1e529060e4900b3f353bb803663cde3ddf2d1cb10239b5a398feac243ecf44b9a62291b1a4c9dcd');
		expect(hex(readRc4Header(example).salt)).toBe('c4dc85699113ec1cf1e529060e4900b3');
		expect(code(() => openRc4(example, PASSWORD))).toBe('wrong-password');
	});
	it('changes key at each block, counted from the start of the stream', () => {
		const cipher = openRc4(bytes(RC4), PASSWORD), data = new Uint8Array(1300).fill(7);
		const out = cipher.stream(data, 512);
		expect(out.subarray(1024)).toEqual(cipher.block(data.subarray(1024), 2));
		expect(cipher.stream(out, 512)).toEqual(data);
	});
	it.each([['rc4', 40], ['rc4-cryptoapi', 40], ['rc4-cryptoapi', 56], ['rc4-cryptoapi', 128]] as const)('creates %s headers with %i bits that only their password opens', (scheme, keyBits) => {
		const parameters = { scheme, keyBits, encryptsProperties: false };
		const one = createCipher('p\u00e4ss \u5bc6', parameters) as BlockCipher, two = createCipher('p\u00e4ss \u5bc6', parameters) as BlockCipher;
		expect(hex(one.header)).not.toBe(hex(two.header));
		const opened = openRc4(one.header, 'p\u00e4ss \u5bc6');
		expect(opened.parameters).toMatchObject(parameters);
		expect(opened.block(one.block(DATA, 9), 9)).toEqual(DATA);
		for (const wrong of ['', 'p\u00e4ss', 'x'.repeat(256)]) expect(code(() => openRc4(one.header, wrong))).toBe('wrong-password');
		expect(code(() => createCipher('', parameters))).toBe('invalid-password');
		expect(code(() => createCipher('x'.repeat(256), parameters))).toBe('invalid-password');
	});
	it('refuses truncated headers and other algorithms', () => {
		const header = bytes(CRYPTO_API[2][1]);
		for (let size = 0; size < header.length; size++) expect(code(() => readRc4Header(header.subarray(0, size)))).toBe('unsupported-encryption');
		const patched = (at: number, value: number) => { const copy = new Uint8Array(header); new DataView(copy.buffer).setUint32(at, value, true); return copy; };
		// AES flag, AES algorithm, other hash, odd key size, oversized header, other salt size, other version.
		for (const [at, value] of [[12, 0x24], [20, 0x660e], [24, 0x800c], [28, 41], [28, 256], [8, 0xffffffff], [62, 32], [0, 0x20005]] as const)
			expect(code(() => readRc4Header(patched(at, value)))).toBe('unsupported-encryption');
	});
});

describe('XOR obfuscation', () => {
	it.each([
		['Test-Pass-1', 0x6de5, 0xc387, 'd8044b8c649e420f4b206a6b0d49af49', '9ea2cee9a30e2e2b4e4881718e20c04990acc0fbb11838395c5a9f6f9c32d65f82bed2f5bf0a2a2f', '0003459978bd683e731f2c265912cd20a8733509e80dd8aee38fdcd6c9827d9038e3a579989d481e'],
		['abc', 0x514a, 0xcc1a, '95999475da577857da7465a87a2f2577', '57989678f701ed5c28c2bf3c13ff39f75996986ae517fb4e3ad0a12201ed2fe14b848a64eb05e958', '009e9a60c6745266e24b23e52e74471ee5eeeaf056c4e2f672dbd315bee4f7ae757e7a8026547246'],
		['abcd', 0x2cf6, 0xca5d, 'cb27ca24a6e9844b84e9a7567b49fc16', 'e9648a266ac3135d4e1bde62ada1688be76a843478d5054f5c09c07cbfb37e9df578963a76c71759', '0020c431bacaae7abcd6e11b2f129e7fbb50b4a12a7a1eea2c4611ebbf822ecf2bc024d15aea8e5a'],
		['fifteen-letters', 0x81d8, 0xc8e4, '5f745ffade725b565a7256fadef9d51d', '72bb97f8f132bff8fe32d5f6fe34b6f37cb599eae324a9eaec20cbe8ec26a0e56ea78be4ed36bbfc', '007351efc2517167624d10b78aa2b7742f03217f52e1c1f7f2dde0471a3207c4bf93b10f22715147'],
	] as const)('derives the key, verifier and array of %s', (password, key, verifier, array, records, stream) => {
		const input = ascii(password), cipher = new XorCipher(input);
		expect([xorKey(input), xorVerifier(input), hex(xorArray(input))]).toEqual([key, verifier, array]);
		expect(hex(cipher.records(DATA, 5, 'encrypt'))).toBe(records);
		expect(cipher.records(bytes(records), 5, 'decrypt')).toEqual(DATA);
		expect(hex(cipher.stream(DATA))).toBe(stream);
		expect(cipher.stream(bytes(stream))).toEqual(DATA);
		expect(openXor(key, verifier, password).array).toEqual(cipher.array);
		expect(code(() => openXor(key, verifier, `${password}x`))).toBe('wrong-password');
	});
	it('gives the well-known verifiers of the legacy password hash', () => {
		expect([xorVerifier(ascii('password')), xorVerifier(ascii('test'))]).toEqual([0x83af, 0xcbeb]);
	});
	it('takes 15 characters, truncating only where Word does', () => {
		const word = new XorCipher(ascii('fifteen-letters'));
		expect(openXor(word.key, word.verifier, 'fifteen-letters and more', true).array).toEqual(word.array);
		expect(code(() => openXor(word.key, word.verifier, 'fifteen-letters and more'))).toBe('wrong-password');
		expect(code(() => createCipher('sixteen-letters!', { scheme: 'xor', keyBits: 16, encryptsProperties: false }))).toBe('invalid-password');
	});
	it('accepts both single-byte forms of a password when reading', () => {
		const ansi = new XorCipher([0x80, 0x61]), low = new XorCipher([0xac, 0x61]);
		expect(openXor(ansi.key, ansi.verifier, '\u20aca').array).toEqual(ansi.array);
		expect(openXor(low.key, low.verifier, '\u20aca').array).toEqual(low.array);
	});
});
