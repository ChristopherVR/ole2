/**
 * The password schemes of the binary Office formats ([MS-OFFCRYPTO] 2.3.5 to
 * 2.3.7): RC4 CryptoAPI, 40-bit Office binary RC4 and XOR obfuscation.
 *
 * A cipher is made from a header read out of a file, which also checks the
 * password, or created with a fresh salt and verifier. It knows nothing about
 * the file formats; the modules next to it apply it to streams and records.
 * A wrong password is only ever reported: nothing here searches for one.
 *
 * @module encryption/ciphers
 */

import { encodeCp1252 } from '../ole-document-doc-cp1252.js';
import { RC4_ALG_ID } from '../ppt/crypto-constants.js';
import { rc4CryptoApiBlockKeySync, rc4CryptoApiKeyBaseSync } from '../ppt/rc4-cryptoapi-key.js';
import { md5 } from '../utils/digests/md5.js';
import { sha1 } from '../utils/digests/sha1.js';
import {
	concatArrays,
	encodePasswordUtf16LE,
	getCrypto,
	uint32LE,
} from '../utils/ooxml-crypto-primitives.js';
import { rc4Cipher } from '../utils/rc4-cipher.js';
import { Ole2PasswordError } from '../ole2-document-error.js';

export type OfficeEncryptionScheme = 'xor' | 'rc4' | 'rc4-cryptoapi';

/** Scheme parameters that carry over when a file is protected again. */
export interface CipherParameters {
	scheme: OfficeEncryptionScheme;
	/** RC4 key size in bits; 16 for the XOR key. */
	keyBits: number;
	/** Whether the document properties are encrypted too (RC4 CryptoAPI only). */
	encryptsProperties: boolean;
	/** EncryptionVersionInfo.vMajor and CSP name of an RC4 CryptoAPI header. */
	version?: number;
	provider?: string;
}

const DEFAULT_PROVIDER = 'Microsoft Enhanced Cryptographic Provider v1.0';
const FLAG_CRYPTOAPI = 0x04;
const FLAG_PLAIN_PROPERTIES = 0x08;
const FLAG_AES = 0x20;
const ALG_SHA1 = 0x8004;
const MAX_PASSWORD = 255;
const MAX_XOR_PASSWORD = 15;
const RC4_HEADER_SIZE = 52;
const MAX_CRYPTOAPI_HEADER = 4096;

const random = (size: number): Uint8Array => getCrypto().getRandomValues(new Uint8Array(size));
const viewOf = (bytes: Uint8Array): DataView =>
	new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean =>
	a.length === b.length && a.every((value, i) => value === b[i]);
const unsupported = (message: string): never => {
	throw new Ole2PasswordError('unsupported-encryption', message);
};
const wrongPassword = (): never => {
	throw new Ole2PasswordError('wrong-password', 'The password is incorrect.');
};

/** RC4 with a key per block, for both RC4 schemes. */
export class BlockCipher {
	constructor(
		readonly parameters: CipherParameters,
		/** The serialized encryption header, stored in the clear. */
		readonly header: Uint8Array,
		readonly key: (block: number) => Uint8Array,
	) {}

	/**
	 * Encrypt or decrypt a stream whose key changes every `blockSize` bytes,
	 * counted from its first byte.
	 */
	stream(bytes: Uint8Array, blockSize: number): Uint8Array {
		const out = new Uint8Array(bytes.length);
		for (let at = 0, block = 0; at < bytes.length; at += blockSize, block++)
			out.set(rc4Cipher(this.key(block), bytes.subarray(at, at + blockSize)), at);
		return out;
	}
	/** Encrypt or decrypt data that is one RC4 stream under one block's key. */
	block(bytes: Uint8Array, block: number): Uint8Array {
		return rc4Cipher(this.key(block), bytes);
	}
}

/** Whether the block-0 key opens the verifier: one RC4 stream over verifier and hash. */
function verifies(
	key: Uint8Array,
	verifier: Uint8Array,
	hash: Uint8Array,
	digest: (data: Uint8Array) => Uint8Array,
): boolean {
	const plain = rc4Cipher(key, concatArrays(verifier, hash));
	return sameBytes(digest(plain.subarray(0, 16)), plain.subarray(16));
}

function checkRc4Password(password: string): void {
	if (!password.length || password.length > MAX_PASSWORD)
		throw new Ole2PasswordError('invalid-password', `A password has 1 to ${MAX_PASSWORD} characters.`);
}

/** [MS-OFFCRYPTO] 2.3.6.2. */
function rc4Keys(password: string, salt: Uint8Array): (block: number) => Uint8Array {
	const seed = concatArrays(md5(encodePasswordUtf16LE(password)).subarray(0, 5), salt);
	const base = md5(concatArrays(...Array<Uint8Array>(16).fill(seed))).subarray(0, 5);
	return (block) => md5(concatArrays(base, uint32LE(block)));
}

const cryptoApiKeys = (password: string, salt: Uint8Array, keyBits: number) => {
	const base = rc4CryptoApiKeyBaseSync(password, salt);
	return (block: number): Uint8Array => rc4CryptoApiBlockKeySync(base, keyBits, block);
};

interface Rc4Header {
	parameters: CipherParameters;
	size: number;
	salt: Uint8Array;
	verifier: Uint8Array;
	verifierHash: Uint8Array;
}

/** Parse an RC4 header ([MS-OFFCRYPTO] 2.3.5.1 or 2.3.6.1) without checking a password. */
export function readRc4Header(bytes: Uint8Array): Rc4Header {
	const view = viewOf(bytes);
	if (bytes.length < 4) unsupported('The encryption header is truncated.');
	const major = view.getUint16(0, true), minor = view.getUint16(2, true);
	if (major === 1 && minor === 1) {
		if (bytes.length < RC4_HEADER_SIZE) unsupported('The encryption header is truncated.');
		return {
			parameters: { scheme: 'rc4', keyBits: 40, encryptsProperties: false },
			size: RC4_HEADER_SIZE,
			salt: bytes.subarray(4, 20),
			verifier: bytes.subarray(20, 36),
			verifierHash: bytes.subarray(36, 52),
		};
	}
	if (major < 2 || major > 4 || minor !== 2)
		unsupported(`Encryption version ${major}.${minor} is not supported.`);
	const headerSize = bytes.length < 12 ? 0 : view.getUint32(8, true);
	const verifierAt = 12 + headerSize;
	if (headerSize < 32 || headerSize > MAX_CRYPTOAPI_HEADER || bytes.length < verifierAt + 60)
		unsupported('The encryption header is truncated.');
	const flags = view.getUint32(12, true);
	const algorithm = view.getUint32(20, true), hash = view.getUint32(24, true);
	const keyBits = view.getUint32(28, true) || 40;
	if (!(flags & FLAG_CRYPTOAPI) || flags & FLAG_AES || ![0, RC4_ALG_ID].includes(algorithm))
		unsupported('Only RC4 encryption is supported in binary Office files.');
	if (![0, ALG_SHA1].includes(hash) || keyBits < 40 || keyBits > 128 || keyBits % 8)
		unsupported('The encryption header has an unsupported hash or key size.');
	if (view.getUint32(verifierAt, true) !== 16 || view.getUint32(verifierAt + 36, true) !== 20)
		unsupported('The encryption verifier has an unsupported size.');
	let provider = '';
	for (let at = 44; at + 2 <= verifierAt; at += 2) {
		const code = view.getUint16(at, true);
		if (!code) break;
		provider += String.fromCharCode(code);
	}
	return {
		parameters: {
			scheme: 'rc4-cryptoapi',
			keyBits,
			encryptsProperties: !(flags & FLAG_PLAIN_PROPERTIES),
			version: major,
			provider,
		},
		size: verifierAt + 60,
		salt: bytes.subarray(verifierAt + 4, verifierAt + 20),
		verifier: bytes.subarray(verifierAt + 20, verifierAt + 36),
		verifierHash: bytes.subarray(verifierAt + 40, verifierAt + 60),
	};
}

/** Open an RC4 header with the caller's password. */
export function openRc4(bytes: Uint8Array, password: string): BlockCipher {
	const header = readRc4Header(bytes);
	if (!password.length || password.length > MAX_PASSWORD) wrongPassword();
	const { parameters, salt, verifier, verifierHash } = header;
	const legacy = parameters.scheme === 'rc4';
	const key = legacy
		? rc4Keys(password, salt)
		: cryptoApiKeys(password, salt, parameters.keyBits);
	if (!verifies(key(0), verifier, verifierHash, legacy ? md5 : sha1)) wrongPassword();
	return new BlockCipher(parameters, new Uint8Array(bytes.subarray(0, header.size)), key);
}

/** A new RC4 cipher with a random salt and verifier. */
export function createRc4(password: string, parameters: CipherParameters): BlockCipher {
	checkRc4Password(password);
	const salt = random(16), verifier = random(16);
	if (parameters.scheme === 'rc4') {
		const key = rc4Keys(password, salt);
		const header = concatArrays(
			new Uint8Array([1, 0, 1, 0]),
			salt,
			rc4Cipher(key(0), concatArrays(verifier, md5(verifier))),
		);
		return new BlockCipher({ ...parameters, keyBits: 40, encryptsProperties: false }, header, key);
	}
	const { keyBits } = parameters;
	if (!Number.isInteger(keyBits) || keyBits < 40 || keyBits > 128 || keyBits % 8)
		unsupported('RC4 key sizes are 40 to 128 bits in steps of 8.');
	const key = cryptoApiKeys(password, salt, keyBits);
	const flags = FLAG_CRYPTOAPI | (parameters.encryptsProperties ? 0 : FLAG_PLAIN_PROPERTIES);
	const provider = encodePasswordUtf16LE(`${parameters.provider || DEFAULT_PROVIDER}\0`);
	const fields = [flags, 0, RC4_ALG_ID, ALG_SHA1, keyBits, 1, 0, 0].map(uint32LE);
	const header = concatArrays(
		new Uint8Array([parameters.version ?? 4, 0, 2, 0]),
		uint32LE(flags),
		uint32LE(32 + provider.length),
		...fields,
		provider,
		uint32LE(16),
		salt,
		rc4Cipher(key(0), concatArrays(verifier, sha1(verifier))),
	);
	// The hash size field sits, in the clear, between the two encrypted values.
	const at = header.length - 20;
	return new BlockCipher(
		parameters,
		concatArrays(header.subarray(0, at), uint32LE(20), header.subarray(at)),
		key,
	);
}

// XOR obfuscation ([MS-OFFCRYPTO] 2.3.7).

const PAD = [
	0xbb, 0xff, 0xff, 0xba, 0xff, 0xff, 0xb9, 0x80, 0x00, 0xbe, 0x0f, 0x00, 0xbf, 0x0f, 0x00,
];
const INITIAL_CODE = [
	0xe1f0, 0x1d0f, 0xcc9c, 0x84c0, 0x110c, 0x0e10, 0xf1ce, 0x313e, 0x1872, 0xe139, 0xd40f, 0x84f9,
	0x280c, 0xa96a, 0x4ec3,
];
const XOR_MATRIX = [
	0xaefc, 0x4dd9, 0x9bb2, 0x2745, 0x4e8a, 0x9d14, 0x2a09, 0x7b61, 0xf6c2, 0xfda5, 0xeb6b, 0xc6f7,
	0x9dcf, 0x2bbf, 0x4563, 0x8ac6, 0x05ad, 0x0b5a, 0x16b4, 0x2d68, 0x5ad0, 0x0375, 0x06ea, 0x0dd4,
	0x1ba8, 0x3750, 0x6ea0, 0xdd40, 0xd849, 0xa0b3, 0x5147, 0xa28e, 0x553d, 0xaa7a, 0x44d5, 0x6f45,
	0xde8a, 0xad35, 0x4a4b, 0x9496, 0x390d, 0x721a, 0xeb23, 0xc667, 0x9cef, 0x29ff, 0x53fe, 0xa7fc,
	0x5fd9, 0x47d3, 0x8fa6, 0x0f6d, 0x1eda, 0x3db4, 0x7b68, 0xf6d0, 0xb861, 0x60e3, 0xc1c6, 0x93ad,
	0x377b, 0x6ef6, 0xddec, 0x45a0, 0x8b40, 0x06a1, 0x0d42, 0x1a84, 0x3508, 0x6a10, 0xaa51, 0x4483,
	0x8906, 0x022d, 0x045a, 0x08b4, 0x1168, 0x76b4, 0xed68, 0xcaf1, 0x85c3, 0x1ba7, 0x374e, 0x6e9c,
	0x3730, 0x6e60, 0xdcc0, 0xa9a1, 0x4363, 0x86c6, 0x1dad, 0x3331, 0x6662, 0xccc4, 0x89a9, 0x0373,
	0x06e6, 0x0dcc, 0x1021, 0x2042, 0x4084, 0x8108, 0x1231, 0x2462, 0x48c4,
];

const rotateRight = (byte: number, by: number): number =>
	((byte >>> by) | (byte << (8 - by))) & 0xff;

/** CreatePasswordVerifier_Method1 (2.3.7.1). */
export function xorVerifier(password: readonly number[]): number {
	let verifier = 0;
	for (const byte of [password.length, ...password].reverse())
		verifier = (((verifier >>> 14) & 1) | ((verifier << 1) & 0x7fff)) ^ byte;
	return verifier ^ 0xce4b;
}

/** CreateXorKey_Method1 (2.3.7.2). */
export function xorKey(password: readonly number[]): number {
	let key = INITIAL_CODE[password.length - 1]!, element = XOR_MATRIX.length - 1;
	for (const byte of [...password].reverse())
		for (let bit = 0; bit < 7; bit++, element--)
			if ((byte << bit) & 0x40) key ^= XOR_MATRIX[element]!;
	return key;
}

/** CreateXorArray_Method1 and _Method2, which give the same array. */
export function xorArray(password: readonly number[]): Uint8Array {
	const key = xorKey(password);
	return Uint8Array.from({ length: 16 }, (_, i) =>
		rotateRight((password[i] ?? PAD[i - password.length]!) ^ (i % 2 ? key >>> 8 : key & 0xff), 1),
	);
}

/** Single-byte forms of a password: the low bytes (2.3.7.4), then code page 1252. */
function xorPasswords(password: string): number[][] {
	const low = Array.from({ length: password.length }, (_, i) => {
		const code = password.charCodeAt(i);
		return code & 0xff || code >>> 8;
	});
	const ansi = encodeCp1252(password);
	return ansi ? [low, [...ansi]] : [low];
}

export class XorCipher {
	readonly parameters: CipherParameters = {
		scheme: 'xor',
		keyBits: 16,
		encryptsProperties: false,
	};
	readonly key: number;
	readonly verifier: number;
	readonly array: Uint8Array;
	constructor(password: readonly number[]) {
		this.key = xorKey(password);
		this.verifier = xorVerifier(password);
		this.array = xorArray(password);
	}

	/** Method 1 (2.3.7.3), used by Excel. `index` is the array index of the first byte. */
	records(bytes: Uint8Array, index: number, mode: 'encrypt' | 'decrypt'): Uint8Array {
		return bytes.map((byte, i) => {
			const mask = this.array[(index + i) & 15]!;
			return mode === 'encrypt' ? rotateRight(byte, 3) ^ mask : rotateRight(byte ^ mask, 5);
		});
	}
	/** Method 2 (2.3.7.6), used by Word; its own inverse. */
	stream(bytes: Uint8Array): Uint8Array {
		return bytes.map((byte, i) => {
			const mask = this.array[i & 15]!;
			return byte === 0 || byte === mask ? byte : byte ^ mask;
		});
	}
}

/** Open XOR obfuscation. Word uses the first 15 characters of a longer password. */
export function openXor(
	key: number,
	verifier: number,
	password: string,
	truncate = false,
): XorCipher {
	const candidates = xorPasswords(password).map((bytes) =>
		truncate ? bytes.slice(0, MAX_XOR_PASSWORD) : bytes,
	);
	for (const bytes of candidates) {
		if (!bytes.length || bytes.length > MAX_XOR_PASSWORD) continue;
		if (xorKey(bytes) === key && xorVerifier(bytes) === verifier) return new XorCipher(bytes);
	}
	return wrongPassword();
}

export function createXor(password: string): XorCipher {
	if (!password.length || password.length > MAX_XOR_PASSWORD)
		throw new Ole2PasswordError(
			'invalid-password',
			`XOR obfuscation takes a password of 1 to ${MAX_XOR_PASSWORD} characters.`,
		);
	return new XorCipher(xorPasswords(password)[0]!);
}

export type OfficeCipher = BlockCipher | XorCipher;
export function createCipher(password: string, parameters: CipherParameters): OfficeCipher {
	return parameters.scheme === 'xor' ? createXor(password) : createRc4(password, parameters);
}
