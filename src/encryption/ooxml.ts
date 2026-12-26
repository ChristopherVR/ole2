/**
 * Encrypted Office Open XML packages ([MS-OFFCRYPTO] 2.3.4): standard
 * encryption, which Office 2007 writes, and agile encryption, which later
 * versions write. The package is a zip file and is only handed through.
 *
 * @module encryption/ooxml
 */
import { Ole2PasswordError } from '../ole2-document-error.js';
import { buildCompoundFile } from '../ole2-tree-write.js';
import { AesKey } from '../utils/aes.js';
import { hmacSync } from '../utils/digests/hmac.js';
import { sha1 } from '../utils/digests/sha1.js';
import { sha256, sha384, sha512 } from '../utils/digests/sha2.js';
import { concatArrays, encodePasswordUtf16LE, getCrypto, uint32LE } from '../utils/ooxml-crypto-primitives.js';
import { dataSpaces, readAgileHeader, writeAgileHeader, type AgileHeader, type AgileSettings, type CertificateKey } from './ooxml-parts.js';

export type OoxmlEncryptionScheme = 'standard' | 'agile';
export type OoxmlEncryptionHash = 'sha1' | 'sha256' | 'sha384' | 'sha512';
export interface OoxmlParameters {
	readonly scheme: OoxmlEncryptionScheme;
	readonly keyBits: number;
	readonly hash: OoxmlEncryptionHash;
	/** How often the password is hashed. */
	readonly spinCount: number;
}
export interface OoxmlProtection {
	readonly parameters: OoxmlParameters;
	/** Decrypt the package. */
	open(password: string): Uint8Array;
}

interface Digest {
	readonly name: string;
	readonly run: (data: Uint8Array) => Uint8Array;
	readonly size: number;
	readonly block: number;
}
const DIGESTS: Readonly<Record<OoxmlEncryptionHash, Digest>> = {
	sha1: { name: 'SHA1', run: sha1, size: 20, block: 64 },
	sha256: { name: 'SHA256', run: sha256, size: 32, block: 64 },
	sha384: { name: 'SHA384', run: sha384, size: 48, block: 128 },
	sha512: { name: 'SHA512', run: sha512, size: 64, block: 128 },
};
const AES_ALGORITHMS: Readonly<Record<number, number>> = { 0x660e: 128, 0x660f: 192, 0x6610: 256 };
const FLAG_CRYPTOAPI = 0x04, FLAG_EXTERNAL = 0x10, FLAG_AES = 0x20, FLAG_AGILE = 0x40;
const ALG_SHA1 = 0x8004, PROVIDER_AES = 24;
const PROVIDER = 'Microsoft Enhanced RSA and AES Cryptographic Provider';
const STANDARD_SPINS = 50_000, DEFAULT_SPINS = 100_000, MAX_SPINS = 10_000_000;
const SEGMENT = 4096, BLOCK = 16;
const MAX_PASSWORD = 255, MAX_HEADER = 1 << 20;
const [VERIFIER_INPUT, VERIFIER_HASH, KEY_VALUE, HMAC_KEY, HMAC_VALUE] = [
	[0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79], [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e], [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6],
	[0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6], [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33],
].map((bytes) => Uint8Array.from(bytes)) as [Uint8Array, Uint8Array, Uint8Array, Uint8Array, Uint8Array];

const unsupported = (message: string): never => {
	throw new Ole2PasswordError('unsupported-encryption', message);
};
const random = (size: number): Uint8Array => getCrypto().getRandomValues(new Uint8Array(size));
const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
const sameBytes = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && a.every((value, i) => value === b[i]);
/** Cut to a size, or fill up with `fill`. */
const fit = (bytes: Uint8Array, size: number, fill: number): Uint8Array => {
	const out = new Uint8Array(size).fill(fill);
	out.set(bytes.subarray(0, size));
	return out;
};
const wholeBlocks = (bytes: Uint8Array): Uint8Array => (bytes.length % BLOCK ? fit(bytes, Math.ceil(bytes.length / BLOCK) * BLOCK, 0) : bytes);

/** Salt and password hashed once, and then `spins` times with a counter. */
function spinPassword(password: string, salt: Uint8Array, spins: number, digest: Digest): Uint8Array {
	const round = new Uint8Array(4 + digest.size), counter = viewOf(round);
	round.set(digest.run(concatArrays(salt, encodePasswordUtf16LE(password))), 4);
	for (let i = 0; i < spins; i++) {
		counter.setUint32(0, i, true);
		round.set(digest.run(round), 4);
	}
	return round.slice(4);
}

/** The stored package: its size in eight bytes, then the encrypted blocks. */
function packageBody(stream: Uint8Array): { size: number; body: Uint8Array } {
	if (stream.length < 8) unsupported('The encrypted package is truncated.');
	const view = viewOf(stream), size = view.getUint32(0, true) + view.getUint32(4, true) * 0x100000000;
	// Some writers leave out the padding of the last segment, so only whole blocks count.
	const body = stream.subarray(8, 8 + Math.floor((stream.length - 8) / BLOCK) * BLOCK);
	if (size > body.length) unsupported('The encrypted package is truncated.');
	return { size, body };
}
const withSize = (size: number, body: Uint8Array): Uint8Array => concatArrays(uint32LE(size % 0x100000000), uint32LE(Math.floor(size / 0x100000000)), body);

// Standard encryption ([MS-OFFCRYPTO] 2.3.4.5 to 2.3.4.9).

function standardKey(password: string, salt: Uint8Array, keyBits: number): AesKey {
	const hash = sha1(concatArrays(spinPassword(password, salt, STANDARD_SPINS, DIGESTS.sha1), uint32LE(0)));
	const masked = (mask: number): Uint8Array => {
		const block = new Uint8Array(64).fill(mask);
		hash.forEach((byte, i) => (block[i] = byte ^ mask));
		return sha1(block);
	};
	return new AesKey(concatArrays(masked(0x36), masked(0x5c)).subarray(0, keyBits / 8));
}

function readStandard(info: Uint8Array, stream: Uint8Array): OoxmlProtection {
	const view = viewOf(info), headerSize = info.length < 12 ? 0 : view.getUint32(8, true), at = 12 + headerSize;
	if (headerSize < 32 || headerSize > MAX_HEADER || info.length < at + 72) unsupported('The encryption header is truncated.');
	const flags = view.getUint32(12, true), algorithm = view.getUint32(20, true), hash = view.getUint32(24, true), keyBits = view.getUint32(28, true);
	if (flags & FLAG_EXTERNAL || !(flags & FLAG_CRYPTOAPI) || !(flags & FLAG_AES) || ![0, ALG_SHA1].includes(hash) || ![128, 192, 256].includes(keyBits) || (algorithm && AES_ALGORITHMS[algorithm] !== keyBits))
		unsupported('Only AES with SHA-1 is supported in standard encryption.');
	if (view.getUint32(at, true) !== 16 || view.getUint32(at + 36, true) !== 20) unsupported('The encryption verifier has an unsupported size.');
	return {
		parameters: { scheme: 'standard', keyBits, hash: 'sha1', spinCount: STANDARD_SPINS },
		open(password) {
			const key = standardKey(password, info.subarray(at + 4, at + 20), keyBits);
			const verifier = key.decryptEcb(info.subarray(at + 20, at + 36)), expected = key.decryptEcb(info.subarray(at + 40, at + 72));
			if (!sameBytes(sha1(verifier), expected.subarray(0, 20))) throw new Ole2PasswordError('wrong-password', 'The password is incorrect.');
			const { size, body } = packageBody(stream);
			return key.decryptEcb(body).subarray(0, size);
		},
	};
}

function writeStandard(input: Uint8Array, password: string, keyBits: number): { info: Uint8Array; stream: Uint8Array } {
	const salt = random(16), verifier = random(16), key = standardKey(password, salt, keyBits), flags = FLAG_CRYPTOAPI | FLAG_AES;
	const algorithm = Number(Object.keys(AES_ALGORITHMS).find((id) => AES_ALGORITHMS[Number(id)] === keyBits));
	const provider = encodePasswordUtf16LE(`${PROVIDER}\0`);
	const info = concatArrays(
		Uint8Array.of(4, 0, 2, 0), uint32LE(flags), uint32LE(32 + provider.length),
		...[flags, 0, algorithm, ALG_SHA1, keyBits, PROVIDER_AES, 0, 0].map(uint32LE), provider,
		uint32LE(16), salt, key.encryptEcb(verifier), uint32LE(20), key.encryptEcb(wholeBlocks(sha1(verifier))),
	);
	return { info, stream: withSize(input.length, key.encryptEcb(wholeBlocks(input))) };
}

// Agile encryption ([MS-OFFCRYPTO] 2.3.4.10 to 2.3.4.15).

function digestOf(settings: AgileSettings): readonly [OoxmlEncryptionHash, Digest] {
	const name = settings.hash.toUpperCase().replace(/-/g, '');
	const found = (Object.entries(DIGESTS) as [OoxmlEncryptionHash, Digest][]).find(([, digest]) => digest.name === name);
	if (!found || found[1].size !== settings.hashSize) return unsupported(`The hash ${settings.hash} is not supported.`);
	if (settings.cipher !== 'AES' || ![128, 192, 256].includes(settings.keyBits) || settings.blockSize !== BLOCK) return unsupported(`The cipher ${settings.cipher} with ${settings.keyBits} bits is not supported.`);
	if (settings.chaining !== 'ChainingModeCBC' && settings.chaining !== 'ChainingModeCFB') return unsupported(`${settings.chaining} is not supported.`);
	return found;
}
const decryptWith = (settings: AgileSettings, key: Uint8Array, iv: Uint8Array, data: Uint8Array): Uint8Array =>
	settings.chaining === 'ChainingModeCFB' ? new AesKey(key).cfb8(data, iv, 'decrypt') : new AesKey(key).decryptCbc(wholeBlocks(data), iv);
const ivOf = (salt: Uint8Array, block: Uint8Array, digest: Digest): Uint8Array => fit(digest.run(concatArrays(salt, block)), BLOCK, 0x36);
const derivedKey = (spun: Uint8Array, block: Uint8Array, keyBits: number, digest: Digest): Uint8Array =>
	fit(digest.run(concatArrays(spun, block)), keyBits / 8, 0x36);

function eachSegment(body: Uint8Array, salt: Uint8Array, digest: Digest, run: (segment: Uint8Array, iv: Uint8Array) => Uint8Array): Uint8Array {
	const out = new Uint8Array(body.length);
	for (let at = 0, i = 0; at < body.length; at += SEGMENT, i++) out.set(run(body.subarray(at, at + SEGMENT), ivOf(salt, uint32LE(i), digest)), at);
	return out;
}

function agileHeader(info: Uint8Array): AgileHeader {
	try { return readAgileHeader(info.subarray(8)); } catch { return unsupported('The encryption header is damaged.'); }
}

/** Decrypt a package with its own key, once it is known to be the right one. */
function openAgile({ data, integrity }: AgileHeader, dataDigest: Digest, secret: Uint8Array, stream: Uint8Array): Uint8Array {
	if (integrity) {
		const open = (block: Uint8Array, value: Uint8Array): Uint8Array => decryptWith(data, secret, ivOf(data.salt, block, dataDigest), value).subarray(0, dataDigest.size);
		if (!sameBytes(hmacSync(dataDigest.run, dataDigest.block, open(HMAC_KEY, integrity.key), stream), open(HMAC_VALUE, integrity.value)))
			throw new Ole2PasswordError('damaged-package', 'The encrypted package was changed after it was saved.');
	}
	const { size, body } = packageBody(stream), key = new AesKey(secret);
	return eachSegment(body, data.salt, dataDigest, (segment, segmentIv) => (data.chaining === 'ChainingModeCFB' ? key.cfb8(segment, segmentIv, 'decrypt') : key.decryptCbc(segment, segmentIv))).subarray(0, size);
}

export interface AgileKeyAccess {
	readonly keyBits: number;
	readonly hash: OoxmlEncryptionHash;
	/** Whether a password opens the package as well. */
	readonly hasPassword: boolean;
	readonly certificates: readonly CertificateKey[];
	/** Undefined for a key that the certificate's verifier does not confirm. */
	open(entry: CertificateKey, secret: Uint8Array): Uint8Array | undefined;
}
/** The certificates of an agile package; undefined for other encryption. */
export function readAgileKeys(info: Uint8Array, stream: Uint8Array): AgileKeyAccess | undefined {
	if (info.length < 8 || info.length > MAX_HEADER || viewOf(info).getUint32(0, true) !== 0x00040004) return undefined;
	const header = agileHeader(info), { data, certificates = [], password } = header, [hash, digest] = digestOf(data);
	return {
		keyBits: data.keyBits, hash, hasPassword: password !== undefined, certificates,
		open: ({ certificate, verifier }, secret) =>
			secret.length === data.keyBits / 8 && sameBytes(hmacSync(digest.run, digest.block, secret, certificate), verifier) ? openAgile(header, digest, secret, stream) : undefined,
	};
}

function readAgile(info: Uint8Array, stream: Uint8Array): OoxmlProtection {
	const header = agileHeader(info), { data, password: entry } = header;
	if (!entry) return unsupported('The package can only be opened with a certificate; see decryptOfficeDocumentWithKeys.');
	const [, dataDigest] = digestOf(data), [hash, digest] = digestOf(entry);
	if (entry.spinCount > MAX_SPINS) return unsupported('The encryption header asks for too many hash rounds.');
	return {
		parameters: { scheme: 'agile', keyBits: data.keyBits, hash, spinCount: entry.spinCount },
		open(password) {
			const spun = spinPassword(password, entry.salt, entry.spinCount, digest), iv = fit(entry.salt, BLOCK, 0x36);
			const unwrap = (block: Uint8Array, value: Uint8Array): Uint8Array => decryptWith(entry, derivedKey(spun, block, entry.keyBits, digest), iv, value);
			const verifier = unwrap(VERIFIER_INPUT, entry.verifierInput).subarray(0, entry.salt.length);
			if (!sameBytes(digest.run(verifier), unwrap(VERIFIER_HASH, entry.verifierHash).subarray(0, digest.size))) throw new Ole2PasswordError('wrong-password', 'The password is incorrect.');
			const secret = unwrap(KEY_VALUE, entry.key).slice(0, data.keyBits / 8);
			if (secret.length !== data.keyBits / 8) return unsupported('The encryption header is damaged.');
			return openAgile(header, dataDigest, secret, stream);
		},
	};
}

/** A certificate, and how its public key encrypts the key of a package. */
export interface CertificateRecipient { readonly certificate: Uint8Array; wrap(key: Uint8Array): Uint8Array }

function writeAgile(input: Uint8Array, password: string, { keyBits, hash, spinCount }: OoxmlParameters, recipients: readonly CertificateRecipient[]): { info: Uint8Array; stream: Uint8Array } {
	const digest = DIGESTS[hash], secret = random(keyBits / 8);
	const settings = (): AgileSettings => ({ keyBits, blockSize: BLOCK, hash: digest.name, hashSize: digest.size, cipher: 'AES', chaining: 'ChainingModeCBC', salt: random(BLOCK) });
	const data = settings(), entry = settings(), spun = spinPassword(password, entry.salt, spinCount, digest), key = new AesKey(secret);
	const wrap = (block: Uint8Array, value: Uint8Array): Uint8Array => new AesKey(derivedKey(spun, block, keyBits, digest)).encryptCbc(wholeBlocks(value), entry.salt);
	const stream = withSize(input.length, eachSegment(wholeBlocks(input), data.salt, digest, (segment, iv) => key.encryptCbc(segment, iv)));
	const verifier = random(BLOCK), hmacKey = random(digest.size);
	const seal = (block: Uint8Array, value: Uint8Array): Uint8Array => key.encryptCbc(wholeBlocks(value), ivOf(data.salt, block, digest));
	const xml = writeAgileHeader({
		data,
		integrity: { key: seal(HMAC_KEY, hmacKey), value: seal(HMAC_VALUE, hmacSync(digest.run, digest.block, hmacKey, stream)) },
		password: { ...entry, spinCount, verifierInput: wrap(VERIFIER_INPUT, verifier), verifierHash: wrap(VERIFIER_HASH, digest.run(verifier)), key: wrap(KEY_VALUE, secret) },
		certificates: recipients.map(({ certificate, wrap: encrypt }) => ({ certificate, encryptedKey: encrypt(new Uint8Array(secret)), verifier: hmacSync(digest.run, digest.block, secret, certificate) })),
	});
	return { info: concatArrays(Uint8Array.of(4, 0, 4, 0), uint32LE(FLAG_AGILE), xml), stream };
}

/** Recognize an encrypted package by its two streams, without a password. */
export function readOoxmlProtection(info: Uint8Array, stream: Uint8Array): OoxmlProtection {
	if (info.length < 8 || info.length > MAX_HEADER) return unsupported('The encryption header is damaged.');
	const view = viewOf(info), major = view.getUint16(0, true), minor = view.getUint16(2, true);
	const found = major === 4 && minor === 4 ? readAgile(info, stream) : major >= 2 && major <= 4 && minor === 2 ? readStandard(info, stream) : unsupported(minor === 3 ? 'The package is encrypted by an extension; see decryptOfficeDocumentWithKeys.' : `Encryption version ${major}.${minor} is not supported.`);
	return {
		parameters: found.parameters,
		open(password) {
			if (!password.length || password.length > MAX_PASSWORD) throw new Ole2PasswordError('wrong-password', 'The password is incorrect.');
			return found.open(password);
		},
	};
}

/** Whether these bytes can be an Office Open XML package: a zip file with at least one entry. */
export const isZipPackage = (bytes: Uint8Array): boolean => bytes.length > 22 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 3 && bytes[3] === 4;

/** Encrypt a package and put it into a compound file. */
export function protectOoxmlPackage(input: Uint8Array, password: string, requested: Partial<OoxmlParameters>, recipients: readonly CertificateRecipient[] = []): Uint8Array {
	const scheme = requested.scheme ?? 'agile', standard = scheme === 'standard';
	const parameters: OoxmlParameters = { scheme, keyBits: requested.keyBits ?? (standard ? 128 : 256), hash: requested.hash ?? (standard ? 'sha1' : 'sha512'), spinCount: requested.spinCount ?? (standard ? STANDARD_SPINS : DEFAULT_SPINS) };
	if (!password.length || password.length > MAX_PASSWORD) throw new Ole2PasswordError('invalid-password', `A password has 1 to ${MAX_PASSWORD} characters.`);
	if (![128, 192, 256].includes(parameters.keyBits)) unsupported('AES key sizes are 128, 192 and 256 bits.');
	if (!Object.hasOwn(DIGESTS, parameters.hash)) unsupported(`The hash ${parameters.hash} is not supported.`);
	if (!Number.isInteger(parameters.spinCount) || parameters.spinCount < 0 || parameters.spinCount > MAX_SPINS) unsupported(`The number of hash rounds is 0 to ${MAX_SPINS}.`);
	if (standard && recipients.length) unsupported('Only agile encryption has keys for certificates.');
	if (standard && (parameters.hash !== 'sha1' || parameters.spinCount !== STANDARD_SPINS)) unsupported(`Standard encryption always uses SHA-1 and ${STANDARD_SPINS} hash rounds.`);
	const { info, stream } = standard ? writeStandard(input, password, parameters.keyBits) : writeAgile(input, password, parameters, recipients);
	return buildCompoundFile([{ path: ['EncryptedPackage'], data: stream }, ...dataSpaces(), { path: ['EncryptionInfo'], data: info }]);
}
