/**
 * Checks and makes digital signatures of macro projects. A signature that is
 * right says that the project is what the owner of a key signed. It does not
 * say who that is: whether to trust the certificate is up to the caller.
 *
 * @module vba-signature-check
 */

import { DER, der, DerError, derIdOf } from './der.js';
import { buildSignedData, checkSignedData, checkTimeStamp, readSignedData } from './signed-data.js';
import { concatArrays, getSubtle, uint32LE } from './utils/ooxml-crypto-primitives.js';
import { VbaBudget, VbaError, asVbaBytes, resolveVbaLimits, type VbaLimits } from './vba-limits.js';
import type { VbaPreservedEntry } from './vba-model.js';
import { SIGNED_CONTENT, signedStorage } from './vba-signature-content.js';
import { buildProjectDigest, readProjectDigest, SPC_CONTENT } from './vba-signature-digest.js';
import type { VbaSignatureKind } from './vba-signature.js';
import { vbaTreeFromBytes } from './vba-storage.js';
import { certificateKeyKind, DIGESTS, hex, readCertificate, type DigestName, type X509Certificate } from './x509-certificate.js';

export type { DigestName, X509Certificate } from './x509-certificate.js';

/** When a time stamp service saw a signature. */
export interface VbaSignatureTimestamp {
	readonly time?: Date;
	/** Whether the owner of its certificate stamped this signature; undefined when that cannot be checked here. */
	readonly valid: boolean | undefined;
	readonly certificate?: X509Certificate;
}

/** What is known of a signature. Nothing here says that its certificate can be trusted. */
export interface VbaSignatureCheck {
	readonly kind: VbaSignatureKind;
	/** Whether the project is the one that was signed, so that nobody changed it since. */
	readonly contentMatches: boolean;
	/** Algorithm of the digest of the project; undefined for one that is not known here. */
	readonly contentDigest: DigestName | undefined;
	/** Whether the owner of the certificate's key made the signature; undefined when that cannot be checked here. */
	readonly signatureValid: boolean | undefined;
	readonly certificate?: X509Certificate;
	/** All certificates that are stored with the signature, in no certain order. Their own signatures are not checked. */
	readonly certificates: readonly X509Certificate[];
	readonly timestamp?: VbaSignatureTimestamp;
}

/** Turn failures of the readers of signatures into errors of this package. */
async function guarded<T>(work: () => Promise<T>): Promise<T> {
	try {
		return await work();
	} catch (error) {
		if (error instanceof DerError) throw new VbaError('malformed-signature', `The signature of the macro project is damaged: ${error.message}`);
		throw error;
	}
}

/** Check a signature in the form of PKCS #7 against the entries of a project storage. */
export function checkVbaSignature(kind: VbaSignatureKind, signature: Uint8Array, entries: readonly VbaPreservedEntry[], budget: VbaBudget): Promise<VbaSignatureCheck> {
	return guarded(async () => {
		const data = readSignedData(signature);
		if (data.contentType !== SPC_CONTENT) throw new DerError('Signed data of something else than a macro project');
		const { algorithm, digest } = readProjectDigest(data.content.all);
		const make = DIGESTS.find(({ name }) => name === algorithm)?.make;
		const contentMatches = make !== undefined && hex(make(SIGNED_CONTENT[kind](signedStorage(entries, budget)))) === hex(digest);
		const { valid, certificate } = await checkSignedData(data);
		const stamp = await checkTimeStamp(data);
		return Object.freeze({
			kind, contentMatches, contentDigest: algorithm, signatureValid: valid,
			...(certificate ? { certificate: readCertificate(certificate) } : {}),
			certificates: Object.freeze(data.certificates.map(readCertificate)),
			...(stamp ? { timestamp: Object.freeze({ ...(stamp.time ? { time: stamp.time } : {}), valid: stamp.valid, ...(stamp.certificate ? { certificate: readCertificate(stamp.certificate) } : {}) }) } : {}),
		});
	});
}

/** Who signs. The key stays with the caller: give a key of WebCrypto, or a function that signs. */
export interface VbaSigner {
	/** The certificate of the key in DER, then those that vouch for it. */
	readonly certificates: readonly Uint8Array[];
	/** Private key for `RSASSA-PKCS1-v1_5` or `ECDSA`. */
	readonly key?: CryptoKey;
	/**
	 * Signs `data` with the key, for example in a token or on a server: RSASSA-PKCS1-v1_5,
	 * or ECDSA in the form of DER, over the digest `hash` of the data.
	 */
	readonly sign?: (data: Uint8Array, hash: DigestName) => Promise<Uint8Array>;
	/** Digest of the signature; `SHA-256`, or that of an RSA key, when it is left out. */
	readonly hash?: Exclude<DigestName, 'MD5'>;
	/**
	 * Asks a time stamp server. It gets the signature to stamp and returns the
	 * answer in DER: a token of RFC 3161, or signed data of an Authenticode server.
	 */
	readonly timestamp?: (signature: Uint8Array) => Promise<Uint8Array>;
}

const bad = (message: string): never => {
	throw new VbaError('invalid-model', message);
};

/** An ECDSA signature of WebCrypto in the form that signed data has. */
function derSignature(raw: Uint8Array): Uint8Array {
	const half = raw.length / 2;
	return der(DER.sequence, ...[raw.subarray(0, half), raw.subarray(half)].map((part) => {
		let at = 0;
		while (at < part.length - 1 && !part[at]) at++;
		return der(DER.integer, ...(part[at]! & 0x80 ? [Uint8Array.of(0)] : []), part.subarray(at));
	}));
}

/** Sign the entries of a project storage; the result is in the form of PKCS #7. */
export function makeVbaSignature(kind: VbaSignatureKind, signer: VbaSigner, entries: readonly VbaPreservedEntry[], budget: VbaBudget): Promise<Uint8Array> {
	return guarded(async () => {
		const { key, certificates } = signer;
		const own = certificates[0] ?? bad('A signer needs a certificate');
		const keyKind = certificateKeyKind(own) ?? bad('The certificate of the signer has a key of a kind that cannot be used here');
		const keyHash = key && 'hash' in key.algorithm ? ((key.algorithm.hash as { name: string }).name as DigestName) : undefined;
		const hash = signer.hash ?? keyHash ?? 'SHA-256';
		if (keyHash && keyHash !== hash) bad(`The key of the signer is for ${keyHash}`);
		if (!key === !signer.sign) bad('A signer needs either a key or a function that signs');
		// The old form always has MD5 for the project; the signature over it has not.
		const algorithm: DigestName = kind === 'legacy' ? 'MD5' : hash;
		const digest = DIGESTS.find(({ name }) => name === algorithm)!.make(SIGNED_CONTENT[kind](signedStorage(entries, budget)));
		const signature = await buildSignedData({
			contentType: SPC_CONTENT, content: buildProjectDigest(kind !== 'legacy', hash, digest), digest: hash, certificates, keyKind,
			attributes: [[STATEMENT, der(DER.sequence, derIdOf(INDIVIDUAL))], [OPUS, der(DER.sequence)]],
			sign: async (data) => {
				if (signer.sign) return new Uint8Array(await signer.sign(data, hash));
				const made = new Uint8Array(await getSubtle().sign({ name: key!.algorithm.name, hash }, key!, new Uint8Array(data)));
				return keyKind === 'ec' ? derSignature(made) : made;
			},
			...(signer.timestamp ? { timestamp: (value: Uint8Array) => signer.timestamp!(value) } : {}),
		});
		// A key that does not belong to the certificate would only show later, in Office.
		const { valid } = await checkSignedData(readSignedData(signature));
		if (valid === false) bad('The key of the signer is not that of its certificate');
		return signature;
	});
}
const STATEMENT = '1.3.6.1.4.1.311.2.1.11';
const INDIVIDUAL = '1.3.6.1.4.1.311.2.1.21';
const OPUS = '1.3.6.1.4.1.311.2.1.12';

const HEAD = 36;
/** Offsets count from 8 bytes in front, also where these 8 bytes are not stored. */
const BASE = 8;
/** `DigSigInfoSerialized` ([MS-OSHARED] 2.3.2.1): the signature and its certificate. */
export function signatureInfo(signature: Uint8Array, certificate: Uint8Array): Uint8Array {
	const store = concatArrays(uint32LE(0), uint32LE(0x54524543), uint32LE(0x20), uint32LE(1), uint32LE(certificate.length), certificate, new Uint8Array(12));
	const from = BASE + HEAD;
	const [storeAt, nameAt] = [from + signature.length, from + signature.length + store.length];
	const head = [signature.length, from, store.length, storeAt, 0, nameAt, 0, 0, nameAt + 2].map(uint32LE);
	const size = nameAt + 4 - BASE;
	return concatArrays(...head, signature, store, new Uint8Array(4 + ((4 - (size % 4)) % 4)));
}

/** `DigSigBlob` ([MS-OSHARED] 2.3.2.2), the form inside documents. */
export function signatureBlob(signature: Uint8Array, certificate: Uint8Array): Uint8Array {
	const info = signatureInfo(signature, certificate);
	return concatArrays(uint32LE(info.length), uint32LE(BASE), info);
}

/** Where a project is in a compound file. */
export interface VbaSignatureOptions {
	/** Storage of the project, such as `['_VBA_PROJECT_CUR']`; the root when it is left out. */
	readonly storagePath?: readonly string[];
	readonly limits?: Partial<VbaLimits>;
}
function entriesOf(project: Uint8Array | ArrayBuffer, options: VbaSignatureOptions): { entries: readonly VbaPreservedEntry[]; budget: VbaBudget } {
	const budget = new VbaBudget(resolveVbaLimits(options.limits));
	const bytes = asVbaBytes(project) ?? bad('A macro project is needed as a Uint8Array or an ArrayBuffer');
	return { entries: vbaTreeFromBytes(bytes, options.storagePath ?? [], budget).entries, budget };
}

/** Signed data in a part such as `vbaProjectSignature.bin`, or as it is. */
function signedDataIn(part: Uint8Array): Uint8Array {
	if (part[0] === DER.sequence && part[1]! >= 0x80) return part;
	const view = new DataView(part.buffer, part.byteOffset, part.byteLength);
	if (part.length < HEAD) throw new VbaError('malformed-signature', 'The signature of the macro project is damaged');
	const [size, at] = [view.getUint32(0, true), view.getUint32(4, true) - BASE];
	if (at < 0 || at + size > part.length) throw new VbaError('malformed-signature', 'The signature of the macro project is damaged');
	return part.subarray(at, at + size);
}

/**
 * Check a signature against the bytes of a project, such as `vbaProjectSignature.bin` (`legacy`),
 * `vbaProjectSignatureAgile.bin` (`agile`) or `vbaProjectSignatureV3.bin` (`v3`) against `vbaProject.bin`.
 */
export async function verifyVbaSignature(project: Uint8Array | ArrayBuffer, kind: VbaSignatureKind, signature: Uint8Array, options: VbaSignatureOptions = {}): Promise<VbaSignatureCheck> {
	const { entries, budget } = entriesOf(project, options);
	return checkVbaSignature(kind, signedDataIn(signature), entries, budget);
}

/** Sign the bytes of a project. The result is the content of the part that belongs to `kind`. */
export async function signVbaProject(project: Uint8Array | ArrayBuffer, kind: VbaSignatureKind, signer: VbaSigner, options: VbaSignatureOptions = {}): Promise<Uint8Array> {
	const { entries, budget } = entriesOf(project, options);
	return signatureInfo(await makeVbaSignature(kind, signer, entries, budget), signer.certificates[0]!);
}
