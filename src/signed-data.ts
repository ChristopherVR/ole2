/**
 * Signed data in the form of PKCS #7 with one signer, as digital signatures of
 * macro projects have it, and the time stamps in it.
 *
 * @module signed-data
 */

import { DER, der, DerError, derId, derIdOf, derItem, derItems, derSet, derTime, type DerItem } from './der.js';
import { concatArrays } from './utils/ooxml-crypto-primitives.js';
import { certificateId, digestOf, hex, isCertificate, verifyWithCertificate, type DigestName } from './x509-certificate.js';

const SIGNED_DATA = '1.2.840.113549.1.7.2';
const CONTENT_TYPE = '1.2.840.113549.1.9.3';
const MESSAGE_DIGEST = '1.2.840.113549.1.9.4';
const SIGNING_TIME = '1.2.840.113549.1.9.5';
const COUNTERSIGNATURE = '1.2.840.113549.1.9.6';
/** A time stamp of [RFC3161] and what it holds. */
const STAMP_TOKEN = '1.3.6.1.4.1.311.3.3.1';
const STAMP_INFO = '1.2.840.113549.1.9.16.1.4';
const RSA_KEY = '1.2.840.113549.1.1.1';
const EC_WITH: Readonly<Partial<Record<DigestName, string>>> = { 'SHA-1': '1.2.840.10045.4.1', 'SHA-256': '1.2.840.10045.4.3.2', 'SHA-384': '1.2.840.10045.4.3.3', 'SHA-512': '1.2.840.10045.4.3.4' };
const EXPLICIT = 0xa0;
const UNSIGNED = 0xa1;

export interface SignedData {
	readonly contentType: string;
	/** The value that was signed; `body` is what the digest is made of. */
	readonly content: DerItem;
	readonly certificates: readonly Uint8Array[];
	readonly signer: DerItem;
}

export function readSignedData(bytes: Uint8Array): SignedData {
	const [type, value] = derItems(derItem(bytes, DER.sequence).body);
	if (!type || !value || derId(type.body) !== SIGNED_DATA) throw new DerError('This is not signed data');
	const [, , info, ...more] = derItems(derItem(value.body, DER.sequence).body);
	const [contentType, content] = derItems(info?.body ?? new Uint8Array(0));
	const signer = more.find(({ tag }) => tag === DER.set);
	if (!contentType || !content || !signer) throw new DerError('Signed data without content or signer');
	const certificates = more.find(({ tag }) => tag === EXPLICIT);
	return {
		contentType: derId(contentType.body),
		content: derItem(content.body),
		certificates: certificates ? derItems(certificates.body).filter(({ tag }) => tag === DER.sequence).map(({ all }) => all) : [],
		signer: derItem(signer.body, DER.sequence),
	};
}

interface Signer {
	readonly id: DerItem;
	readonly digest: string;
	readonly attributes?: DerItem;
	readonly signature: Uint8Array;
	readonly unsigned?: DerItem;
}
function signerOf(item: DerItem): Signer {
	const [, id, digest, ...rest] = derItems(item.body);
	const signature = rest.find(({ tag }) => tag === DER.octets);
	const attributes = rest.find(({ tag }) => tag === EXPLICIT);
	const unsigned = rest.find(({ tag }) => tag === UNSIGNED);
	if (!id || !digest || !signature) throw new DerError('A signer without a signature');
	return { id, digest: derId(derItem(digest.body, DER.id).body), signature: signature.body, ...(attributes ? { attributes } : {}), ...(unsigned ? { unsigned } : {}) };
}
function attribute(list: DerItem | undefined, wanted: string): DerItem | undefined {
	for (const { body } of list ? derItems(list.body) : []) {
		const [id, values] = derItems(body);
		if (id && values && derId(id.body) === wanted) return derItem(values.body);
	}
	return undefined;
}

/** What came out when a signature was checked. */
export interface SignerCheck {
	/** Whether the owner of the certificate signed exactly this content; undefined when it cannot be checked here. */
	readonly valid: boolean | undefined;
	readonly certificate?: Uint8Array;
	readonly digest?: DigestName;
}
async function checkSigner(signer: Signer, content: Uint8Array, contentType: string | undefined, certificates: readonly Uint8Array[], stamp = false): Promise<SignerCheck> {
	const certificate = certificates.find((item) => isCertificate(item, signer.id));
	const digest = digestOf(signer.digest);
	const found = { ...(certificate ? { certificate } : {}), ...(digest ? { digest: digest.name } : {}) };
	if (!certificate || !digest) return { valid: undefined, ...found };
	let signed = content;
	if (signer.attributes) {
		const type = attribute(signer.attributes, CONTENT_TYPE);
		const message = attribute(signer.attributes, MESSAGE_DIGEST);
		if (!message || hex(message.body) !== hex(digest.make(content))) return { valid: false, ...found };
		if (contentType !== undefined && (!type || derId(type.body) !== contentType)) return { valid: false, ...found };
		// They are signed as the set that they are, not with the tag that they have here.
		signed = concatArrays(Uint8Array.of(DER.set), signer.attributes.all.subarray(1));
	}
	return { valid: await verifyWithCertificate(certificate, digest, signed, signer.signature, stamp), ...found };
}

export const checkSignedData = (data: SignedData): Promise<SignerCheck> => checkSigner(signerOf(data.signer), data.content.body, data.contentType, data.certificates);

/** A time stamp in signed data. */
export interface TimeStampCheck extends SignerCheck {
	readonly time?: Date;
}
export async function checkTimeStamp(data: SignedData): Promise<TimeStampCheck | undefined> {
	const { unsigned, signature } = signerOf(data.signer);
	const counter = attribute(unsigned, COUNTERSIGNATURE);
	if (counter) {
		const signer = signerOf(counter);
		const stored = attribute(signer.attributes, SIGNING_TIME);
		const time = stored && derTime(stored);
		return { ...(await checkSigner(signer, signature, undefined, data.certificates, true)), ...(time ? { time } : {}) };
	}
	const token = attribute(unsigned, STAMP_TOKEN);
	if (!token) return undefined;
	const stamp = readSignedData(token.all);
	const [, , imprint, , stored] = derItems(derItem(stamp.content.body, DER.sequence).body);
	const [algorithm, digest] = derItems(imprint?.body ?? new Uint8Array(0));
	const time = stored && derTime(stored);
	const kind = algorithm && digestOf(derId(derItem(algorithm.body, DER.id).body));
	const check = await checkSignedData(stamp);
	const fits = stamp.contentType === STAMP_INFO && kind && digest && hex(kind.make(signature)) === hex(digest.body);
	return { ...check, valid: fits ? check.valid : false, ...(time ? { time } : {}) };
}

const attributeOf = (id: string, value: Uint8Array): Uint8Array => der(DER.sequence, derIdOf(id), der(DER.set, value));
const algorithm = (id: string): Uint8Array => der(DER.sequence, derIdOf(id), der(DER.nothing));

export interface SignedDataSpec {
	contentType: string;
	/** The value to sign, with its tag. */
	content: Uint8Array;
	digest: DigestName;
	/** The certificate of who signs, then those that vouch for it. */
	certificates: readonly Uint8Array[];
	keyKind: 'rsa' | 'ec';
	/** Attributes to sign besides those that every signature has. */
	attributes?: readonly (readonly [id: string, value: Uint8Array])[];
	sign(data: Uint8Array): Promise<Uint8Array>;
	/** Answer of a time stamp server for the signature. */
	timestamp?(signature: Uint8Array): Promise<Uint8Array>;
}

export async function buildSignedData(spec: SignedDataSpec): Promise<Uint8Array> {
	const digest = digestOf(DIGEST_IDS[spec.digest])!;
	const attributes = derSet(
		attributeOf(CONTENT_TYPE, derIdOf(spec.contentType)),
		attributeOf(MESSAGE_DIGEST, der(DER.octets, digest.make(derItem(spec.content).body))),
		...(spec.attributes ?? []).map(([id, value]) => attributeOf(id, value)),
	);
	const signature = await spec.sign(attributes);
	const certificates = [...spec.certificates];
	let unsigned: Uint8Array | undefined;
	if (spec.timestamp) {
		const answer = await spec.timestamp(signature);
		const stamp = readSignedData(answer);
		if (stamp.contentType === STAMP_INFO) unsigned = attributeOf(STAMP_TOKEN, derItem(answer).all);
		else {
			unsigned = attributeOf(COUNTERSIGNATURE, stamp.signer.all);
			certificates.push(...stamp.certificates.filter((item) => !certificates.some((other) => hex(other) === hex(item))));
		}
	}
	const signer = der(DER.sequence,
		der(DER.integer, Uint8Array.of(1)), certificateId(spec.certificates[0]!), algorithm(digest.id),
		concatArrays(Uint8Array.of(EXPLICIT), attributes.subarray(1)),
		spec.keyKind === 'rsa' ? algorithm(RSA_KEY) : der(DER.sequence, derIdOf(EC_WITH[spec.digest]!)),
		der(DER.octets, signature), ...(unsigned ? [der(UNSIGNED, unsigned)] : []));
	return der(DER.sequence, derIdOf(SIGNED_DATA), der(EXPLICIT, der(DER.sequence,
		der(DER.integer, Uint8Array.of(1)), der(DER.set, algorithm(digest.id)),
		der(DER.sequence, derIdOf(spec.contentType), der(EXPLICIT, spec.content)),
		der(EXPLICIT, ...certificates), der(DER.set, signer))));
}
const DIGEST_IDS: Readonly<Record<DigestName, string>> = { MD5: '1.2.840.113549.2.5', 'SHA-1': '1.3.14.3.2.26', 'SHA-256': '2.16.840.1.101.3.4.2.1', 'SHA-384': '2.16.840.1.101.3.4.2.2', 'SHA-512': '2.16.840.1.101.3.4.2.3' };
