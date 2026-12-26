/**
 * Reads certificates in the form of X.509 and checks signatures with the keys
 * in them. Whether anybody should trust a certificate is not decided here.
 *
 * @module x509-certificate
 */

import { DER, der, DerError, derId, derIdOf, derItem, derItems, derText, derTime, type DerItem } from './der.js';
import { md5 } from './utils/digests/md5.js';
import { sha1 } from './utils/digests/sha1.js';
import { sha256, sha384, sha512 } from './utils/digests/sha2.js';
import { concatArrays, getSubtle } from './utils/ooxml-crypto-primitives.js';

export type DigestName = 'MD5' | 'SHA-1' | 'SHA-256' | 'SHA-384' | 'SHA-512';
interface Digest {
	readonly name: DigestName;
	readonly id: string;
	readonly make: (data: Uint8Array) => Uint8Array;
	/** Ids that name this digest together with a kind of key. */
	readonly signed: readonly string[];
}
export const DIGESTS: readonly Digest[] = [
	{ name: 'MD5', id: '1.2.840.113549.2.5', make: md5, signed: ['1.2.840.113549.1.1.4'] },
	{ name: 'SHA-1', id: '1.3.14.3.2.26', make: sha1, signed: ['1.2.840.113549.1.1.5', '1.3.14.3.2.29', '1.2.840.10045.4.1'] },
	{ name: 'SHA-256', id: '2.16.840.1.101.3.4.2.1', make: sha256, signed: ['1.2.840.113549.1.1.11', '1.2.840.10045.4.3.2'] },
	{ name: 'SHA-384', id: '2.16.840.1.101.3.4.2.2', make: sha384, signed: ['1.2.840.113549.1.1.12', '1.2.840.10045.4.3.3'] },
	{ name: 'SHA-512', id: '2.16.840.1.101.3.4.2.3', make: sha512, signed: ['1.2.840.113549.1.1.13', '1.2.840.10045.4.3.4'] },
];
export const digestOf = (id: string): Digest | undefined => DIGESTS.find((item) => item.id === id || item.signed.includes(id));

/** What a certificate says. Anyone can make one that says anything. */
export interface X509Certificate {
	/** The certificate as it is stored, in DER. */
	readonly bytes: Uint8Array;
	/** Who it is for, such as `CN=Someone, O=Company`. */
	readonly subject: string;
	readonly commonName?: string;
	readonly issuer: string;
	/** Serial number in hexadecimal digits. */
	readonly serialNumber: string;
	readonly notBefore?: Date;
	readonly notAfter?: Date;
	/** Whether it may be used to sign code: it says so, or it names no purposes at all. */
	readonly codeSigning: boolean;
	/** Whether the subject issued it for itself. */
	readonly selfIssued: boolean;
}

interface Parts {
	readonly issuer: DerItem;
	readonly subject: DerItem;
	readonly serial: DerItem;
	readonly key: DerItem;
	readonly keyId?: Uint8Array;
	readonly purposes?: readonly string[];
	readonly times: readonly DerItem[];
}
const EXTENSIONS = 0xa3;
const KEY_ID = '2.5.29.14';
const PURPOSES = '2.5.29.37';
const CODE_SIGNING = '1.3.6.1.5.5.7.3.3';
const ANY_PURPOSE = '2.5.29.37.0';

function partsOf(certificate: Uint8Array): Parts {
	const signed = derItems(derItem(derItem(certificate, DER.sequence).body, DER.sequence).body);
	// The version in front is optional.
	const [serial, , issuer, validity, subject, key] = signed.slice(signed[0]?.tag === 0xa0 ? 1 : 0);
	if (!serial || !issuer || !validity || !subject || !key) throw new DerError('A certificate without its parts');
	const list = signed.find(({ tag }) => tag === EXTENSIONS);
	const extension = (wanted: string): Uint8Array | undefined => {
		for (const { body } of list ? derItems(derItem(list.body).body) : []) {
			const items = derItems(body);
			if (items[0] && derId(items[0].body) === wanted) return items.at(-1)!.body;
		}
		return undefined;
	};
	const keyId = extension(KEY_ID);
	const purposes = extension(PURPOSES);
	return {
		issuer, subject, serial, key, times: derItems(validity.body),
		...(keyId ? { keyId: derItem(keyId).body } : {}),
		...(purposes ? { purposes: derItems(derItem(purposes).body).map(({ body }) => derId(body)) } : {}),
	};
}

const NAMES: Readonly<Record<string, string>> = {
	'2.5.4.3': 'CN', '2.5.4.4': 'SN', '2.5.4.5': 'SERIALNUMBER', '2.5.4.6': 'C', '2.5.4.7': 'L', '2.5.4.8': 'S', '2.5.4.9': 'STREET', '2.5.4.10': 'O', '2.5.4.11': 'OU', '2.5.4.12': 'T',
	'1.2.840.113549.1.9.1': 'E', '0.9.2342.19200300.100.1.25': 'DC',
};
/** The parts of a name, in the order in which they are stored. */
const nameParts = (name: DerItem): { id: string; text: string }[] =>
	derItems(name.body).flatMap(({ body }) => derItems(body)).map(({ body }) => {
		const [id, value] = derItems(body);
		if (!id || !value) throw new DerError('A name without a value');
		return { id: derId(id.body), text: derText(value) };
	});
/** A name, the last part first, as certificates are shown. */
const nameText = (name: DerItem): string =>
	nameParts(name).reverse().map(({ id, text }) => `${NAMES[id] ?? id}=${/[,+"\\<>;=\r\n]|^[ #]| $/.test(text) ? `"${text.replace(/"/g, '""')}"` : text}`).join(', ');

export const hex = (bytes: Uint8Array): string => Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('');

export function readCertificate(bytes: Uint8Array): X509Certificate {
	const parts = partsOf(bytes);
	const [notBefore, notAfter] = parts.times.map(derTime);
	const commonName = nameParts(parts.subject).filter(({ id }) => id === '2.5.4.3').at(-1)?.text;
	return Object.freeze({
		bytes: new Uint8Array(bytes),
		subject: nameText(parts.subject),
		...(commonName === undefined ? {} : { commonName }),
		issuer: nameText(parts.issuer),
		serialNumber: hex(parts.serial.body),
		...(notBefore ? { notBefore } : {}),
		...(notAfter ? { notAfter } : {}),
		codeSigning: !parts.purposes || parts.purposes.includes(CODE_SIGNING) || parts.purposes.includes(ANY_PURPOSE),
		selfIssued: hex(parts.subject.all) === hex(parts.issuer.all),
	});
}

/** `issuerAndSerialNumber`, by which signed data names a certificate. */
export function certificateId(certificate: Uint8Array): Uint8Array {
	const { issuer, serial } = partsOf(certificate);
	return der(DER.sequence, issuer.all, serial.all);
}

/** Whether signed data means this certificate; `id` is its issuer and serial number, or the id of its key. */
export function isCertificate(certificate: Uint8Array, id: DerItem): boolean {
	if (id.tag === DER.sequence) return hex(certificateId(certificate)) === hex(id.all);
	const { keyId } = partsOf(certificate);
	return keyId !== undefined && hex(keyId) === hex(id.body);
}

const RSA = '1.2.840.113549.1.1.1';
const EC = '1.2.840.10045.2.1';
const CURVES: Readonly<Record<string, { name: string; size: number }>> = {
	'1.2.840.10045.3.1.7': { name: 'P-256', size: 32 },
	'1.3.132.0.34': { name: 'P-384', size: 48 },
	'1.3.132.0.35': { name: 'P-521', size: 66 },
};
const MAX_KEY = 2048;

const integer = (bytes: Uint8Array): bigint => BigInt(`0x${hex(bytes) || '0'}`);

/** Check RSASSA-PKCS1-v1_5. WebCrypto cannot do it with MD5, which old signatures use. */
function verifyRsa(key: Uint8Array, digest: Digest, data: Uint8Array, signature: Uint8Array, bare: boolean): boolean {
	const [n, e] = derItems(derItem(key, DER.sequence).body);
	const modulus = integer(n?.body ?? new Uint8Array(0));
	const exponent = integer(e?.body ?? new Uint8Array(0));
	const size = (modulus.toString(16).length + 1) >> 1;
	if (size > MAX_KEY || size < 62 || exponent < 3n || exponent >= 1n << 64n || !(modulus & 1n)) return false;
	let base = integer(signature);
	if (base >= modulus) return false;
	let result = 1n;
	for (let rest = exponent; rest; rest >>= 1n) {
		if (rest & 1n) result = (result * base) % modulus;
		base = (base * base) % modulus;
	}
	const info = (...parameters: Uint8Array[]): Uint8Array =>
		der(DER.sequence, der(DER.sequence, derIdOf(digest.id), ...parameters), der(DER.octets, digest.make(data)));
	const found = result.toString(16).padStart(size * 2, '0');
	// The parameters may be missing; either way every byte is known.
	return [info(der(DER.nothing)), info(), ...(bare ? [digest.make(data)] : [])].some((block) => found === `0001${'ff'.repeat(Math.max(8, size - block.length - 3))}00${hex(block)}`);
}

async function verifyEc(key: DerItem, curve: { name: string; size: number }, digest: Digest, data: Uint8Array, signature: Uint8Array): Promise<boolean> {
	if (digest.name === 'MD5') return false;
	const raw = derItems(derItem(signature, DER.sequence).body).map(({ body }) => {
		const bytes = body.subarray(Math.max(0, body.length - curve.size));
		return concatArrays(new Uint8Array(curve.size - bytes.length), bytes);
	});
	const subtle = getSubtle();
	const imported = await subtle.importKey('spki', new Uint8Array(key.all), { name: 'ECDSA', namedCurve: curve.name }, false, ['verify']);
	return subtle.verify({ name: 'ECDSA', hash: digest.name }, imported, new Uint8Array(concatArrays(...raw)), new Uint8Array(data));
}

/** Whether the owner of the certificate's key signed `data`; undefined for kinds of keys that cannot be checked here.
 * With `bare`, an RSA signature may lack the name of the digest, as in old time stamps of VeriSign. */
export async function verifyWithCertificate(certificate: Uint8Array, digest: Digest, data: Uint8Array, signature: Uint8Array, bare = false): Promise<boolean | undefined> {
	const { key } = partsOf(certificate);
	const [algorithm, bits] = derItems(key.body);
	const [id, parameters] = derItems(algorithm?.body ?? new Uint8Array(0));
	if (!id || !bits) return undefined;
	const kind = derId(id.body);
	if (kind === RSA) return verifyRsa(bits.body.subarray(1), digest, data, signature, bare);
	const curve = kind === EC && parameters ? CURVES[derId(parameters.body)] : undefined;
	return curve ? verifyEc(key, curve, digest, data, signature) : undefined;
}

/** What kind of key the certificate has. */
export function certificateKeyKind(certificate: Uint8Array): 'rsa' | 'ec' | undefined {
	const id = derId(derItem(derItem(partsOf(certificate).key.body).body).body);
	return id === RSA ? 'rsa' : id === EC ? 'ec' : undefined;
}
