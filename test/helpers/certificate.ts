import { createPublicKey, generateKeyPairSync, privateDecrypt, constants, sign, X509Certificate, type KeyObject } from 'node:crypto';

const der = (tag: number, ...parts: Uint8Array[]): Buffer => {
	const body = Buffer.concat(parts), size = body.length;
	return Buffer.concat([Buffer.from(size < 128 ? [tag, size] : size < 256 ? [tag, 0x81, size] : [tag, 0x82, size >> 8, size & 255]), body]);
};
const oid = (...bytes: number[]) => der(6, Buffer.from(bytes)), NULL = Buffer.from([5, 0]);
const name = (text: string) => der(0x30, der(0x31, der(0x30, oid(0x55, 4, 3), der(12, Buffer.from(text)))));

/** A self-signed certificate made for a test, and the private key for it. */
export function selfSigned(subject: string, kind: 'rsa' | 'ec' = 'rsa', version1 = false): { certificate: Uint8Array; pem: string; unwrap: (encrypted: Uint8Array) => Uint8Array; privateKey: KeyObject } {
	const { privateKey } = kind === 'rsa' ? generateKeyPairSync('rsa', { modulusLength: 2048 }) : generateKeyPairSync('ec', { namedCurve: 'P-256' });
	const spki = createPublicKey(privateKey).export({ type: 'spki', format: 'der' });
	const algorithm = kind === 'rsa' ? der(0x30, oid(0x2a, 0x86, 0x48, 0x86, 0xf7, 13, 1, 1, 11), NULL) : der(0x30, oid(0x2a, 0x86, 0x48, 0xce, 0x3d, 4, 3, 2));
	const time = (text: string) => der(0x17, Buffer.from(text));
	const body = der(0x30, ...(version1 ? [] : [der(0xa0, der(2, Buffer.of(2)))]), der(2, Buffer.of(1)), algorithm, name(subject), der(0x30, time('250101000000Z'), time('350101000000Z')), name(subject), spki);
	const certificate = der(0x30, body, algorithm, der(3, Buffer.of(0), sign('sha256', body, privateKey)));
	return {
		certificate: new Uint8Array(certificate), privateKey, pem: new X509Certificate(certificate).toString(),
		unwrap: (encrypted) => new Uint8Array(privateDecrypt({ key: privateKey, padding: constants.RSA_PKCS1_PADDING }, encrypted)),
	};
}
