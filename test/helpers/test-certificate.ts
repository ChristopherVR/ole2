/** Certificates for tests, made in memory. Nothing is stored, and no store of the system is touched. */
import { DER, der, derIdOf } from '../../src/der.js';

const text = (value: string): Uint8Array => new TextEncoder().encode(value);
const name = (value: string): Uint8Array => der(DER.sequence, der(DER.set, der(DER.sequence, derIdOf('2.5.4.3'), der(DER.utf8, text(value)))));
const algorithms = {
	rsa: { key: { name: 'RSASSA-PKCS1-v1_5', modulusLength: 2048, publicExponent: Uint8Array.of(1, 0, 1), hash: 'SHA-256' }, id: der(DER.sequence, derIdOf('1.2.840.113549.1.1.11'), der(DER.nothing)) },
	ec: { key: { name: 'ECDSA', namedCurve: 'P-256' }, id: der(DER.sequence, derIdOf('1.2.840.10045.4.3.2')) },
};

export interface TestCertificate {
	certificate: Uint8Array;
	key: CryptoKey;
	publicKey: CryptoKey;
}
/** A certificate that vouches for itself. */
export async function testCertificate(kind: 'rsa' | 'ec' = 'rsa', commonName = 'ole2 test, not trusted', purpose = '1.3.6.1.5.5.7.3.3'): Promise<TestCertificate> {
	const { key, id } = algorithms[kind];
	const { privateKey, publicKey } = (await crypto.subtle.generateKey(key, true, ['sign', 'verify'])) as CryptoKeyPair;
	const extension = der(0xa3, der(DER.sequence, der(DER.sequence, derIdOf('2.5.29.37'), der(DER.octets, der(DER.sequence, derIdOf(purpose))))));
	const signed = der(DER.sequence,
		der(0xa0, der(DER.integer, Uint8Array.of(2))), der(DER.integer, Uint8Array.of(0x5a, ...crypto.getRandomValues(new Uint8Array(7)))), id, name(commonName),
		der(DER.sequence, der(DER.utcTime, text('200101000000Z')), der(DER.utcTime, text('400101000000Z'))), name(commonName),
		new Uint8Array(await crypto.subtle.exportKey('spki', publicKey)), extension);
	let signature = new Uint8Array(await crypto.subtle.sign({ name: key.name, hash: 'SHA-256' }, privateKey, new Uint8Array(signed)));
	if (kind === 'ec') signature = new Uint8Array(ecSignature(signature));
	return { certificate: der(DER.sequence, signed, id, der(DER.bits, Uint8Array.of(0), signature)), key: privateKey, publicKey };
}
/** The form that certificates and signed data have for two numbers. */
export function ecSignature(raw: Uint8Array): Uint8Array {
	const part = (bytes: Uint8Array): Uint8Array => {
		const from = Math.max(0, bytes.findIndex(Boolean));
		return der(DER.integer, ...(bytes[from]! >= 0x80 ? [Uint8Array.of(0)] : []), bytes.subarray(from));
	};
	return der(DER.sequence, part(raw.subarray(0, raw.length / 2)), part(raw.subarray(raw.length / 2)));
}
