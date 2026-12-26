/**
 * The digest of a macro project inside a signature: `SpcIndirectDataContent`
 * of [MS-OSHARED] 2.3.2.4.3, in the form of old signatures and in that of the
 * agile and V3 ones.
 *
 * @module vba-signature-digest
 */

import { DER, der, DerError, derId, derIdOf, derItem, derItems } from './der.js';
import { concatArrays, uint32LE } from './utils/ooxml-crypto-primitives.js';
import { DIGESTS, digestOf, type DigestName } from './x509-certificate.js';

export const SPC_CONTENT = '1.3.6.1.4.1.311.2.1.4';
const OLD = '1.3.6.1.4.1.311.2.1.29';
const NEW = '1.3.6.1.4.1.311.2.1.31';
const NEW_HEAD = 24;

export interface ProjectDigest {
	readonly newer: boolean;
	/** Undefined for an algorithm that is not known here. */
	readonly algorithm: DigestName | undefined;
	readonly digest: Uint8Array;
}

/** Read the digest that was signed. `content` is the value in the signed data. */
export function readProjectDigest(content: Uint8Array): ProjectDigest {
	const [data, message] = derItems(derItem(content, DER.sequence).body);
	const [algorithm, digest] = derItems(message?.body ?? new Uint8Array(0));
	if (!data || !algorithm || !digest) throw new DerError('Signed data without a digest');
	const type = derId(derItem(data.body, DER.id).body);
	if (type !== OLD && type !== NEW) throw new DerError('Signed data of something else than a macro project');
	const named = digestOf(derId(derItem(algorithm.body, DER.id).body))?.name;
	// The old form always has MD5, also where it names the digest of the signature.
	if (type === OLD) return { newer: false, algorithm: digest.body.length === 16 ? 'MD5' : named, digest: digest.body };
	// Sizes and places of the id of the algorithm, of a digest that is not used, and of the digest.
	const { body } = digest;
	if (body.length < NEW_HEAD) throw new DerError('Signed data without a digest');
	const head = Array.from({ length: 6 }, (_, i) => new DataView(body.buffer, body.byteOffset).getUint32(i * 4, true));
	const [idSize, , size, idAt, , at] = head as [number, number, number, number, number, number];
	if (idAt + idSize > body.length || at + size > body.length) throw new DerError('Signed data without a digest');
	const id = new TextDecoder().decode(body.subarray(idAt, idAt + idSize)).replace(/\0+$/, '');
	return { newer: true, algorithm: digestOf(id)?.name, digest: body.subarray(at, at + size) };
}

/** The value to sign for a digest; the old form names the digest of the signature. */
export function buildProjectDigest(newer: boolean, algorithm: DigestName, digest: Uint8Array): Uint8Array {
	const { id } = DIGESTS.find(({ name }) => name === algorithm)!;
	let stored = digest;
	if (newer) {
		const text = new TextEncoder().encode(`${id}\0`);
		const at = NEW_HEAD + text.length;
		stored = concatArrays(...[text.length, 0, digest.length, NEW_HEAD, at, at].map(uint32LE), text, digest);
	}
	const about = newer ? der(DER.octets, ...[12, 1, 1].map(uint32LE)) : der(DER.octets);
	return der(DER.sequence,
		der(DER.sequence, derIdOf(newer ? NEW : OLD), about),
		der(DER.sequence, der(DER.sequence, derIdOf(id), der(DER.nothing)), der(DER.octets, stored)));
}
