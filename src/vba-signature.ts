/**
 * The digital signature of a macro project ([MS-OSHARED] 2.3.2). It is read
 * here, and not checked: nobody should trust a project because it has one.
 *
 * @module vba-signature
 */

import type { OleDocumentProperties } from './ole-document-properties.js';
import { editOlePropertySets, readOlePropertySets } from './ole-property-sets.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION, type OlePropertySetStream } from './ole-property-types.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { FormReader } from './vba-form-block.js';
import { VbaError } from './vba-limits.js';

/** How a project is signed. */
export interface VbaSignature {
	/** `agile` is the form that Office 2010 added in Word files. */
	readonly kind: 'legacy' | 'agile';
	/** Signed data in the form of PKCS #7. */
	readonly signature: Uint8Array;
	/** Certificate of who signed, in the form of X.509. */
	readonly certificate?: Uint8Array;
	/** Common name in the certificate. Anyone can make a certificate with any name. */
	readonly signer?: string;
}

/** A place in a document that has a signature. */
export interface VbaStoredSignature {
	readonly kind: VbaSignature['kind'];
	readonly blob: Uint8Array;
}

const CERTIFICATE_STORE = 0x54524543;
const CERTIFICATE = 0x20;

/** The certificate in a serialized store ([MS-OSHARED] 2.3.2.5.5). */
function certificateIn(store: Uint8Array): Uint8Array | undefined {
	const stream = new FormReader(store);
	if (stream.left < 8 || stream.number(4) !== 0 || stream.number(4) !== CERTIFICATE_STORE) return undefined;
	while (stream.left >= 12) {
		const id = stream.number(4);
		stream.take(4);
		const size = stream.number(4);
		if (!id || size > stream.left) return undefined;
		const value = stream.take(size);
		if (id === CERTIFICATE) return value.slice();
	}
	return undefined;
}

interface Item {
	tag: number;
	body: Uint8Array;
}
/** The items of a value in DER; undefined when they do not fit. */
function items(data: Uint8Array): Item[] | undefined {
	const result: Item[] = [];
	for (let at = 0; at < data.length; ) {
		const tag = data[at++]!;
		let size = data[at++] ?? 0;
		if (size & 0x80) {
			let count = size & 0x7f;
			if (count > 4) return undefined;
			for (size = 0; count--; ) size = size * 256 + (data[at++] ?? 0);
		}
		if (size > data.length - at) return undefined;
		result.push({ tag, body: data.subarray(at, at + size) });
		at += size;
	}
	return result;
}
const COMMON_NAME = '85,4,3';
function commonName(certificate: Uint8Array): string | undefined {
	const signed = items(items(items(certificate)?.[0]?.body ?? new Uint8Array(0))?.[0]?.body ?? new Uint8Array(0));
	// The version in front is optional; the subject follows serial number, algorithm, issuer and validity.
	const subject = signed?.[signed[0]?.tag === 0xa0 ? 5 : 4];
	for (const set of (subject && items(subject.body)) ?? [])
		for (const pair of items(set.body) ?? []) {
			const [id, value] = items(pair.body) ?? [];
			if (id?.body.join() !== COMMON_NAME || !value) continue;
			if (value.tag === 0x1e) return Array.from({ length: value.body.length >> 1 }, (_, i) => String.fromCharCode((value.body[i * 2]! << 8) | value.body[i * 2 + 1]!)).join('');
			return new TextDecoder(value.tag === 0x0c ? 'utf-8' : 'windows-1252').decode(value.body);
		}
	return undefined;
}

/** Read a `DigSigBlob` ([MS-OSHARED] 2.3.2.2), or the same behind the length of a `WordSigBlob`. */
export function readVbaSignature({ kind, blob }: VbaStoredSignature): VbaSignature {
	const bad = (): never => {
		throw new VbaError('malformed-signature', 'The signature of the macro project is damaged');
	};
	if (blob.length < 44) bad();
	const head = new FormReader(blob);
	const size = head.number(4);
	if (head.number(4) !== 8 || size > blob.length - 8) bad();
	const part = (): Uint8Array => {
		const [length, offset] = [head.number(4), head.number(4)];
		if (offset > blob.length || length > blob.length - offset) bad();
		return blob.slice(offset, offset + length);
	};
	const signature = part();
	const certificate = certificateIn(part());
	const signer = certificate && commonName(certificate);
	return Object.freeze({ kind, signature, ...(certificate ? { certificate } : {}), ...(signer ? { signer } : {}) });
}

/** GKPIDDSI_DIGSIG, where Excel and PowerPoint keep the signature ([MS-OSHARED] 2.3.3.2.2.1). */
const PROPERTY = 0x18;
const REMOVAL = { fmtid: FMTID_DOCUMENT_SUMMARY_INFORMATION, id: PROPERTY };
function storedIn(sets: OlePropertySetStream | undefined): readonly VbaStoredSignature[] {
	const value = sets?.propertySets.find(({ fmtid }) => fmtid === FMTID_DOCUMENT_SUMMARY_INFORMATION)?.properties.find(({ id }) => id === PROPERTY)?.value;
	return value?.type === 'blob' ? [{ kind: 'legacy', blob: value.value }] : [];
}

/** Where Excel and PowerPoint keep it, for a store of theirs. */
export const propertySignature = (properties: () => OleDocumentProperties) => (): readonly VbaStoredSignature[] =>
	storedIn(properties().propertySets('document-summary'));

/** The stream that has the property. */
export const SIGNATURE_STREAM = '\u0005DocumentSummaryInformation';

/** That stream without the signature. */
export function withoutSignature(stream: Uint8Array): Uint8Array {
	if (!storedIn(readOlePropertySets(stream)).length) return stream;
	const result = editOlePropertySets(stream, [{ fmtid: FMTID_DOCUMENT_SUMMARY_INFORMATION, id: PROPERTY }]);
	if (!result.ok) throw new VbaError('malformed-signature', `The signature of the macro project cannot be removed: ${result.reason}`);
	return result.bytes;
}

/** The file without the signature of its project. */
export function dropPropertySignature(file: Uint8Array): Uint8Array {
	const old = readCompoundFileStream(file, [SIGNATURE_STREAM]);
	const next = old && withoutSignature(old);
	if (next === old) return file;
	const result = resizeCompoundFileStream(file, [SIGNATURE_STREAM], next!);
	if (!result.ok) throw new VbaError('malformed-signature', 'The signature of the macro project cannot be removed from this file');
	return result.bytes;
}

const WORD_NAMES: Readonly<Record<string, VbaSignature['kind']>> = { sign: 'legacy', sigagile: 'agile' };
/** What Word's model lends: the string variables of the document, which also hold the signatures. */
export interface VbaVariables {
	readonly variables: readonly { readonly name: string; readonly value: string }[];
	setVariable(name: string, value: string | undefined): void;
}
const signed = (document: VbaVariables): VbaVariables['variables'] => document.variables.filter(({ name }) => Object.hasOwn(WORD_NAMES, name.toLowerCase()));

/** Signatures in string variables ([MS-OSHARED] 2.3.2.3), each character of which holds two bytes. */
export function variableSignatures(document: VbaVariables): readonly VbaStoredSignature[] {
	return signed(document).map(({ name, value }) => ({
		kind: WORD_NAMES[name.toLowerCase()]!,
		blob: Uint8Array.from({ length: value.length * 2 }, (_, i) => (i % 2 ? value.charCodeAt(i >> 1) >> 8 : value.charCodeAt(i >> 1) & 255)),
	}));
}

/** Run a change of the project and drop its signatures, or keep both when the change fails. */
export function withoutVariableSignatures(document: VbaVariables, change: () => void): void {
	const old = signed(document);
	for (const { name } of old) document.setVariable(name, undefined);
	try {
		change();
	} catch (error) {
		for (const { name, value } of old) document.setVariable(name, value);
		throw error;
	}
}
