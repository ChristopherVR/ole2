/**
 * The parts of an encrypted Office Open XML package that do not depend on the
 * password ([MS-OFFCRYPTO] 2.1, 2.3.4.1 to 2.3.4.4): the data space streams,
 * which are always the same, and the XML header of agile encryption.
 *
 * @module encryption/ooxml-parts
 */
import type { CompoundFileNode } from '../ole2-tree-write.js';
import { base64Decode, base64Encode, concatArrays, encodePasswordUtf16LE, uint32LE } from '../utils/ooxml-crypto-primitives.js';

const text = (value: string): Uint8Array => {
	const bytes = encodePasswordUtf16LE(value);
	return concatArrays(uint32LE(bytes.length), bytes, new Uint8Array(-bytes.length & 3));
};
const TRANSFORM_ID = '{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}';

/** The storage that says how `EncryptedPackage` was transformed. */
export function dataSpaces(): CompoundFileNode[] {
	const root = '\x06DataSpaces', transform = 'StrongEncryptionTransform', space = 'StrongEncryptionDataSpace';
	const version = uint32LE(1), versions = concatArrays(version, version, version);
	const entry = concatArrays(uint32LE(1), uint32LE(0), text('EncryptedPackage'), text(space));
	return [
		{ path: [root, 'Version'], data: concatArrays(text('Microsoft.Container.DataSpaces'), versions) },
		{ path: [root, 'DataSpaceMap'], data: concatArrays(uint32LE(8), uint32LE(1), uint32LE(entry.length + 4), entry) },
		{ path: [root, 'DataSpaceInfo', space], data: concatArrays(uint32LE(8), uint32LE(1), text(transform)) },
		{
			path: [root, 'TransformInfo', transform, '\x06Primary'],
			// The length covers itself, the type and the identifier.
			data: concatArrays(uint32LE(8 + text(TRANSFORM_ID).length), uint32LE(1), text(TRANSFORM_ID), text('Microsoft.Container.EncryptionTransform'), versions, uint32LE(0), uint32LE(0), uint32LE(0), uint32LE(4)),
		},
	];
}

/** Cipher settings that the package and each password entry state for themselves. */
export interface AgileSettings {
	readonly keyBits: number;
	readonly blockSize: number;
	readonly hash: string;
	readonly hashSize: number;
	readonly chaining: string;
	readonly cipher: string;
	readonly salt: Uint8Array;
}
export interface AgileHeader {
	readonly data: AgileSettings;
	readonly integrity?: { readonly key: Uint8Array; readonly value: Uint8Array };
	/** Absent when the package can be opened with certificates only. */
	readonly password?: AgileSettings & {
		readonly spinCount: number;
		readonly verifierInput: Uint8Array;
		readonly verifierHash: Uint8Array;
		readonly key: Uint8Array;
	};
}

const PASSWORD_URI = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password';
type Attributes = ReadonlyMap<string, string>;

/** Attributes of the first element with this local name. The header is machine-written and has no text or entities. */
function element(xml: string, name: string): Attributes | undefined {
	const found = new RegExp(`<(?:[\\w.-]+:)?${name}(\\s[^<>]*)?>`).exec(xml);
	return found ? new Map(Array.from((found[1] ?? '').matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g), (match) => [match[1]!, match[2] ?? match[3]!])) : undefined;
}
function required(attributes: Attributes, name: string): string {
	const value = attributes.get(name);
	if (value === undefined) throw new SyntaxError(`Missing ${name}`);
	return value;
}
const bytesOf = (attributes: Attributes, name: string): Uint8Array => base64Decode(required(attributes, name));
function numberOf(attributes: Attributes, name: string): number {
	const value = required(attributes, name);
	if (!/^\d{1,9}$/.test(value)) throw new SyntaxError(`Invalid ${name}`);
	return Number(value);
}
function settingsOf(attributes: Attributes): AgileSettings {
	const salt = bytesOf(attributes, 'saltValue');
	if (salt.length !== numberOf(attributes, 'saltSize')) throw new SyntaxError('Invalid saltValue');
	return {
		salt, keyBits: numberOf(attributes, 'keyBits'), blockSize: numberOf(attributes, 'blockSize'), hashSize: numberOf(attributes, 'hashSize'),
		hash: required(attributes, 'hashAlgorithm'), cipher: required(attributes, 'cipherAlgorithm'), chaining: required(attributes, 'cipherChaining'),
	};
}

/** Parse the header; throws SyntaxError or DOMException when it is damaged. */
export function readAgileHeader(bytes: Uint8Array): AgileHeader {
	const xml = new TextDecoder().decode(bytes).replace(/<!--[\s\S]*?-->/g, '');
	const data = element(xml, 'keyData'), integrity = element(xml, 'dataIntegrity');
	if (!data) throw new SyntaxError('Missing keyData');
	const encryptor = Array.from(xml.matchAll(/<(?:[\w.-]+:)?keyEncryptor\s([^<>]*)>([\s\S]*?)<\/(?:[\w.-]+:)?keyEncryptor>/g)).find((match) => match[1]!.includes(PASSWORD_URI));
	const key = encryptor && element(encryptor[2]!, 'encryptedKey');
	return {
		data: settingsOf(data),
		...(integrity ? { integrity: { key: bytesOf(integrity, 'encryptedHmacKey'), value: bytesOf(integrity, 'encryptedHmacValue') } } : {}),
		...(key ? {
			password: {
				...settingsOf(key), spinCount: numberOf(key, 'spinCount'), verifierInput: bytesOf(key, 'encryptedVerifierHashInput'),
				verifierHash: bytesOf(key, 'encryptedVerifierHashValue'), key: bytesOf(key, 'encryptedKeyValue'),
			},
		} : {}),
	};
}

/** Write the header the way Office does. */
export function writeAgileHeader({ data, integrity, password }: Required<AgileHeader>): Uint8Array {
	const attributes = (values: Readonly<Record<string, string | number | Uint8Array>>): string =>
		Object.entries(values).map(([name, value]) => ` ${name}="${typeof value === 'object' ? base64Encode(value) : value}"`).join('');
	const settings = (s: AgileSettings) => ({
		saltSize: s.salt.length, blockSize: s.blockSize, keyBits: s.keyBits, hashSize: s.hashSize, cipherAlgorithm: s.cipher, cipherChaining: s.chaining, hashAlgorithm: s.hash, saltValue: s.salt,
	});
	return new TextEncoder().encode(
		'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
			`<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="${PASSWORD_URI}" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">` +
			`<keyData${attributes(settings(data))}/>` +
			`<dataIntegrity${attributes({ encryptedHmacKey: integrity.key, encryptedHmacValue: integrity.value })}/>` +
			`<keyEncryptors><keyEncryptor uri="${PASSWORD_URI}">` +
			`<p:encryptedKey${attributes({ spinCount: password.spinCount, ...settings(password), encryptedVerifierHashInput: password.verifierInput, encryptedVerifierHashValue: password.verifierHash, encryptedKeyValue: password.key })}/>` +
			'</keyEncryptor></keyEncryptors></encryption>',
	);
}
