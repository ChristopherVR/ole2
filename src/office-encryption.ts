/**
 * Opening and writing password-protected DOC, XLS and PPT files, and encrypted
 * Office Open XML packages (DOCX, XLSX, PPTX).
 *
 * `decryptOfficeDocument` turns a protected compound file into an ordinary one
 * that every reader and editor in this package accepts; `encryptOfficeDocument`
 * is the reverse. Both need the password from the caller. The document classes
 * use them through `parseDoc/parseXls/parsePpt/parseOle2(bytes, { password })`
 * and `serialize()`. An Office Open XML package is returned and taken as the
 * bytes of its zip file.
 *
 * The container is rebuilt canonically in both directions, as described in
 * docs/cfb-v4-preservation.md.
 *
 * @module office-encryption
 */

import { createCipher, XorCipher, type CipherParameters, type OfficeCipher, type OfficeEncryptionScheme } from './encryption/ciphers.js';
import { certificateBytes, rsaEncrypt, rsaPublicKey } from './encryption/certificates.js';
import { decryptDoc, docTableName, encryptDoc, isEncryptedDoc, readDocProtection, type DocStreams } from './encryption/doc.js';
import { packObjectPool, restoreObjectPool } from './encryption/doc-objects.js';
import { decryptPpt, encryptPpt, readPptProtection, type PptStreams } from './encryption/ppt.js';
import { readSummaryStream, restoreItem, takeItems, writeSummaryStream } from './encryption/summary-stream.js';
import { isZipPackage, protectOoxmlPackage, readOoxmlProtection, type CertificateRecipient, type OoxmlEncryptionHash, type OoxmlEncryptionScheme, type OoxmlParameters, type OoxmlProtection } from './encryption/ooxml.js';
import { decryptXls, encryptXls, EXCEL_DEFAULT_PASSWORD, hasDrawings, readFilePass, XLS_MOVED_ENTRY } from './encryption/xls.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from './ole-property-types.js';
import { createOlePropertySetStream } from './ole-property-sets.js';
import { Ole2PasswordError, UnsupportedOle2EditError } from './ole2-document-error.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';

export type { OfficeEncryptionScheme } from './encryption/ciphers.js';
export type { OoxmlEncryptionHash, OoxmlEncryptionScheme } from './encryption/ooxml.js';

const SUMMARY = '\x05SummaryInformation';
const DOCUMENT_SUMMARY = '\x05DocumentSummaryInformation';

/** How a protected file is encrypted. */
export interface OfficeEncryption {
	/** `ooxml` is an encrypted DOCX, XLSX or PPTX; which one it is shows only after decryption. */
	readonly format: 'doc' | 'xls' | 'ppt' | 'ooxml';
	/**
	 * `rc4-cryptoapi` is what Office 2003 and later write to binary files; `rc4` and `xor` are older and weaker.
	 * Office Open XML packages use `agile`, or `standard` when Office 2007 wrote them.
	 */
	readonly scheme: OfficeEncryptionScheme | OoxmlEncryptionScheme;
	/** Key size in bits. The schemes of binary files are all weak by current standards. */
	readonly keyBits: number;
	/** Whether the built-in and custom properties are encrypted as well. */
	readonly encryptsProperties: boolean;
	/** Hash of an Office Open XML package. */
	readonly hash?: OoxmlEncryptionHash;
	/** How often an Office Open XML package hashes the password. */
	readonly spinCount?: number;
}

export interface OfficeEncryptionOptions {
	/** Defaults to `rc4-cryptoapi`, to `xor` for Excel 5.0/95 and to `agile` for a zip package. PPT supports only `rc4-cryptoapi`. */
	readonly scheme?: OfficeEncryptionScheme | OoxmlEncryptionScheme;
	/** RC4 CryptoAPI key size, 40 to 128 in steps of 8; default 128. AES key size, 128, 192 or 256; default 256, or 128 for `standard`. */
	readonly keyBits?: number;
	/** Encrypt the document properties too (RC4 CryptoAPI only). Default false, as Office 16 does. */
	readonly encryptProperties?: boolean;
	/** Hash of `agile` encryption. Default `sha512`. */
	readonly hash?: OoxmlEncryptionHash;
	/** How often `agile` encryption hashes the password. Default 100,000, as in Office. */
	readonly spinCount?: number;
	/** `agile` only: people who can open the package without the password. */
	readonly certificates?: readonly OfficeCertificateRecipient[];
}

/** Someone who can open a package with the private key of a certificate. */
export interface OfficeCertificateRecipient {
	/** X.509 certificate, DER or PEM. */
	readonly certificate: Uint8Array | string;
	/** Encrypts the key of the package with the certificate's public key. Not needed for an RSA key: that is done with PKCS #1 v1.5 padding, as Office does. */
	readonly wrapKey?: (key: Uint8Array) => Uint8Array;
}

/** @internal What a document needs to protect itself again. */
export interface OfficeProtection {
	readonly encryption: OfficeEncryption;
	readonly parameters: CipherParameters;
	readonly password: string;
	/** The file as it was opened. */
	readonly original: Uint8Array;
}

interface Protected {
	encryption: OfficeEncryption;
	parameters: CipherParameters;
	open(password: string): OfficeCipher;
	decrypt(nodes: CompoundFileNode[], cipher: OfficeCipher): void;
}

const rootNode = (nodes: readonly CompoundFileNode[], name: string): CompoundFileNode | undefined =>
	nodes.find((node) => node.path.length === 1 && node.path[0]!.toUpperCase() === name.toUpperCase());
const rootStream = (nodes: readonly CompoundFileNode[], name: string): CompoundFileNode | undefined => {
	const node = rootNode(nodes, name);
	return node?.data ? node : undefined;
};
const refuse = (reason: string): never => {
	throw new UnsupportedOle2EditError(reason);
};

function docStreams(nodes: readonly CompoundFileNode[], word: CompoundFileNode): DocStreams<CompoundFileNode> {
	const table = rootStream(nodes, docTableName(word.data!));
	return { word, table: table ?? refuse('unsupported-document-layout'), data: rootStream(nodes, 'Data') };
}
function pptStreams(nodes: readonly CompoundFileNode[]): PptStreams<CompoundFileNode> {
	const document = rootStream(nodes, 'PowerPoint Document'), user = rootStream(nodes, 'Current User');
	if (!document || !user) return refuse('unsupported-presentation');
	return { document, user, pictures: rootStream(nodes, 'Pictures') };
}
const workbookNode = (nodes: readonly CompoundFileNode[]): CompoundFileNode | undefined =>
	rootStream(nodes, 'Workbook') ?? rootStream(nodes, 'Book');

/** Recognize protection from the streams alone, without needing a password. */
function detectProtection(bytes: Uint8Array): Protected | undefined {
	const describe = (format: OfficeEncryption['format'], parameters: CipherParameters): Pick<Protected, 'encryption' | 'parameters'> => ({
		parameters,
		encryption: Object.freeze({
			format, scheme: parameters.scheme, keyBits: parameters.keyBits, encryptsProperties: parameters.encryptsProperties,
		}),
	});
	if (isBareOldWorkbook(bytes)) {
		const pass = readFilePass(bytes);
		return pass && { ...describe('xls', pass.parameters), open: pass.open, decrypt: (nodes, cipher) => decryptXls(nodes, nodes[0]!, pass, cipher) };
	}
	const word = readCompoundFileStream(bytes, ['WordDocument']);
	if (word && isEncryptedDoc(word)) {
		const found = readDocProtection(word, readCompoundFileStream(bytes, [docTableName(word)]));
		return {
			...describe('doc', found.parameters), open: found.open,
			decrypt: (nodes, cipher) => decryptDoc(docStreams(nodes, rootStream(nodes, 'WordDocument')!), cipher),
		};
	}
	const workbook = readCompoundFileStream(bytes, ['Workbook']) ?? readCompoundFileStream(bytes, ['Book']);
	const pass = workbook && readFilePass(workbook);
	if (pass)
		return {
			...describe('xls', pass.parameters), open: pass.open,
			decrypt: (nodes, cipher) => decryptXls(nodes, workbookNode(nodes)!, pass, cipher),
		};
	const document = readCompoundFileStream(bytes, ['PowerPoint Document']);
	const user = readCompoundFileStream(bytes, ['Current User']);
	const session = document && user && readPptProtection(document, user);
	if (session)
		return {
			...describe('ppt', session.parameters), open: session.open,
			decrypt: (nodes, cipher) => {
				if (!(cipher instanceof XorCipher)) decryptPpt(pptStreams(nodes), session, cipher);
			},
		};
	return undefined;
}

/** Try the caller's password, then the one Excel uses for files anyone may open. */
function openCipher(found: Protected, password: string | undefined): { cipher: OfficeCipher; password: string } {
	const candidates = password === undefined ? [] : [password];
	if (found.encryption.format === 'xls') candidates.push(EXCEL_DEFAULT_PASSWORD);
	for (const candidate of candidates) {
		try {
			return { cipher: found.open(candidate), password: candidate };
		} catch (error) {
			if (!(error instanceof Ole2PasswordError && error.code === 'wrong-password')) throw error;
		}
	}
	throw password === undefined
		? new Ole2PasswordError('password-required', 'The document is password protected; pass its password.')
		: new Ole2PasswordError('wrong-password', 'The password is incorrect.');
}

/** @internal Decrypt and keep what is needed to protect the document again. */
export function openOfficeDocument(input: Uint8Array, password?: string): { bytes: Uint8Array; protection?: OfficeProtection } {
	const found = detectProtection(input);
	if (!found) return { bytes: input };
	const opened = openCipher(found, password);
	const protection = { encryption: found.encryption, parameters: found.parameters, password: opened.password, original: new Uint8Array(input) };
	if (isBareOldWorkbook(input)) {
		const node = { path: ['Book'], data: input };
		found.decrypt([node], opened.cipher);
		return { bytes: node.data, protection };
	}
	let listed: ReturnType<typeof listCompoundFile>;
	try {
		listed = listCompoundFile(input);
	} catch (error) {
		throw new Ole2PasswordError('unsupported-encryption', `The protected container cannot be read: ${error instanceof Error ? error.message : String(error)}`);
	}
	const { nodes, options } = listed;
	found.decrypt(nodes, opened.cipher);
	const name = found.encryption.format === 'ppt' ? 'EncryptedSummary' : 'encryption';
	const summary = found.encryption.scheme === 'rc4-cryptoapi' ? rootStream(nodes, name) : undefined;
	let plain = nodes;
	if (summary && !(opened.cipher instanceof XorCipher)) {
		const items = readSummaryStream(summary.data!, opened.cipher);
		const replaced = new Set([name, ...items.map((item) => item.name)].map((item) => item.toUpperCase()));
		plain = [
			...nodes.filter((node) => !replaced.has(node.path[0]!.toUpperCase())),
			...items.flatMap(restoreItem),
		];
	}
	const bytes = buildCompoundFile(plain, options);
	return {
		bytes: found.encryption.format === 'doc' && found.encryption.scheme === 'rc4-cryptoapi' ? restoreObjectPool(bytes) : bytes,
		protection,
	};
}

/**
 * @internal Protect an unprotected DOC, XLS or PPT container. `inherited` marks
 * parameters the file came with rather than a choice of the caller.
 */
export function protectOfficeDocument(input: Uint8Array, password: string, requested?: Partial<CipherParameters>, inherited = false): Uint8Array {
	if (typeof password !== 'string') throw new TypeError('A password must be a string');
	if (detectProtection(input)) refuse('already-encrypted');
	if (isBareOldWorkbook(input)) refuse('excel-4-and-earlier-need-an-upgrade');
	let { nodes, options } = listCompoundFile(input);
	let word = rootStream(nodes, 'WordDocument');
	const workbook = workbookNode(nodes), presentation = rootStream(nodes, 'PowerPoint Document');
	if ([word, workbook, presentation].filter(Boolean).length !== 1) refuse('password-protection-not-supported');
	const legacyBook = workbook !== undefined && workbook.data!.length >= 6 && workbook.data![5] !== 6;
	let scheme = requested?.scheme ?? (legacyBook ? 'xor' : 'rc4-cryptoapi');
	// Excel saves every old protected workbook with RC4 CryptoAPI, and cannot open one with obfuscated drawings.
	if (inherited && scheme === 'xor' && workbook && !legacyBook && hasDrawings(workbook.data!)) scheme = 'rc4-cryptoapi';
	if (!['xor', 'rc4', 'rc4-cryptoapi'].includes(scheme)) refuse('unknown-encryption-scheme');
	const encryptsProperties = scheme === 'rc4-cryptoapi' && (requested?.encryptsProperties ?? false);
	const cipher = createCipher(password, { ...requested, scheme, keyBits: scheme === requested?.scheme ? requested.keyBits ?? 128 : 128, encryptsProperties });
	const summaryName = presentation ? 'EncryptedSummary' : 'encryption';
	if (rootNode(nodes, summaryName)) refuse('already-encrypted');
	const moved: string[] = [];
	if (word) {
		// Only RC4 CryptoAPI has another place for embedded objects ([MS-DOC] 2.2.6.3). Under the older
		// schemes the ObjectPool must stay as it is, readable (2.2.6.1, 2.2.6.2).
		if (scheme === 'rc4-cryptoapi' && rootNode(nodes, 'ObjectPool')) {
			({ nodes, options } = listCompoundFile(packObjectPool(input)));
			word = rootStream(nodes, 'WordDocument')!;
		}
		encryptDoc(docStreams(nodes, word), cipher);
	} else if (workbook) {
		encryptXls(nodes, workbook, cipher);
		if (scheme === 'rc4-cryptoapi')
			moved.push(...nodes.filter((node) => node.path.length === 1 && XLS_MOVED_ENTRY.test(node.path[0]!)).map((node) => node.path[0]!));
	} else if (cipher instanceof XorCipher || scheme !== 'rc4-cryptoapi') return refuse('presentations-support-rc4-cryptoapi-only');
	else encryptPpt(pptStreams(nodes), cipher);
	if (encryptsProperties) moved.push(...[SUMMARY, DOCUMENT_SUMMARY].filter((name) => rootStream(nodes, name)));
	if (!moved.length || cipher instanceof XorCipher) return buildCompoundFile(nodes, options);
	const kept = nodes.filter((node) => !moved.includes(node.path[0]!));
	kept.push({ path: [summaryName], data: writeSummaryStream(takeItems(nodes, moved), cipher) });
	// [MS-OFFCRYPTO] 2.3.5.4 requires an empty placeholder in place of the real properties.
	if (encryptsProperties) kept.push({ path: [DOCUMENT_SUMMARY], data: createOlePropertySetStream(FMTID_DOCUMENT_SUMMARY_INFORMATION) });
	return buildCompoundFile(kept, options);
}

function recipientOf({ certificate, wrapKey }: OfficeCertificateRecipient): CertificateRecipient {
	const bytes = certificateBytes(certificate), key = rsaPublicKey(bytes);
	if (!wrapKey && !key) return refuse('certificate-without-an-rsa-key-needs-wrapKey');
	return { certificate: bytes, wrap: wrapKey ?? ((secret) => rsaEncrypt(key!, secret)) };
}

/** The two streams that make a compound file an encrypted Office Open XML package. */
function detectOoxml(bytes: Uint8Array): OoxmlProtection | undefined {
	const info = readCompoundFileStream(bytes, ['EncryptionInfo']), stream = readCompoundFileStream(bytes, ['EncryptedPackage']);
	// Beside the content under rights management there can be a readable file that only says so.
	if (readCompoundFileStream(bytes, ['\tDRMContent']) || (stream && !info)) throw new Ole2PasswordError('unsupported-encryption', 'The file is under rights management; see decryptOfficeDocumentWithKeys.');
	return info && stream && readOoxmlProtection(info, stream);
}
const describeOoxml = (parameters: OoxmlParameters): OfficeEncryption => Object.freeze({ format: 'ooxml', ...parameters, encryptsProperties: true });

const copyOf = (input: Uint8Array | ArrayBuffer): Uint8Array => new Uint8Array(ArrayBuffer.isView(input) ? input : new Uint8Array(input));

/** How a file is protected, or undefined when it is not. Needs no password. */
export function readOfficeEncryption(input: Uint8Array | ArrayBuffer): OfficeEncryption | undefined {
	const bytes = copyOf(input), found = detectOoxml(bytes);
	return found ? describeOoxml(found.parameters) : detectProtection(bytes)?.encryption;
}

/**
 * Return an unprotected copy of a DOC, XLS or PPT file, or the zip package of an
 * encrypted DOCX, XLSX or PPTX file. Throws
 * `Ole2PasswordError` when the password is missing or wrong. A file that is not
 * protected is returned as a copy.
 */
export function decryptOfficeDocument(input: Uint8Array | ArrayBuffer, password?: string): Uint8Array {
	const bytes = copyOf(input), found = detectOoxml(bytes);
	if (!found) return openOfficeDocument(bytes, password).bytes;
	if (password === undefined) throw new Ole2PasswordError('password-required', 'The document is password protected; pass its password.');
	return new Uint8Array(found.open(password));
}

/**
 * Return a password-protected copy of an unprotected DOC, XLS or PPT file, or
 * of the zip package of a DOCX, XLSX or PPTX file. The result of
 * `readOfficeEncryption` can be passed as options to keep a scheme.
 */
export function encryptOfficeDocument(input: Uint8Array | ArrayBuffer, password: string, options: OfficeEncryptionOptions = {}): Uint8Array {
	const bytes = copyOf(input), { scheme } = options;
	if (typeof password !== 'string') throw new TypeError('A password must be a string');
	if (isZipPackage(bytes)) {
		if (scheme !== undefined && scheme !== 'agile' && scheme !== 'standard') return refuse('office-open-xml-supports-agile-and-standard-encryption-only');
		return protectOoxmlPackage(bytes, password, { scheme, keyBits: options.keyBits, hash: options.hash, spinCount: options.spinCount }, options.certificates?.map(recipientOf));
	}
	if (scheme === 'agile' || scheme === 'standard' || options.certificates?.length) return refuse('binary-files-do-not-support-agile-or-standard-encryption');
	if (detectOoxml(bytes)) return refuse('already-encrypted');
	return protectOfficeDocument(bytes, password, {
		scheme, keyBits: options.keyBits, encryptsProperties: options.encryptProperties,
	});
}
