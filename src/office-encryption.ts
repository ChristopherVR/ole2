/**
 * Opening and writing password-protected DOC, XLS and PPT files.
 *
 * `decryptOfficeDocument` turns a protected compound file into an ordinary one
 * that every reader and editor in this package accepts; `encryptOfficeDocument`
 * is the reverse. Both need the password from the caller. The document classes
 * use them through `parseDoc/parseXls/parsePpt/parseOle2(bytes, { password })`
 * and `serialize()`.
 *
 * The container is rebuilt canonically in both directions, as described in
 * docs/cfb-v4-preservation.md.
 *
 * @module office-encryption
 */

import { createCipher, XorCipher, type CipherParameters, type OfficeCipher, type OfficeEncryptionScheme } from './encryption/ciphers.js';
import { decryptDoc, docTableName, encryptDoc, isEncryptedDoc, readDocProtection, type DocStreams } from './encryption/doc.js';
import { packObjectPool, restoreObjectPool } from './encryption/doc-objects.js';
import { decryptPpt, encryptPpt, readPptProtection, type PptStreams } from './encryption/ppt.js';
import { readSummaryStream, restoreItem, takeItems, writeSummaryStream } from './encryption/summary-stream.js';
import { decryptXls, encryptXls, EXCEL_DEFAULT_PASSWORD, readFilePass, XLS_MOVED_ENTRY } from './encryption/xls.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from './ole-property-types.js';
import { createOlePropertySetStream } from './ole-property-sets.js';
import { Ole2PasswordError, UnsupportedOle2EditError } from './ole2-document-error.js';
import { isBareOldWorkbook } from './legacy-excel-old-records.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';

export type { OfficeEncryptionScheme } from './encryption/ciphers.js';

const SUMMARY = '\x05SummaryInformation';
const DOCUMENT_SUMMARY = '\x05DocumentSummaryInformation';

/** How a protected file is encrypted. */
export interface OfficeEncryption {
	readonly format: 'doc' | 'xls' | 'ppt';
	/** `rc4-cryptoapi` is what Office 2003 and later write; the others are older and weaker. */
	readonly scheme: OfficeEncryptionScheme;
	/** Key size in bits. All of these schemes are weak by current standards. */
	readonly keyBits: number;
	/** Whether the built-in and custom properties are encrypted as well. */
	readonly encryptsProperties: boolean;
}

export interface OfficeEncryptionOptions {
	/** Defaults to `rc4-cryptoapi`, or `xor` for Excel 5.0/95. PPT supports only `rc4-cryptoapi`. */
	readonly scheme?: OfficeEncryptionScheme;
	/** RC4 CryptoAPI key size, 40 to 128 in steps of 8. Default 128. */
	readonly keyBits?: number;
	/** Encrypt the document properties too (RC4 CryptoAPI only). Default false, as Office 16 does. */
	readonly encryptProperties?: boolean;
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

/** @internal Protect an unprotected DOC, XLS or PPT container. */
export function protectOfficeDocument(input: Uint8Array, password: string, requested?: Partial<CipherParameters>): Uint8Array {
	if (typeof password !== 'string') throw new TypeError('A password must be a string');
	if (detectProtection(input)) refuse('already-encrypted');
	if (isBareOldWorkbook(input)) refuse('excel-4-and-earlier-need-an-upgrade');
	let { nodes, options } = listCompoundFile(input);
	let word = rootStream(nodes, 'WordDocument');
	const workbook = workbookNode(nodes), presentation = rootStream(nodes, 'PowerPoint Document');
	if ([word, workbook, presentation].filter(Boolean).length !== 1) refuse('password-protection-not-supported');
	const legacyBook = workbook !== undefined && workbook.data!.length >= 6 && workbook.data![5] !== 6;
	const scheme = requested?.scheme ?? (legacyBook ? 'xor' : 'rc4-cryptoapi');
	if (!['xor', 'rc4', 'rc4-cryptoapi'].includes(scheme)) refuse('unknown-encryption-scheme');
	const encryptsProperties = scheme === 'rc4-cryptoapi' && (requested?.encryptsProperties ?? false);
	const cipher = createCipher(password, { ...requested, scheme, keyBits: requested?.keyBits ?? 128, encryptsProperties });
	const summaryName = presentation ? 'EncryptedSummary' : 'encryption';
	if (rootNode(nodes, summaryName)) refuse('already-encrypted');
	const moved: string[] = [];
	if (word) {
		if (scheme !== 'xor' && rootNode(nodes, 'ObjectPool')) {
			// Only RC4 CryptoAPI has another place for embedded objects ([MS-DOC] 2.2.6.3); elsewhere they would stay readable.
			if (scheme !== 'rc4-cryptoapi') refuse('embedded-objects-would-stay-unencrypted');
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

const copyOf = (input: Uint8Array | ArrayBuffer): Uint8Array => new Uint8Array(ArrayBuffer.isView(input) ? input : new Uint8Array(input));

/** How a DOC, XLS or PPT file is protected, or undefined when it is not. Needs no password. */
export function readOfficeEncryption(input: Uint8Array | ArrayBuffer): OfficeEncryption | undefined {
	return detectProtection(copyOf(input))?.encryption;
}

/**
 * Return an unprotected copy of a DOC, XLS or PPT file. Throws
 * `Ole2PasswordError` when the password is missing or wrong. A file that is not
 * protected is returned as a copy.
 */
export function decryptOfficeDocument(input: Uint8Array | ArrayBuffer, password?: string): Uint8Array {
	return openOfficeDocument(copyOf(input), password).bytes;
}

/** Return a password-protected copy of an unprotected DOC, XLS or PPT file. */
export function encryptOfficeDocument(input: Uint8Array | ArrayBuffer, password: string, options: OfficeEncryptionOptions = {}): Uint8Array {
	return protectOfficeDocument(copyOf(input), password, {
		scheme: options.scheme, keyBits: options.keyBits, encryptsProperties: options.encryptProperties,
	});
}
