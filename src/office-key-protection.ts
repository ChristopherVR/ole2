/**
 * Files whose key does not come from a password: packages with a key for a
 * certificate, files under rights management (IRM), and packages encrypted by
 * an extension of Office.
 *
 * The key belongs to somebody: the holder of a private key, a rights
 * management server or the extension. This module shows what the file says,
 * takes the key or the decrypted content from the caller, and does the rest.
 * It cannot open a file without them.
 *
 * Reference: [MS-OFFCRYPTO] 2.1, 2.2, 2.3.4.6 and 2.3.4.10
 *
 * @module office-key-protection
 */
import { DATA_SPACES, ItemReader, readOfficeDataSpaces } from './encryption/data-spaces.js';
import { dataSpaceNodes, dataSpaces } from './encryption/ooxml-parts.js';
import { isZipPackage, readAgileKeys, type OoxmlEncryptionHash } from './encryption/ooxml.js';
import { olePropertySetName } from './ole-property-storage.js';
import { formatGuid } from './ole-property-types.js';
import { Ole2PasswordError, UnsupportedOle2EditError } from './ole2-document-error.js';
import { OLE_MAGIC } from './ole2-parser-types.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';
import { AesKey } from './utils/aes.js';
import { base64Decode, base64Encode, concatArrays, encodePasswordUtf16LE, getCrypto, uint32LE } from './utils/ooxml-crypto-primitives.js';

export { readOfficeDataSpaces, type OfficeDataSpace, type OfficeTransform } from './encryption/data-spaces.js';

/** The key of a package, encrypted for the holder of a certificate. */
export interface OfficeCertificateKey {
	/** The X.509 certificate, DER. */
	readonly certificate: Uint8Array;
	/** To decrypt with the private key of the certificate: RSA with PKCS #1 v1.5 padding. */
	readonly encryptedKey: Uint8Array;
}
export interface OfficeCertificateProtection {
	readonly kind: 'certificate';
	readonly format: 'ooxml';
	readonly keyBits: number;
	readonly hash: OoxmlEncryptionHash;
	/** Whether a password opens the package too; `decryptOfficeDocument` takes that. */
	readonly hasPassword: boolean;
	readonly keys: readonly OfficeCertificateKey[];
}

/** A licence of one user that the file keeps, so that the user can open it without the server. */
export interface OfficeUserLicense {
	/** `Windows:` or `Passport:` and a mail address. */
	readonly user: string;
	/** The use licence and the certificates it depends on, as XrML text. */
	readonly certificates: readonly string[];
}
export interface OfficeRightsProtection {
	readonly kind: 'rights-management';
	/** `ooxml` for DOCX, XLSX and PPTX; `binary` for DOC, XLS and PPT. */
	readonly format: 'ooxml' | 'binary';
	/** The signed issuance licence (XrML), for which a server grants a use licence. */
	readonly license: string;
	readonly userLicenses: readonly OfficeUserLicense[];
	/** Whether the file also holds a copy as a web page, for programs that cannot read the format. It is not decrypted. */
	readonly hasViewerCopy: boolean;
}

export interface OfficeExtensibleProtection {
	readonly kind: 'extensible';
	readonly format: 'ooxml';
	/** Identifier of the extension, with braces. */
	readonly provider: string;
	/** Where the extension can be obtained. */
	readonly url: string;
	/** What the extension keeps in the file for itself. */
	readonly data: Uint8Array;
	/** Name of the encryption module in the header; usually the same identifier. */
	readonly module: string;
	/** Whatever follows the description: an `EncryptionVerifier`, or nothing. */
	readonly verifier: Uint8Array;
}
export type OfficeKeyProtection = OfficeCertificateProtection | OfficeRightsProtection | OfficeExtensibleProtection;

/** Encrypted content as the file stores it. */
export interface OfficeProtectedContent {
	/** Without the length in front; whole cipher blocks. */
	readonly encrypted: Uint8Array;
	/** Length of the content after decryption. */
	readonly size: number;
}
type Later<T> = T | Promise<T>;
/** Where keys come from. Only what the protection of the file needs is called. */
export interface OfficeKeySource {
	/** The package key for one of the certificates, or undefined to try the next. For example `privateDecrypt` of Node.js, with `RSA_PKCS1_PADDING`. */
	readonly unwrapKey?: (key: OfficeCertificateKey) => Later<Uint8Array | undefined>;
	/** The 16-byte content key that the use licence grants. */
	readonly contentKey?: (protection: OfficeRightsProtection) => Later<Uint8Array | undefined>;
	/** Decrypts the content itself: a rights management client that keeps its key, or the extension. */
	readonly decryptContent?: (content: OfficeProtectedContent, protection: OfficeRightsProtection | OfficeExtensibleProtection) => Later<Uint8Array>;
}

const RIGHTS_TRANSFORM = '{C73DFACD-061F-43B0-8B64-0C620D2A8B50}', RIGHTS_NAME = 'Microsoft.Metadata.DRMTransform';
const EXTENSIBLE_FLAG = 0x10, BLOCK = 16;
const ONENOTE = Uint8Array.of(0xe4, 0x52, 0x5c, 0x7b, 0x8c, 0xd8, 0xa7, 0x4d);
const BINARY = { stream: '\tDRMContent', space: '\tDRMDataSpace', transform: '\tDRMTransform' }, OOXML = { stream: 'EncryptedPackage', space: 'DRMEncryptedDataSpace', transform: 'DRMEncryptedTransform' };

const damaged = (what: string): never => { throw new Ole2PasswordError('unsupported-encryption', `The ${what} of the file is damaged.`); };
const refuse = (reason: string): never => { throw new UnsupportedOle2EditError(reason); };
const copyOf = (input: Uint8Array | ArrayBuffer): Uint8Array => new Uint8Array(ArrayBuffer.isView(input) ? input : new Uint8Array(input));
const starts = (bytes: Uint8Array, magic: ArrayLike<number>): boolean => bytes.length >= magic.length && Array.prototype.every.call(magic, (byte: number, i: number) => bytes[i] === byte);
const utf16 = (bytes: Uint8Array): string => new TextDecoder('utf-16le').decode(bytes);
const base64Text = (value: string): string => utf16(base64Decode(value.replace(/\s/g, '')));

interface Detected { readonly protection: OfficeKeyProtection; readonly stream: Uint8Array }

function readUserLicense(bytes: Uint8Array): OfficeUserLicense {
	try {
		const reader = new ItemReader(bytes), header = reader.u32(), user = base64Text(reader.utf8());
		reader.at = header;
		const chain = reader.utf8();
		return { user, certificates: Array.from(chain.matchAll(/<CERTIFICATE>([^<]*)<\/CERTIFICATE>/gi), (match) => base64Text(match[1]!)) };
	} catch { return damaged('user licence'); }
}

function detectRights(bytes: Uint8Array): Detected | undefined {
	const spaces = readOfficeDataSpaces(bytes) ?? [], rights = spaces.find((space) => space.transforms.some(({ id }) => id.toUpperCase() === RIGHTS_TRANSFORM) && space.content.some((path) => path.length === 1 && [BINARY.stream, OOXML.stream].includes(path[0]!)));
	if (!rights) return undefined;
	if (rights.transforms.length !== 1) throw new Ole2PasswordError('unsupported-encryption', 'The protected content has a further transform.');
	const name = rights.content.find((path) => path.length === 1)![0]!, transform = rights.transforms[0]!, stream = readCompoundFileStream(bytes, [name]);
	if (!stream) return damaged('protected content');
	let license: string;
	try {
		const reader = new ItemReader(transform.data);
		// The header can grow in later versions; it states its size.
		reader.at = reader.u32();
		license = reader.utf8();
	} catch { return damaged('issuance licence'); }
	const userLicenses = transform.streams.filter((item) => /^EUL-/i.test(item)).map((item) => readUserLicense(readCompoundFileStream(bytes, [DATA_SPACES, 'TransformInfo', transform.name, item]) ?? new Uint8Array()));
	return {
		stream,
		protection: { kind: 'rights-management', format: name === BINARY.stream ? 'binary' : 'ooxml', license, userLicenses, hasViewerCopy: spaces.some((space) => space.content.some((path) => path[0] === '\tDRMViewerContent')) },
	};
}

const entities: Readonly<Record<string, string>> = { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' };
const unescapeXml = (value: string): string => value.replace(/&(\w+|#\d+|#x[\da-f]+);/gi, (all, name: string) => name[0] === '#' ? String.fromCodePoint(Math.min(0x10ffff, name[1]!.toLowerCase() === 'x' ? parseInt(name.slice(2), 16) : Number(name.slice(1)))) : entities[name] ?? all);
const escapeXml = (value: string): string => value.replace(/[<>&"]/g, (char) => `&${Object.keys(entities).find((name) => entities[name] === char)!};`);

function readExtensible(info: Uint8Array): OfficeExtensibleProtection | undefined {
	const view = new DataView(info.buffer, info.byteOffset, info.byteLength);
	if (info.length < 12 || view.getUint16(2, true) !== 3 || ![3, 4].includes(view.getUint16(0, true))) return undefined;
	const size = view.getUint32(8, true), at = 12 + size;
	if (!(view.getUint32(4, true) & EXTENSIBLE_FLAG) || size < 34 || at + 2 > info.length || view.getUint16(at, true) !== 0xfeff) return damaged('encryption header');
	const rest = utf16(info.subarray(at + 2)), end = /<\/(?:[\w.-]+:)?EncryptionData\s*>\0?/.exec(rest);
	const provider = /<(?:[\w.-]+:)?EncryptionProvider\s([^<>]*)>/.exec(rest)?.[1], data = /<(?:[\w.-]+:)?EncryptionProviderData\s*>([\w+/=\s]*)<\//.exec(rest)?.[1];
	const attribute = (name: string): string | undefined => { const found = new RegExp(`(?:^|\\s)${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(provider ?? ''); return found ? unescapeXml(found[1] ?? found[2]!) : undefined; };
	const id = attribute('Id');
	if (!end || !id) return damaged('encryption header');
	return {
		kind: 'extensible', format: 'ooxml', provider: id, url: attribute('Url') ?? '', data: base64Decode((data ?? '').replace(/\s/g, '')), module: utf16(info.subarray(12 + 32, at)).replace(/\0.*$/s, ''),
		verifier: new Uint8Array(info.subarray(at + 2 + (end.index + end[0].length) * 2)),
	};
}

function detect(bytes: Uint8Array): Detected | undefined {
	if (!starts(bytes, OLE_MAGIC)) return undefined;
	const info = readCompoundFileStream(bytes, ['EncryptionInfo']), stream = readCompoundFileStream(bytes, ['EncryptedPackage']);
	if (info && stream) {
		const agile = readAgileKeys(info, stream);
		if (agile) {
			const { keyBits, hash, hasPassword, certificates } = agile;
			return certificates.length ? { stream, protection: { kind: 'certificate', format: 'ooxml', keyBits, hash, hasPassword, keys: certificates.map(({ certificate, encryptedKey }) => ({ certificate, encryptedKey })) } } : undefined;
		}
		const extensible = readExtensible(info);
		return extensible && { stream, protection: extensible };
	}
	return detectRights(bytes);
}

/**
 * How a file is protected by certificates, rights management or an extension;
 * undefined when it is not. Needs no key. A file with a password only is not
 * reported: `readOfficeEncryption` tells about that.
 */
export function readOfficeKeyProtection(input: Uint8Array | ArrayBuffer): OfficeKeyProtection | undefined {
	return detect(copyOf(input))?.protection;
}

function contentOf(stream: Uint8Array): OfficeProtectedContent {
	if (stream.length < 8) return damaged('protected content');
	const view = new DataView(stream.buffer, stream.byteOffset, 8), size = view.getUint32(0, true) + view.getUint32(4, true) * 0x100000000, encrypted = stream.slice(8);
	return size > encrypted.length ? damaged('protected content') : { encrypted, size };
}
const required = (what: string): never => { throw new Ole2PasswordError('key-required', `The file is protected; pass ${what}.`); };
/** Rights management has no check of its own, so a wrong key shows in what comes out. */
function checked(bytes: Uint8Array, size: number): Uint8Array {
	const content = bytes.subarray(0, size);
	if (!(bytes instanceof Uint8Array) || content.length !== size || !(isZipPackage(content) || starts(content, OLE_MAGIC) || starts(content, ONENOTE)))
		throw new Ole2PasswordError('wrong-key', 'The key does not decrypt the file.');
	return new Uint8Array(content);
}

/**
 * Open a file that is protected by certificates, rights management or an
 * extension, with keys from the caller. Returns the DOC, XLS or PPT file or
 * the zip package inside; a file without such protection is returned as a
 * copy. Throws `Ole2PasswordError` with `key-required` or `wrong-key`.
 */
export async function decryptOfficeDocumentWithKeys(input: Uint8Array | ArrayBuffer, keys: OfficeKeySource): Promise<Uint8Array> {
	const bytes = copyOf(input), found = detect(bytes);
	if (!found) return bytes;
	const { protection, stream } = found;
	if (protection.kind === 'certificate') {
		if (!keys.unwrapKey) return required('unwrapKey');
		const agile = readAgileKeys(readCompoundFileStream(bytes, ['EncryptionInfo'])!, stream)!;
		let tried = false;
		for (const entry of agile.certificates) {
			const secret = await keys.unwrapKey({ certificate: entry.certificate, encryptedKey: entry.encryptedKey });
			if (secret === undefined) continue;
			tried = true;
			// The specification has an entry discarded whose verifier does not match its key.
			const opened = agile.open(entry, new Uint8Array(secret));
			if (opened) return new Uint8Array(opened);
		}
		return tried ? checked(new Uint8Array(), 1) : required('the key for one of its certificates');
	}
	const content = contentOf(stream);
	if (protection.kind === 'rights-management') {
		const key = await keys.contentKey?.(protection);
		if (key !== undefined) {
			if (key.length !== BLOCK) throw new Ole2PasswordError('wrong-key', 'A content key has 16 bytes.');
			return checked(new AesKey(new Uint8Array(key)).decryptEcb(content.encrypted.subarray(0, content.encrypted.length - (content.encrypted.length % BLOCK))), content.size);
		}
	}
	if (!keys.decryptContent) return required(protection.kind === 'extensible' ? 'decryptContent' : 'contentKey or decryptContent');
	return checked(await keys.decryptContent(content, protection), content.size);
}

const withLength = (size: number, encrypted: Uint8Array): Uint8Array => concatArrays(uint32LE(size % 0x100000000), uint32LE(Math.floor(size / 0x100000000)), encrypted);
const padded = (bytes: Uint8Array): Uint8Array => bytes.length % BLOCK ? concatArrays(bytes, new Uint8Array(BLOCK - (bytes.length % BLOCK))) : bytes;
const utf8Item = (value: string): Uint8Array => {
	const bytes = new TextEncoder().encode(value);
	return concatArrays(uint32LE(bytes.length), bytes, new Uint8Array(-bytes.length & 3));
};

/** What a rights management client has obtained for a document. */
export interface OfficeRightsOptions {
	/** The signed issuance licence, XrML text. */
	readonly license: string;
	/** Use licences to keep in the file, at least the one of its author. */
	readonly userLicenses: readonly OfficeUserLicense[];
	/** The 16-byte key that the licences grant. */
	readonly contentKey?: Uint8Array;
	/** Encrypts the content instead of `contentKey`. It gets whole blocks, padded with zeros. */
	readonly encryptContent?: (content: Uint8Array) => Later<Uint8Array>;
	/** For DOC, XLS and PPT: a file whose content programs without rights management show in place of the document. */
	readonly placeholder?: Uint8Array;
}

function userLicenseNode(space: string, { user, certificates }: OfficeUserLicense): CompoundFileNode {
	if (!/^(?:Windows|Passport):[^\s@]+@[^\s@]+$/.test(user) || !certificates.length) return refuse('invalid-user-license');
	const id = utf8Item(base64Encode(encodePasswordUtf16LE(user))), name = olePropertySetName(formatGuid(getCrypto().getRandomValues(new Uint8Array(16)))).slice(1).toUpperCase();
	const chain = `<?xml version="1.0"?><CERTIFICATECHAIN>${certificates.map((certificate) => `<CERTIFICATE>${base64Encode(encodePasswordUtf16LE(certificate))}</CERTIFICATE>`).join('')}</CERTIFICATECHAIN>`;
	return { path: [DATA_SPACES, 'TransformInfo', space, `EUL-${name}`], data: concatArrays(uint32LE(id.length + 4), id, utf8Item(chain)) };
}

/**
 * Put a DOC, XLS or PPT file, or the zip package of a DOCX, XLSX or PPTX file,
 * under rights management. The licences and their key come from the caller's
 * rights management client; nothing here talks to a server.
 */
export async function protectOfficeDocumentWithRights(input: Uint8Array | ArrayBuffer, options: OfficeRightsOptions): Promise<Uint8Array> {
	const bytes = copyOf(input), ooxml = isZipPackage(bytes), names = ooxml ? OOXML : BINARY, { license, userLicenses, contentKey, encryptContent, placeholder } = options;
	if (!ooxml && !starts(bytes, OLE_MAGIC)) return refuse('rights-management-not-supported');
	if (!ooxml && (detect(bytes) || readCompoundFileStream(bytes, ['EncryptionInfo']))) return refuse('already-encrypted');
	if (typeof license !== 'string' || !license) return refuse('missing-issuance-license');
	if (!userLicenses?.length) return refuse('missing-user-license');
	if (contentKey ? contentKey.length !== BLOCK : !encryptContent) return refuse('invalid-content-key');
	if (placeholder && ooxml) return refuse('placeholder-not-supported');
	const plain = padded(bytes), encrypted = contentKey ? new AesKey(new Uint8Array(contentKey)).encryptEcb(plain) : await encryptContent!(new Uint8Array(plain));
	if (!(encrypted instanceof Uint8Array) || encrypted.length < plain.length) return refuse('invalid-encrypted-content');
	const outer = placeholder ? listCompoundFile(placeholder) : { nodes: [], options: {} };
	return buildCompoundFile([
		...outer.nodes, { path: [names.stream], data: withLength(bytes.length, encrypted) },
		...dataSpaceNodes(names.stream, names.space, names.transform, RIGHTS_TRANSFORM, RIGHTS_NAME, concatArrays(uint32LE(4), utf8Item(license))),
		...userLicenses.map((item) => userLicenseNode(names.transform, item)),
	], outer.options);
}

export interface OfficeExtensionOptions {
	/** Identifier of the extension: a GUID, with or without braces. */
	readonly provider: string;
	readonly url: string;
	readonly data?: Uint8Array;
	/** Encrypts the package. It gets the zip file as it is; the length is stored in front. */
	readonly encryptContent: (content: Uint8Array) => Later<Uint8Array>;
	/** An `EncryptionVerifier` structure, if the extension uses one. */
	readonly verifier?: Uint8Array;
}

/** Encrypt the zip package of a DOCX, XLSX or PPTX file with an extension of Office, which does the encryption itself. */
export async function protectOfficeDocumentWithExtension(input: Uint8Array | ArrayBuffer, options: OfficeExtensionOptions): Promise<Uint8Array> {
	const bytes = copyOf(input), id = /^\{?([\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12})\}?$/i.exec(options.provider)?.[1];
	if (!isZipPackage(bytes)) return refuse('extensible-encryption-needs-a-package');
	if (!id) return refuse('invalid-provider');
	const encrypted = await options.encryptContent(new Uint8Array(bytes)), module = encodePasswordUtf16LE(`{${id}}\0`);
	if (!(encrypted instanceof Uint8Array) || encrypted.length < bytes.length) return refuse('invalid-encrypted-content');
	const xml = `<EncryptionData xmlns="urn:schemas-microsoft-com:office:office"><EncryptionProvider Id="{${id}}" Url="${escapeXml(options.url)}"><EncryptionProviderData>${base64Encode(options.data ?? new Uint8Array())}</EncryptionProviderData></EncryptionProvider></EncryptionData>`;
	const info = concatArrays(
		Uint8Array.of(4, 0, 3, 0), uint32LE(EXTENSIBLE_FLAG), uint32LE(32 + module.length), uint32LE(EXTENSIBLE_FLAG), new Uint8Array(28), module,
		Uint8Array.of(0xff, 0xfe), encodePasswordUtf16LE(xml), options.verifier ?? new Uint8Array(),
	);
	return buildCompoundFile([{ path: ['EncryptedPackage'], data: withLength(bytes.length, encrypted) }, ...dataSpaces(), { path: ['EncryptionInfo'], data: info }]);
}
