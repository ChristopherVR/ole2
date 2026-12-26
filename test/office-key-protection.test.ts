import { createCipheriv, createDecipheriv, privateDecrypt, publicEncrypt, constants, X509Certificate } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, decryptOfficeDocument, decryptOfficeDocumentWithKeys, encryptOfficeDocument, listCompoundFile, Ole2PasswordError, parseDoc, protectOfficeDocumentWithExtension, protectOfficeDocumentWithRights,
	readOfficeDataSpaces, readOfficeEncryption, readOfficeKeyProtection, UnsupportedOle2EditError, type OfficeCertificateProtection, type OfficeExtensibleProtection, type OfficeRightsProtection,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';
import { selfSigned } from './helpers/certificate.js';

const load = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));
const PASSWORD = 'Test-Pass-1', zip = decryptOfficeDocument(load('protected/protected.docx'), PASSWORD), doc = load('ole-word-97.doc');
async function code(run: () => unknown): Promise<string | undefined> {
	try { await run(); } catch (error) {
		expect(error).toSatisfy((item) => item instanceof Ole2PasswordError || item instanceof UnsupportedOle2EditError);
		return error instanceof Ole2PasswordError ? error.code : (error as UnsupportedOle2EditError).reason;
	}
	return undefined;
}
const change = (bytes: Uint8Array, name: string, edit: (data: Uint8Array) => Uint8Array | undefined) => {
	const { nodes, options } = listCompoundFile(bytes);
	return buildCompoundFile(nodes.flatMap((node) => { const data = node.path.at(-1) === name ? edit(new Uint8Array(node.data!)) : node.data; return data || node.path.at(-1) !== name ? [{ ...node, data }] : []; }), options);
};
const hex = (text: string) => new Uint8Array(Buffer.from(text.replace(/\s/g, ''), 'hex'));

describe('packages with keys for certificates', () => {
	const first = selfSigned('First'), second = selfSigned('Second', 'rsa', true), other = selfSigned('Other');
	const bytes = encryptOfficeDocument(zip, PASSWORD, { spinCount: 1000, certificates: [{ certificate: first.certificate }, { certificate: second.pem }] });
	it('opens with a private key as well as with the password', async () => {
		auditCfb(bytes);
		expect(decryptOfficeDocument(bytes, PASSWORD)).toEqual(zip);
		expect(readOfficeEncryption(bytes)).toMatchObject({ scheme: 'agile', spinCount: 1000 });
		const found = readOfficeKeyProtection(bytes) as OfficeCertificateProtection;
		expect(found).toMatchObject({ kind: 'certificate', format: 'ooxml', keyBits: 256, hash: 'sha512', hasPassword: true });
		expect(found.keys.map(({ certificate }) => new X509Certificate(certificate).subject)).toEqual(['CN=First', 'CN=Second']);
		for (const { certificate, unwrap } of [first, second])
			expect(await decryptOfficeDocumentWithKeys(bytes, { unwrapKey: (key) => Buffer.from(key.certificate).equals(certificate) ? unwrap(key.encryptedKey) : undefined })).toEqual(zip);
		expect(new TextDecoder().decode(listCompoundFile(bytes).nodes.find((node) => node.path[0] === 'EncryptionInfo')!.data)).toContain('uri="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><c:encryptedKey encryptedKeyValue="');
	});
	it('does not open without the right key', async () => {
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, {}))).toBe('key-required');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { unwrapKey: () => undefined }))).toBe('key-required');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { unwrapKey: () => new Uint8Array(32) }))).toBe('wrong-key');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { unwrapKey: () => new Uint8Array(5) }))).toBe('wrong-key');
		// With another private key, RSA gives other bytes, or refuses the value because its modulus is smaller.
		const unrelated = (encrypted: Uint8Array): Uint8Array => { try { return other.unwrap(encrypted); } catch { return new Uint8Array(32).fill(1); } };
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { unwrapKey: (key) => unrelated(key.encryptedKey) }))).toBe('wrong-key');
		const damaged = change(bytes, 'EncryptedPackage', (data) => { data[5000]! ^= 1; return data; });
		expect(await code(() => decryptOfficeDocumentWithKeys(damaged, { unwrapKey: (key) => first.unwrap(key.encryptedKey) }))).toBe('damaged-package');
	});
	it('opens a package that has no password entry, and one with a damaged certificate entry', async () => {
		const edit = (from: RegExp, to: string) => change(bytes, 'EncryptionInfo', (data) => new Uint8Array(Buffer.from(Buffer.from(data).toString('latin1').replace(from, to), 'latin1')));
		const only = edit(/<keyEncryptor uri="[^"]*password">.*?<\/keyEncryptor>/, '');
		expect(readOfficeKeyProtection(only)).toMatchObject({ kind: 'certificate', hasPassword: false });
		expect(await code(() => decryptOfficeDocument(only, PASSWORD))).toBe('unsupported-encryption');
		expect(await decryptOfficeDocumentWithKeys(only, { unwrapKey: async (key) => first.unwrap(key.encryptedKey) })).toEqual(zip);
		const damaged = edit(/X509Certificate="/, 'X509Certificate="!');
		expect((readOfficeKeyProtection(damaged) as OfficeCertificateProtection).keys).toHaveLength(1);
		expect(decryptOfficeDocument(damaged, PASSWORD)).toEqual(zip);
	});
	it('leaves another kind of key to the caller', async () => {
		const curve = selfSigned('Curve', 'ec'), seen: Uint8Array[] = [];
		expect(await code(() => encryptOfficeDocument(zip, PASSWORD, { certificates: [{ certificate: curve.certificate }] }))).toBe('certificate-without-an-rsa-key-needs-wrapKey');
		const wrapped = encryptOfficeDocument(zip, PASSWORD, { spinCount: 0, keyBits: 128, hash: 'sha256', certificates: [{ certificate: curve.certificate, wrapKey: (key) => { seen.push(key.slice()); return key.map((byte) => byte ^ 0x5a); } }] });
		expect(seen[0]).toHaveLength(16);
		expect(await decryptOfficeDocumentWithKeys(wrapped, { unwrapKey: ({ encryptedKey }) => encryptedKey.map((byte) => byte ^ 0x5a) })).toEqual(zip);
		const node = encryptOfficeDocument(zip, PASSWORD, { spinCount: 0, certificates: [{ certificate: first.certificate, wrapKey: (key) => publicEncrypt({ key: new X509Certificate(first.certificate).publicKey, padding: constants.RSA_PKCS1_PADDING }, key) }] });
		expect(await decryptOfficeDocumentWithKeys(node, { unwrapKey: (key) => first.unwrap(key.encryptedKey) })).toEqual(zip);
	});
	it('refuses what is not a certificate, or has no place for one', async () => {
		for (const certificate of [new Uint8Array(), 'text', first.certificate.subarray(0, 100), new Uint8Array(400).fill(0x30)])
			expect(await code(() => encryptOfficeDocument(zip, PASSWORD, { certificates: [{ certificate }] }))).toBe('unsupported-encryption');
		const certificates = [{ certificate: first.certificate }];
		expect(await code(() => encryptOfficeDocument(zip, PASSWORD, { scheme: 'standard', certificates }))).toBe('unsupported-encryption');
		expect(await code(() => encryptOfficeDocument(doc, PASSWORD, { certificates }))).toBe('binary-files-do-not-support-agile-or-standard-encryption');
	});
});

const LICENSE = '<?xml version="1.0"?><XrML version="1.2" xmlns="" purpose="Publishing-License"><BODY type="Microsoft Rights Label" version="3.0">Größe</BODY></XrML>';
const USERS = [{ user: 'Windows:user@contoso.com', certificates: ['<XrML version="1.2" xmlns="" purpose="Content-License"/>', '<XrML purpose="Principal-Certificate"/>'] }, { user: 'Passport:a@example.org', certificates: ['<XrML/>'] }];
const KEY = Uint8Array.from({ length: 16 }, (_, i) => i * 7 + 1);

describe('files under rights management', () => {
	it.each([['ooxml', zip], ['binary', doc]] as const)('writes and opens the %s form', async (format, content) => {
		const bytes = await protectOfficeDocumentWithRights(content, { license: LICENSE, userLicenses: USERS, contentKey: KEY });
		auditCfb(bytes);
		const found = readOfficeKeyProtection(bytes) as OfficeRightsProtection;
		expect({ ...found, userLicenses: [...found.userLicenses].sort((a, b) => b.user.localeCompare(a.user)) }).toEqual({ kind: 'rights-management', format, license: LICENSE, userLicenses: USERS, hasViewerCopy: false });
		expect(await decryptOfficeDocumentWithKeys(bytes, { contentKey: (item) => item.license === LICENSE ? KEY : undefined })).toEqual(content);
		// The content is AES-128 in ECB mode, as another implementation reads it.
		const stream = listCompoundFile(bytes).nodes.find((node) => node.path[0] === (format === 'ooxml' ? 'EncryptedPackage' : '\tDRMContent'))!.data!;
		const decipher = createDecipheriv('aes-128-ecb', KEY, null).setAutoPadding(false);
		expect(new Uint8Array(Buffer.concat([decipher.update(stream.subarray(8)), decipher.final()]).subarray(0, Number(Buffer.from(stream).readBigUInt64LE())))).toEqual(content);
		expect(await code(() => decryptOfficeDocument(bytes))).toBe('unsupported-encryption');
		expect(await code(() => readOfficeEncryption(bytes))).toBe('unsupported-encryption');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, {}))).toBe('key-required');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { contentKey: () => new Uint8Array(16) }))).toBe('wrong-key');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { contentKey: () => new Uint8Array(3) }))).toBe('wrong-key');
	});
	it('lets a client that keeps its key do the encryption', async () => {
		const iv = Buffer.alloc(16), bytes = await protectOfficeDocumentWithRights(zip, {
			license: LICENSE, userLicenses: USERS, encryptContent: async (content) => { const cipher = createCipheriv('aes-256-cbc', Buffer.alloc(32, 1), iv); return Buffer.concat([cipher.update(content), cipher.final()]); },
		});
		expect(await decryptOfficeDocumentWithKeys(bytes, {
			decryptContent: ({ encrypted, size }) => { const cipher = createDecipheriv('aes-256-cbc', Buffer.alloc(32, 1), iv); return Buffer.concat([cipher.update(encrypted), cipher.final()]).subarray(0, size); },
		})).toEqual(zip);
	});
	it('keeps a readable file beside a protected binary one', async () => {
		const bytes = await protectOfficeDocumentWithRights(load('ole-word-97.doc'), { license: LICENSE, userLicenses: USERS, contentKey: KEY, placeholder: doc });
		expect(parseDoc(bytes).getBytes()).toEqual(bytes);
		expect(await decryptOfficeDocumentWithKeys(bytes, { contentKey: () => KEY })).toEqual(doc);
	});
	it('reads the example streams of the specification', () => {
		// [MS-OFFCRYPTO] 3.2 to 3.5, with the licence and the certificate chain cut short.
		const header = hex('58000000 01000000 4C000000 7B004300 37003300 44004600 41004300 44002D00 30003600 31004600 2D003400 33004200 30002D00 38004200 36003400 2D003000 43003600 32003000 44003200 41003800 42003500 30007D00 3E000000 4D006900 63007200 6F007300 6F006600 74002E00 4D006500 74006100 64006100 74006100 2E004400 52004D00 54007200 61006E00 73006600 6F007200 6D000000 01000000 01000000 01000000 04000000 06000000 3C3F786D 6C200000');
		const definition = hex('08000000 01000000 2A000000 44005200 4D004500 6E006300 72007900 70007400 65006400 54007200 61006E00 73006600 6F007200 6D000000');
		const user = Buffer.concat([hex('48000000 40000000'), Buffer.from('VwBpAG4AZABvAHcAcwA6AHUAcwBlAHIAQABjAG8AbgB0AG8AcwBvAC4AYwBvAG0A'), hex('57000000'), Buffer.from('<?xml version="1.0"?><CERTIFICATECHAIN><CERTIFICATE>PABYAHIA</CERTIFICATE></CERTIFICATECHAIN>')]);
		user.writeUInt32LE(user.length - 76, 72);
		const written = readOfficeDataSpaces(buildSample(header, definition, user))!;
		expect(written).toMatchObject([{ name: 'DRMEncryptedDataSpace', content: [['EncryptedPackage']], transforms: [{ name: 'DRMEncryptedTransform', id: '{C73DFACD-061F-43B0-8B64-0C620D2A8B50}', className: 'Microsoft.Metadata.DRMTransform', streams: ['EUL-ETRHA1143ZLUDD412YTI3M5CTZ'] }] }]);
		expect(readOfficeKeyProtection(buildSample(header, definition, user))).toEqual({ kind: 'rights-management', format: 'ooxml', license: '<?xml ', userLicenses: [{ user: 'Windows:user@contoso.com', certificates: ['<Xr'] }], hasViewerCopy: false });
	});
	it('writes the example streams of the specification', async () => {
		const bytes = await protectOfficeDocumentWithRights(zip, { license: '<?xml ', userLicenses: [USERS[0]!], contentKey: KEY }), { nodes } = listCompoundFile(bytes);
		const stream = (name: string) => Buffer.from(nodes.find((node) => node.path.at(-1) === name)!.data!).toString('hex');
		expect(stream('DRMEncryptedDataSpace')).toBe('08000000010000002a000000440052004d0045006e0063007200790070007400650064005400720061006e00730066006f0072006d000000');
		expect(stream('\x06Primary')).toMatch(/^58000000010000004c0000007b004300370033.*01000000010000000100000004000000060000003c3f786d6c200000$/);
		const user = nodes.find((node) => /^EUL-[A-Z0-5]{26}$/.test(node.path.at(-1)!))!.data!;
		expect(Buffer.from(user.subarray(0, 72)).toString('latin1')).toBe('H\0\0\0@\0\0\0VwBpAG4AZABvAHcAcwA6AHUAcwBlAHIAQABjAG8AbgB0AG8AcwBvAC4AYwBvAG0A');
	});
	it('refuses incomplete input', async () => {
		const good = { license: LICENSE, userLicenses: USERS, contentKey: KEY };
		for (const [content, options, reason] of [
			[zip, { ...good, license: '' }, 'missing-issuance-license'], [zip, { ...good, userLicenses: [] }, 'missing-user-license'], [zip, { ...good, contentKey: KEY.subarray(1) }, 'invalid-content-key'],
			[zip, { ...good, userLicenses: [{ user: 'user', certificates: ['x'] }] }, 'invalid-user-license'], [zip, { ...good, placeholder: doc }, 'placeholder-not-supported'], [new Uint8Array(50), good, 'rights-management-not-supported'],
			[await protectOfficeDocumentWithRights(doc, good), good, 'already-encrypted'],
		] as const) expect(await code(() => protectOfficeDocumentWithRights(content, options))).toBe(reason);
	});
});
/** The data spaces of a package from given streams. */
function buildSample(primary: Uint8Array, definition: Uint8Array, user: Uint8Array): Uint8Array {
	const text = (value: string) => { const bytes = Buffer.from(value, 'utf16le'), size = Buffer.alloc(4); size.writeUInt32LE(bytes.length); return Buffer.concat([size, bytes, Buffer.alloc(-bytes.length & 3)]); };
	const entry = Buffer.concat([hex('00000000 01000000 00000000'), text('EncryptedPackage'), text('DRMEncryptedDataSpace')]);
	entry.writeUInt32LE(entry.length);
	const root = '\x06DataSpaces', transform = [root, 'TransformInfo', 'DRMEncryptedTransform'];
	return buildCompoundFile([
		{ path: ['EncryptedPackage'], data: new Uint8Array(24) }, { path: [root, 'DataSpaceMap'], data: Buffer.concat([hex('08000000 01000000'), entry]) }, { path: [root, 'DataSpaceInfo', 'DRMEncryptedDataSpace'], data: definition },
		{ path: [...transform, '\x06Primary'], data: primary }, { path: [...transform, 'EUL-ETRHA1143ZLUDD412YTI3M5CTZ'], data: user },
	]);
}

describe('packages encrypted by an extension', () => {
	const provider = '{12345678-9ABC-DEF0-1234-56789ABCDEF0}', flip = (content: Uint8Array) => content.map((byte) => byte ^ 0xa5);
	it('hands the content to the extension', async () => {
		const verifier = payload(56), bytes = await protectOfficeDocumentWithExtension(zip, { provider: provider.slice(1, -1), url: 'https://example.org/?a=1&b="2"', data: payload(100), encryptContent: (content) => Buffer.concat([flip(content), Buffer.alloc(7)]), verifier });
		auditCfb(bytes);
		const found = readOfficeKeyProtection(bytes) as OfficeExtensibleProtection;
		expect(found).toEqual({ kind: 'extensible', format: 'ooxml', provider, url: 'https://example.org/?a=1&b="2"', data: payload(100), module: provider, verifier });
		expect(await decryptOfficeDocumentWithKeys(bytes, { decryptContent: ({ encrypted }, protection) => protection.kind === 'extensible' && protection.provider === provider ? flip(encrypted) : encrypted })).toEqual(zip);
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, {}))).toBe('key-required');
		expect(await code(() => decryptOfficeDocumentWithKeys(bytes, { decryptContent: ({ encrypted }) => encrypted }))).toBe('wrong-key');
		expect(await code(() => decryptOfficeDocument(bytes, PASSWORD))).toBe('unsupported-encryption');
	});
	it('refuses incomplete input', async () => {
		const good = { provider, url: '', encryptContent: flip };
		expect(await code(() => protectOfficeDocumentWithExtension(doc, good))).toBe('extensible-encryption-needs-a-package');
		expect(await code(() => protectOfficeDocumentWithExtension(zip, { ...good, provider: 'x' }))).toBe('invalid-provider');
		expect(await code(() => protectOfficeDocumentWithExtension(zip, { ...good, encryptContent: () => new Uint8Array() }))).toBe('invalid-encrypted-content');
	});
});
const payload = (size: number) => Uint8Array.from({ length: size }, (_, i) => (i * 17 + 3) & 255);

describe('the guide to other keys', () => {
	const guide = readFileSync(new URL('../docs/password-protection.md', import.meta.url), 'utf8');
	const [opens, writes] = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)].slice(-2).map((match) => match[1]!.replace(/^import .*$/gm, ''));
	const run = (code: string, values: Record<string, unknown>): Promise<unknown> => {
		const AsyncFunction = (async () => {}).constructor as new (...parts: string[]) => (...given: unknown[]) => Promise<unknown>;
		return new AsyncFunction(...Object.keys(values), code)(...Object.values(values));
	};
	it('opens a file with each kind of key', async () => {
		const owner = selfSigned('Owner'), client = { decrypt: (content: Uint8Array) => content.map((byte) => byte ^ 0xa5) };
		const values = { constants, privateDecrypt, decryptOfficeDocumentWithKeys, readOfficeKeyProtection, privateKey: owner.privateKey, client, rightsClient: { keyFor: () => KEY } };
		const open = (bytes: Uint8Array) => run(`${opens}; return [protection.kind, plain];`, { ...values, bytes });
		expect(await open(encryptOfficeDocument(zip, PASSWORD, { spinCount: 1000, certificates: [{ certificate: owner.certificate }] }))).toEqual(['certificate', zip]);
		expect(await open(await protectOfficeDocumentWithExtension(zip, { provider: '{12345678-9ABC-DEF0-1234-56789ABCDEF0}', url: '', encryptContent: client.decrypt }))).toEqual(['extensible', zip]);
	});
	it('writes each kind of file', async () => {
		const values = { encryptOfficeDocument, protectOfficeDocumentWithRights, protectOfficeDocumentWithExtension, zip, bytes: doc, password: PASSWORD, derOrPem: selfSigned('Owner').pem, license: LICENSE, userLicenses: USERS, contentKey: KEY, provider: '{12345678-9ABC-DEF0-1234-56789ABCDEF0}', url: '', data: payload(9), encryptContent: (content: Uint8Array) => content.map((byte) => byte ^ 1) };
		await expect(run(writes!, values)).resolves.toBeUndefined();
	});
});

describe('protection of other files', () => {
	it('says nothing about a file without it', async () => {
		for (const bytes of [doc, zip, load('protected/protected.docx'), load('protected/protected-standard.xlsx'), load('protected/protected.doc'), new Uint8Array(4)]) {
			expect(readOfficeKeyProtection(bytes)).toBeUndefined();
			expect(await decryptOfficeDocumentWithKeys(bytes, {})).toEqual(bytes);
		}
		expect(readOfficeDataSpaces(doc)).toBeUndefined();
		expect(readOfficeDataSpaces(load('protected/protected.docx'))).toMatchObject([{ name: 'StrongEncryptionDataSpace', transforms: [{ id: '{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}', className: 'Microsoft.Container.EncryptionTransform' }] }]);
	});
	it('gives a clear error for damage', async () => {
		let state = 5, opened = 0, refused = 0;
		const next = (limit: number) => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return (state >> 8) % limit; };
		const samples = [
			await protectOfficeDocumentWithRights(doc, { license: LICENSE, userLicenses: USERS, contentKey: KEY }), await protectOfficeDocumentWithRights(zip, { license: LICENSE, userLicenses: USERS, contentKey: KEY }),
			await protectOfficeDocumentWithExtension(zip, { provider: '{12345678-9ABC-DEF0-1234-56789ABCDEF0}', url: 'x', encryptContent: (content) => content }),
			encryptOfficeDocument(zip, PASSWORD, { spinCount: 0, certificates: [{ certificate: selfSigned('x').certificate, wrapKey: (key) => key }] }),
		].map((bytes) => listCompoundFile(bytes));
		for (let i = 0; i < 1200; i++) {
			const { nodes, options } = samples[i % samples.length]!, streams = nodes.filter((node) => node.data?.length && !node.path[0]!.includes('Content') && node.path[0] !== 'EncryptedPackage');
			const target = streams[next(streams.length)]!, data = new Uint8Array(target.data!).slice(0, next(4) ? undefined : next(target.data!.length));
			for (let n = 0; n < 1 + next(3) && data.length; n++) data[next(Math.min(data.length, next(2) ? 40 : data.length))] = next(256);
			const bytes = buildCompoundFile(nodes.map((node) => node === target ? { ...node, data } : node), options);
			const result = await code(() => decryptOfficeDocumentWithKeys(bytes, { contentKey: () => KEY, decryptContent: ({ encrypted }) => encrypted, unwrapKey: ({ encryptedKey }) => encryptedKey }));
			if (result === undefined) opened++; else refused++;
		}
		expect(opened).toBeGreaterThan(100);
		expect(refused).toBeGreaterThan(100);
	}, 30_000);
});
