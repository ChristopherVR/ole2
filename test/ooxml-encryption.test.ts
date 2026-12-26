import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, decryptOfficeDocument, encryptOfficeDocument, listCompoundFile, Ole2PasswordError, parseOle2, parseXls,
	readOfficeEncryption, UnsupportedOle2EditError, type OfficeEncryptionOptions,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

const PASSWORD = 'Test-Pass-1';
const load = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/protected/${path}`, import.meta.url)));
const code = (run: () => unknown) => {
	try { run(); } catch (error) {
		expect(error).toBeInstanceOf(Ole2PasswordError);
		return (error as Ole2PasswordError).code;
	}
	return undefined;
};
const streams = (bytes: Uint8Array) => new Map(listCompoundFile(bytes).nodes.map((node) => [node.path.join('/'), node.data && Buffer.from(node.data).toString('hex')]));
const withStream = (bytes: Uint8Array, name: string, change: (data: Uint8Array) => Uint8Array) => {
	const { nodes, options } = listCompoundFile(bytes);
	const node = nodes.find((item) => item.path[0] === name)!;
	node.data = change(new Uint8Array(node.data!));
	return buildCompoundFile(nodes, options);
};
/** Names in the central directory of a zip file. */
const zipNames = (zip: Uint8Array) => {
	const file = Buffer.from(zip), names: string[] = [];
	for (let at = file.indexOf('PK\x01\x02', 0, 'latin1'); at >= 0; at = file.indexOf('PK\x01\x02', at + 46, 'latin1'))
		names.push(file.subarray(at + 46, at + 46 + file.readUInt16LE(at + 28)).toString());
	return names;
};
const AGILE = { format: 'ooxml', scheme: 'agile', keyBits: 256, hash: 'sha512', spinCount: 100_000, encryptsProperties: true };

describe('encrypted Office Open XML packages', () => {
	it.each([
		['protected.docx', AGILE, 'word/document.xml'],
		['protected.xlsx', AGILE, 'xl/workbook.xml'],
		['protected.pptx', AGILE, 'ppt/presentation.xml'],
		['protected-standard.xlsx', { ...AGILE, scheme: 'standard', keyBits: 128, hash: 'sha1', spinCount: 50_000 }, 'xl/workbook.xml'],
	])('opens %s as Office wrote it', (name, encryption, part) => {
		const input = load(name);
		expect(readOfficeEncryption(input)).toEqual(encryption);
		expect(code(() => decryptOfficeDocument(input))).toBe('password-required');
		expect(code(() => decryptOfficeDocument(input, 'test-pass-1'))).toBe('wrong-password');
		expect(code(() => decryptOfficeDocument(input, ''))).toBe('wrong-password');
		expect(zipNames(decryptOfficeDocument(input, PASSWORD))).toEqual(expect.arrayContaining(['[Content_Types].xml', part]));
	});

	it.each<[string, OfficeEncryptionOptions]>([
		['agile, AES-256, SHA-512', {}],
		['agile, AES-192, SHA-384', { keyBits: 192, hash: 'sha384', spinCount: 1000 }],
		['agile, AES-128, SHA-256', { scheme: 'agile', keyBits: 128, hash: 'sha256', spinCount: 0 }],
		['agile, AES-256, SHA-1', { hash: 'sha1', spinCount: 1000 }],
		['standard, AES-128', { scheme: 'standard' }],
		['standard, AES-192', { scheme: 'standard', keyBits: 192 }],
		['standard, AES-256', { scheme: 'standard', keyBits: 256 }],
	])('writes %s', (_, options) => {
		// Several segments and an incomplete last block.
		const zip = new Uint8Array(3 * 4096 + 5).map((_byte, i) => i * 7);
		zip.set([0x50, 0x4b, 3, 4]);
		const saved = encryptOfficeDocument(zip, 'Päss-Ω', options);
		auditCfb(saved);
		expect(readOfficeEncryption(saved)).toMatchObject({ format: 'ooxml', scheme: 'agile', ...options });
		expect(decryptOfficeDocument(saved, 'Päss-Ω')).toEqual(zip);
		expect(code(() => decryptOfficeDocument(saved, 'Päss-ω'))).toBe('wrong-password');
		expect(encryptOfficeDocument(zip, 'Päss-Ω', options)).not.toEqual(saved);
	});

	it('writes the same data spaces and header as Office', () => {
		for (const name of ['protected.docx', 'protected-standard.xlsx']) {
			const input = load(name), office = streams(input), ours = streams(encryptOfficeDocument(decryptOfficeDocument(input, PASSWORD), PASSWORD, readOfficeEncryption(input)));
			expect([...ours.keys()].sort()).toEqual([...office.keys()].sort());
			for (const [path, data] of office) if (path.startsWith('\x06')) expect(ours.get(path), path).toBe(data);
			expect(ours.get('EncryptedPackage')!.length).toBe(office.get('EncryptedPackage')!.length);
			// Only salts, keys and hashes differ.
			const shape = (hex: string) => Buffer.from(hex, 'hex').toString('latin1').replace(/"[\w+/]+={1,2}"/g, '""');
			if (name === 'protected.docx') expect(shape(ours.get('EncryptionInfo')!)).toBe(shape(office.get('EncryptionInfo')!));
			else expect(ours.get('EncryptionInfo')!.slice(0, 304)).toBe(office.get('EncryptionInfo')!.slice(0, 304));
		}
	});

	it('refuses packages that were changed or cannot be opened', () => {
		const zip = Uint8Array.from({ length: 5000 }, (_, i) => [0x50, 0x4b, 3, 4][i] ?? i);
		const saved = encryptOfficeDocument(zip, PASSWORD, { spinCount: 10 });
		const flip = (at: number) => (data: Uint8Array) => { data[at]! ^= 1; return data; };
		expect(code(() => decryptOfficeDocument(withStream(saved, 'EncryptedPackage', flip(100)), PASSWORD))).toBe('damaged-package');
		expect(code(() => decryptOfficeDocument(withStream(saved, 'EncryptedPackage', flip(0)), PASSWORD))).toBe('damaged-package');
		const header = (change: (xml: string) => string) => withStream(saved, 'EncryptionInfo', (data) => new Uint8Array(Buffer.from(data.subarray(0, 8).reduce((text, byte) => text + String.fromCharCode(byte), '') + change(Buffer.from(data.subarray(8)).toString('latin1')), 'latin1')));
		for (const change of [
			(xml: string) => xml.slice(0, 300),
			(xml: string) => xml.replaceAll('"AES"', '"RC2"'),
			(xml: string) => xml.replaceAll('SHA512', 'WHIRLPOOL'),
			(xml: string) => xml.replace('spinCount="10"', 'spinCount="99999999"'),
			(xml: string) => xml.replace('keyEncryptor/password">', 'keyEncryptor/certificate">'),
			(xml: string) => xml.replace(/saltValue="[^"]*"/, 'saltValue="!"'),
		]) expect(code(() => decryptOfficeDocument(header(change), PASSWORD))).toBe('unsupported-encryption');
		expect(code(() => decryptOfficeDocument(withStream(saved, 'EncryptionInfo', (data) => data.slice(0, 5)), PASSWORD))).toBe('unsupported-encryption');
		const standard = encryptOfficeDocument(zip, PASSWORD, { scheme: 'standard' });
		expect(code(() => decryptOfficeDocument(withStream(standard, 'EncryptedPackage', (data) => data.slice(0, 1000)), PASSWORD))).toBe('unsupported-encryption');
		expect(code(() => decryptOfficeDocument(withStream(standard, 'EncryptionInfo', (data) => data.slice(0, 90)), PASSWORD))).toBe('unsupported-encryption');
	});

	it('keeps binary and package schemes apart', () => {
		const refused = (run: () => unknown) => expect(run).toThrow(UnsupportedOle2EditError);
		const zip = decryptOfficeDocument(load('protected.xlsx'), PASSWORD), xls = decryptOfficeDocument(load('protected.xls'), PASSWORD);
		refused(() => encryptOfficeDocument(zip, PASSWORD, { scheme: 'rc4-cryptoapi' }));
		refused(() => encryptOfficeDocument(xls, PASSWORD, { scheme: 'agile' }));
		refused(() => encryptOfficeDocument(load('protected.xlsx'), PASSWORD));
		expect(code(() => encryptOfficeDocument(zip, ''))).toBe('invalid-password');
		expect(code(() => encryptOfficeDocument(zip, PASSWORD, { keyBits: 40 }))).toBe('unsupported-encryption');
		// The binary models do not take the package; the container can still be inspected.
		expect(() => parseXls(load('protected.xlsx'), { password: PASSWORD })).toThrow('Expected xls; detected cfb');
		expect(parseOle2(load('protected.xlsx')).kind).toBe('cfb');
	});
});
