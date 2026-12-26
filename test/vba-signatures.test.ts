import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	createVbaModule, createVbaProject, createXls, listCompoundFile, parseDoc, parsePpt, parseVsd, parseXls, readVbaProject, signVbaProject, verifyVbaSignature, writeVbaProject,
	VbaError, type VbaSigner,
} from '../src/index.js';
import { DER, der, derId, derIdOf, derItem, derItems, derTime } from '../src/der.js';
import { buildSignedData, checkTimeStamp, readSignedData } from '../src/signed-data.js';
import { readProjectDigest } from '../src/vba-signature-digest.js';
import { ecSignature, testCertificate } from './helpers/test-certificate.js';

const file = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const signer = async (kind: 'rsa' | 'ec' = 'rsa'): Promise<VbaSigner> => {
	const { certificate, key } = await testCertificate(kind);
	return { certificates: [certificate], key };
};
/** The digest in a part, behind its head of 36 bytes. */
const signedDigest = (part: Uint8Array): string => {
	const data = readSignedData(part.subarray(36, 36 + new DataView(part.buffer, part.byteOffset).getUint32(0, true)));
	return Buffer.from(readProjectDigest(data.content.all).digest).toString('hex');
};
const hash = (algorithm: string, ...parts: (string | Buffer)[]): string => {
	const all = createHash(algorithm);
	for (const part of parts) all.update(typeof part === 'string' ? Buffer.from(part, 'latin1') : part);
	return all.digest('hex');
};

describe('signatures of macro projects', () => {
	it('checks a signature that Excel made, with its time stamp', async () => {
		const project = file('vba/signed-project.ole');
		const blob = listCompoundFile(project).nodes.find(({ path }) => path[0] === 'DigSigBlob')!.data!;
		const check = await verifyVbaSignature(project, 'legacy', blob.slice(8));
		expect(check).toMatchObject({
			kind: 'legacy', contentMatches: true, contentDigest: 'MD5', signatureValid: true,
			certificate: { commonName: 'Department of Energy', codeSigning: true, selfIssued: false, notBefore: new Date('2006-10-12T00:00:00Z') },
			timestamp: { valid: true, time: new Date('2007-01-25T14:13:43Z'), certificate: { commonName: 'VeriSign Time Stamping Services Signer' } },
		});
		expect(check.certificate!.subject).toContain('OU=Energy Information Administration');
		expect(check.certificate!.issuer).toContain('VeriSign Class 3 Code Signing 2004 CA');
		expect(check.certificates).toHaveLength(5);

		// Another project does not fit the signature, which is still right by itself.
		const other = await verifyVbaSignature(file('vba/excel-vbaProject.bin'), 'legacy', blob.slice(8));
		expect(other).toMatchObject({ contentMatches: false, signatureValid: true });
		// A changed signature is wrong, a changed digest too.
		for (const from of [200, 2]) {
			const bytes = blob.slice(8);
			const size = new DataView(bytes.buffer, bytes.byteOffset).getUint32(0, true);
			const at = from === 2 ? Buffer.from(bytes).indexOf(Buffer.from('300c06082a864886f70d020505000410', 'hex')) + 20 : 0;
			const stamped = Buffer.from(bytes).indexOf(derIdOf('1.2.840.113549.1.9.6'));
			const place = at || stamped - 60;
			expect(place).toBeLessThan(size);
			bytes[place] = bytes[place]! ^ 1;
			expect((await verifyVbaSignature(project, 'legacy', bytes)).signatureValid).toBe(false);
		}
	});

	it('signs what the specification and signatures of Office say', async () => {
		const code = 'Option Explicit\r\n\r\nSub Go()\r\n  Beep\r\nEnd Sub\r\n';
		const project = createVbaProject({ host: 'word', name: 'Work', references: [], projectId: '{11111111-2222-3333-4444-555555555555}' });
		project.info.constants = 'A = 1';
		project.modules.push(createVbaModule({ kind: 'procedural', name: 'Mod1', code }));
		project.references = [
			{ kind: 'registered', name: 'lib', libid: '*\\G{0}#2.0#0#a.tlb#Lib' },
			{ kind: 'project', name: 'p', libidAbsolute: '*\\CC:\\x.dot', libidRelative: '*\\Cx.dot', majorVersion: 7, minorVersion: 1 },
		] as never;
		const bytes = writeVbaProject(project);
		const read = readVbaProject(bytes);
		const own = await signer();
		const visible = 'Option Explicit' + 'Sub Go()' + '  Beep' + 'End Sub';
		// A reference to a project counts up to the first zero, which is in its size.
		const content = `WorkA = 1{${String.fromCharCode('*\\CC:\\x.dot'.length)}${visible}`;
		expect(signedDigest(await signVbaProject(bytes, 'legacy', own))).toBe(hash('md5', content));
		expect(signedDigest(await signVbaProject(bytes, 'agile', own))).toBe(hash('sha256', content));

		const u16 = (value: number): string => String.fromCharCode(value & 255, value >> 8);
		const u32 = (value: number): string => u16(value & 0xffff) + u16(value >>> 16);
		const wide = (text: string): string => Buffer.from(text, 'utf16le').toString('latin1');
		const whole = (id: number, data: string): string => u16(id) + u32(data.length) + data;
		const { lcid, lcidInvoke, libFlags, versionMajor, versionMinor } = read.info;
		const name = (text: string): string => whole(0x16, text) + whole(0x3e, wide(text));
		const lib = '*\\G{0}#2.0#0#a.tlb#Lib';
		const v3 = [
			u16(1), u32(4), whole(2, u32(lcid)), whole(0x14, u32(lcidInvoke)), u16(3), u32(2), whole(4, 'Work'), u16(5), u32(0), u16(0x40), u32(0), u16(6), u32(0), u16(0x3d), u32(0), u16(7), u32(4),
			whole(8, u32(libFlags)), u16(9), u32(4), u32(versionMajor), u16(versionMinor), whole(0x0c, 'A = 1'), whole(0x3c, wide('A = 1')),
			name('lib'), u16(0x0d), u32(lib.length), wide(lib), u32(0), u16(0),
			name('p'), u16(0x0e), u32(11), '*\\CC:\\x.dot', u32(8), '*\\Cx.dot', u32(7), u16(1),
			u16(0x0f), u32(2), u16(0x13), u32(2),
			// The module of the document has two attributes that are not like those of a sheet.
			'Attribute VB_Base = "1Normal.ThisDocument"\n', 'Attribute VB_TemplateDerived = True\n', wide('ThisDocument'), '\n',
			u16(0x21), u32(0), 'Option Explicit\n\nSub Go()\n  Beep\nEnd Sub\n', wide('Mod1'), '\n', u16(0x10), u32(0),
			'ModuleMod1', 'NameWork', 'HelpContextID0', 'VersionCompatible32393222000',
			'Host Extender Info', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
		].join('');
		expect(signedDigest(await signVbaProject(bytes, 'v3', own))).toBe(hash('sha256', v3));
	});

	it('signs the forms of a project in the two newer forms', async () => {
		const project = readVbaProject(file('vba/excel-vbaProject.bin'));
		const before = writeVbaProject(project);
		const form = project.preserved.find(({ path }) => path[0] === 'UserForm1' && path[1] === 'f')!;
		form.data = form.data!.slice();
		form.data[form.data.length - 1]! ^= 1;
		const after = writeVbaProject(project);
		const own = await signer();
		for (const kind of ['legacy', 'agile', 'v3'] as const) {
			const part = await signVbaProject(before, kind, own);
			expect((await verifyVbaSignature(before, kind, part)).contentMatches).toBe(true);
			expect((await verifyVbaSignature(after, kind, part)).contentMatches).toBe(kind === 'legacy');
		}
	});

	it.each([['Word', parseDoc, 'vba/model-word.doc'], ['Excel', parseXls, 'vba/excel-modules.xls'], ['PowerPoint', parsePpt, 'vba/model-slides.ppt']] as const)('signs and checks a document of %s', async (_, parse, name) => {
		const document = parse(file(name));
		expect(await document.vba.verifySignatures()).toEqual([]);
		await document.vba.sign(await signer());
		const next = parse(document.serialize());
		expect(next.vba.signatures.map(({ kind }) => kind).sort()).toEqual(['agile', 'legacy', 'v3']);
		const checks = await next.vba.verifySignatures();
		expect(checks).toHaveLength(3);
		for (const check of checks) expect(check).toMatchObject({ contentMatches: true, signatureValid: true, certificate: { commonName: 'ole2 test, not trusted', selfIssued: true } });

		// Signing again takes the place of what was there.
		await next.vba.sign(await signer('ec'), ['v3']);
		expect((await next.vba.verifySignatures()).map(({ kind, signatureValid }) => [kind, signatureValid])).toEqual([['v3', true]]);
		await next.vba.sign(await signer());
		// Every form goes with a change of the project, also those that Office writes since 2010.
		next.vba.addModule({ name: 'Later' });
		expect(next.vba.signatures).toEqual([]);
		expect(parse(next.serialize()).vba.signatures).toEqual([]);
	});

	it('keeps signatures when something else of the document changes', async () => {
		const document = parseXls(file('vba/excel-modules.xls'));
		await document.vba.sign(await signer());
		document.sheets[0]!.setCell(5, 5, 'text');
		expect((await parseXls(document.serialize()).vba.verifySignatures()).every(({ contentMatches }) => contentMatches)).toBe(true);
	});

	it('refuses to sign where it cannot', async () => {
		const own = await signer();
		await expect(parseVsd(file('vba/model-drawing.vsd')).vba.sign(own)).rejects.toThrow('vba-signature-place-unknown');
		await expect(parseXls(createXls().serialize()).vba.sign(own)).rejects.toThrow('vba-project-missing');
		const project = file('vba/excel-vbaProject.bin');
		const other = await testCertificate();
		const { certificates, key } = own;
		for (const bad of [{ certificates: [], key }, { certificates }, { certificates, key: other.key }, { certificates, key, hash: 'SHA-512' }, { certificates: [Uint8Array.of(1, 2)], key }]) {
			await expect(signVbaProject(project, 'v3', bad as VbaSigner)).rejects.toBeInstanceOf(VbaError);
		}
	});

	it('takes signatures from a function, for keys that do not leave their place', async () => {
		const project = file('vba/word-vbaProject.bin');
		for (const kind of ['rsa', 'ec'] as const) {
			const { certificate, key } = await testCertificate(kind);
			const asked: string[] = [];
			const part = await signVbaProject(project, 'agile', {
				certificates: [certificate],
				sign: async (data, digest) => {
					asked.push(digest);
					const made = new Uint8Array(await crypto.subtle.sign({ name: key.algorithm.name, hash: digest }, key, new Uint8Array(data)));
					return kind === 'ec' ? ecSignature(made) : made;
				},
			});
			expect(asked).toEqual(['SHA-256']);
			expect(await verifyVbaSignature(project, 'agile', part)).toMatchObject({ contentMatches: true, signatureValid: true });
		}
	});

	it('stores and checks both kinds of time stamps', async () => {
		const project = file('vba/word-vbaProject.bin');
		const { certificate, key } = await testCertificate('rsa', 'Stamps', '1.3.6.1.5.5.7.3.8');
		const text = (value: string): Uint8Array => new TextEncoder().encode(value);
		const sign = async (data: Uint8Array): Promise<Uint8Array> => new Uint8Array(await crypto.subtle.sign('RSASSA-PKCS1-v1_5', key, new Uint8Array(data)));
		const answers = {
			countersignature: (signature: Uint8Array) => buildSignedData({
				contentType: '1.2.840.113549.1.7.1', content: der(DER.octets, signature), digest: 'SHA-256', certificates: [certificate], keyKind: 'rsa', sign,
				attributes: [['1.2.840.113549.1.9.5', der(DER.utcTime, text('260102030405Z'))]],
			}),
			token: (signature: Uint8Array) => buildSignedData({
				contentType: '1.2.840.113549.1.9.16.1.4', digest: 'SHA-256', certificates: [certificate], keyKind: 'rsa', sign,
				content: der(DER.octets, der(DER.sequence, der(DER.integer, Uint8Array.of(1)), derIdOf('1.2.3'),
					der(DER.sequence, der(DER.sequence, derIdOf('2.16.840.1.101.3.4.2.1')), der(DER.octets, new Uint8Array(createHash('sha256').update(signature).digest()))),
					der(DER.integer, Uint8Array.of(9)), der(DER.time, text('20260102030405Z')))),
			}),
		};
		for (const timestamp of Object.values(answers)) {
			const own = await signer();
			const part = await signVbaProject(project, 'v3', { ...own, timestamp });
			const check = await verifyVbaSignature(project, 'v3', part);
			expect(check).toMatchObject({ contentMatches: true, signatureValid: true, timestamp: { valid: true, time: new Date('2026-01-02T03:04:05Z'), certificate: { commonName: 'Stamps' } } });
			// A stamp for something else is not one for this signature.
			const wrong = await signVbaProject(project, 'v3', { ...own, timestamp: () => timestamp(Uint8Array.of(1, 2, 3)) });
			expect((await verifyVbaSignature(project, 'v3', wrong)).timestamp?.valid).toBe(false);
		}
		const plain = await signVbaProject(project, 'v3', await signer());
		expect(await checkTimeStamp(readSignedData(plain.subarray(36)))).toBeUndefined();
	});

	it('refuses damaged signatures with a clear error', async () => {
		const project = file('vba/word-vbaProject.bin');
		const part = await signVbaProject(project, 'v3', await signer());
		let seed = 3;
		const random = (limit: number): number => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) % limit;
		for (let round = 0; round < 150; round++) {
			const bytes = round % 4 ? part.slice() : part.slice(0, random(part.length));
			for (let i = 0; i < 1 + (round % 3); i++) bytes[random(bytes.length)] = random(256);
			try {
				await verifyVbaSignature(project, 'v3', bytes);
			} catch (error) {
				expect(error).toBeInstanceOf(VbaError);
			}
		}
	});
});

describe('values in DER', () => {
	it('reads what it writes and refuses other forms', () => {
		for (const id of ['1.2.840.113549.1.7.2', '2.5.4.3', '2.16.840.1.101.3.4.2.1', '0.9.2342.19200300.100.1.25']) expect(derId(derItem(derIdOf(id)).body)).toBe(id);
		expect(derItems(der(DER.octets, new Uint8Array(300)))[0]!.body).toHaveLength(300);
		expect(() => derItems(Uint8Array.of(0x30, 0x80, 0, 0))).toThrow();
		expect(() => derItems(Uint8Array.of(0x30, 5, 0))).toThrow();
		const time = (tag: number, value: string) => derTime(derItem(der(tag, new TextEncoder().encode(value))));
		expect(time(DER.utcTime, '491231235959Z')).toEqual(new Date('2049-12-31T23:59:59Z'));
		expect(time(DER.utcTime, '500101000000Z')).toEqual(new Date('1950-01-01T00:00:00Z'));
		expect(time(DER.time, '20260102030405.5Z')).toEqual(new Date('2026-01-02T03:04:05Z'));
		expect(time(DER.time, 'soon')).toBeUndefined();
	});
});
