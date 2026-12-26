import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, CfbDocument, decryptOfficeDocument, encryptOfficeDocument, listCompoundFile, Ole2PasswordError, parseDoc,
	parseOle2, parsePpt, parseVsd, parseXls, readOfficeEncryption, UnsupportedOle2EditError, type CompoundFileNode, type OfficeEncryptionOptions,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

const PASSWORD = 'Test-Pass-1';
const load = (path: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));
const thrown = (run: () => unknown): unknown => {
	try { run(); } catch (error) { return error; }
	return undefined;
};
const code = (run: () => unknown) => {
	const error = thrown(run);
	expect(error).toBeInstanceOf(Ole2PasswordError);
	return (error as Ole2PasswordError).code;
};
const reason = (run: () => unknown) => {
	const error = thrown(run);
	expect(error).toBeInstanceOf(UnsupportedOle2EditError);
	return (error as UnsupportedOle2EditError).reason;
};
const streamsOf = (bytes: Uint8Array) => new Map(listCompoundFile(bytes).nodes.map((node) => [node.path.join('/'), node.data && Buffer.from(node.data).toString('base64')]));
const contains = (bytes: Uint8Array, text: string) => (['latin1', 'utf16le'] as const).some((encoding) => Buffer.from(bytes).includes(Buffer.from(text, encoding)));
const withNodes = (bytes: Uint8Array, change: (nodes: CompoundFileNode[]) => void) => {
	const { nodes, options } = listCompoundFile(bytes);
	change(nodes);
	return buildCompoundFile(nodes, options);
};

describe('files protected by Office 16', () => {
	const files = [['xls', parseXls], ['doc', parseDoc], ['ppt', parsePpt]] as const;
	it.each(files)('distinguishes a missing from a wrong password in a protected %s', (kind, parse) => {
		const input = load(`protected/protected.${kind}`);
		expect(readOfficeEncryption(input)).toEqual({ format: kind, scheme: 'rc4-cryptoapi', keyBits: 128, encryptsProperties: false });
		expect(code(() => parse(input))).toBe('password-required');
		expect(code(() => parse(input, { password: 'test-pass-1' }))).toBe('wrong-password');
		expect(code(() => parseOle2(input, { password: '' }))).toBe('wrong-password');
		const inspected = parseOle2(input) as CfbDocument;
		expect(inspected.kind).toBe('cfb');
		expect(inspected.diagnostics).toMatchObject([{ code: 'unsupported-model', passwordRequired: true }]);
		expect(parseOle2(input, { expect: 'cfb', password: PASSWORD }).serialize()).toEqual(input);
	});
	it.each(files)('returns an unedited %s as it was, and re-encrypts it with a new salt after an edit', (kind, parse) => {
		const input = load(`protected/protected.${kind}`), document = parse(input, { password: PASSWORD });
		expect(document.encryption?.scheme).toBe('rc4-cryptoapi');
		expect(document.serialize()).toEqual(input);
		document.documentProperties.setBuiltIn('title', 'New title');
		const first = document.serialize(), second = document.serialize();
		expect(readOfficeEncryption(first)).toEqual(document.encryption);
		expect(first).not.toEqual(second);
		auditCfb(first);
		expect(code(() => parse(first))).toBe('password-required');
		expect(streamsOf(decryptOfficeDocument(first, PASSWORD))).toEqual(streamsOf(decryptOfficeDocument(second, PASSWORD)));
		expect(parse(first, { password: PASSWORD }).documentProperties.builtIn.title).toBe('New title');
	});
	it.each(files)('changes or removes the password of a %s only when asked', (kind, parse) => {
		const document = parse(load(`protected/protected.${kind}`), { password: PASSWORD });
		const other = document.serialize({ password: 'Other' });
		expect(code(() => parse(other, { password: PASSWORD }))).toBe('wrong-password');
		expect(parse(other, { password: 'Other' }).encryption).toEqual(document.encryption);
		const plain = document.serialize({ password: null });
		expect(readOfficeEncryption(plain)).toBeUndefined();
		expect(parse(plain).encryption).toBeUndefined();
		expect(parse(plain, { password: 'unused' }).serialize()).toEqual(plain);
		expect(document.dirty).toBe(false);
		expect(code(() => document.serialize({ password: '' }))).toBe('invalid-password');
	});
	it('does not write to the caller\'s Buffer', () => {
		const input = Buffer.from(load('protected/protected.doc')), before = Buffer.from(new Uint8Array(input));
		decryptOfficeDocument(input, PASSWORD);
		const document = parseDoc(input, { password: PASSWORD });
		document.paragraphs[2]!.text = 'Changed';
		document.serialize();
		expect(input.equals(before)).toBe(true);
	});

	it('reads and edits a protected workbook with a pivot table and embedded objects', () => {
		const input = load('protected/protected.xls'), document = parseXls(input, { password: PASSWORD });
		expect(document.sheets.map((sheet) => sheet.name)).toEqual(['Data', 'Long']);
		expect(document.sheets[1]!.cell(119, 0).value).toBe('Row 120 of a sheet that spans several cipher blocks');
		expect(document.workbook.sheets[0]!.comments.map((item) => item.text)).toEqual(['Protected comment']);
		const names = document.entries.map((entry) => entry.path!.join('/'));
		expect(names).toContain('Ctls');
		expect(names).not.toContain('encryption');
		const embedded = names.find((name) => /^MBD[^/]+\/Workbook$/.test(name))!;
		// The embedded workbook decodes, and the pivot cache has its first plain record.
		expect(Buffer.from(document.getStreamByPath(embedded.split('/'))!.subarray(0, 4)).toString('hex')).toBe('09081000');
		expect(Buffer.from(document.getStreamByPath(['_SX_DB_CUR', '0001'])!.subarray(4, 10)).toString('hex')).toBe('030000000100');

		document.sheets[0]!.setCell(30, 0, 'Secret addition');
		document.sheets[1]!.cell(0, 0).value = 'Secret replacement';
		document.documentProperties.setCustom('Stage', 'final');
		document.sheets[0]!.setCell(31, 0, 42);
		const saved = document.serialize();
		expect(contains(saved, 'Secret')).toBe(false);
		const root = listCompoundFile(saved).nodes.filter((node) => node.path.length === 1).map((node) => node.path[0]!);
		// Excel itself leaves a readable copy of the embedded workbook beside the encrypted one.
		expect(root.some((name) => /^(?:MBD|Ctls)/.test(name))).toBe(false);
		expect(root).toContain('encryption');
		const reopened = parseXls(saved, { password: PASSWORD });
		expect([30, 31].map((row) => reopened.sheets[0]!.cell(row, 0).value)).toEqual(['Secret addition', 42]);
		expect(reopened.sheets[1]!.cell(0, 0).value).toBe('Secret replacement');
		expect(reopened.documentProperties.custom.map((item) => [item.name, item.value])).toEqual([['Stage', 'final']]);
		expect(streamsOf(reopened.serialize({ password: null }))).toEqual(streamsOf(document.serialize({ password: null })));
	});
	it('reads and edits a protected document with pictures', () => {
		const document = parseDoc(load('protected/protected.doc'), { password: PASSWORD });
		const source = parseDoc(load('doc/objects.doc'));
		// Word updated the DATE field while saving.
		const texts = (doc: typeof source) => doc.paragraphs.map((item) => item.text.replace(/\d{4}-\d\d-\d\d/, ''));
		expect(texts(document)).toEqual(texts(source));
		document.paragraphs[0]!.insertBefore('Secret first paragraph');
		document.documentProperties.setBuiltIn('subject', 'Kept');
		document.paragraphs[0]!.setCharacterFormat({ sizePt: 20 });
		const saved = document.serialize();
		expect(contains(saved, 'Secret')).toBe(false);
		const reopened = parseDoc(saved, { password: PASSWORD });
		expect(reopened.paragraphs[0]!.text).toBe('Secret first paragraph');
		expect(reopened.paragraphs[0]!.runs[0]!.directFontSizePoints).toBe(20);
		expect(reopened.documentProperties.builtIn.subject).toBe('Kept');
	});
	it('reads and edits a protected presentation with a picture', () => {
		const document = parsePpt(load('protected/protected.ppt'), { password: PASSWORD }), source = parsePpt(load('ppt/editing.ppt'));
		expect(document.slides.map((slide) => slide.texts.map((text) => text.text))).toEqual(source.slides.map((slide) => slide.texts.map((text) => text.text)));
		expect(document.pictures[0]!.image).toEqual(source.pictures[0]!.image);
		document.slides[0]!.texts[0]!.text = 'Secret title that is longer than before';
		document.documentProperties.setBuiltIn('title', 'Kept');
		document.addSlide();
		const saved = document.serialize();
		expect(contains(saved, 'Secret')).toBe(false);
		const reopened = parsePpt(saved, { password: PASSWORD });
		expect(reopened.slides).toHaveLength(source.slides.length + 1);
		expect(reopened.slides[0]!.texts[0]!.text).toBe('Secret title that is longer than before');
		expect(reopened.pictures[0]!.image).toEqual(source.pictures[0]!.image);
		expect(reopened.documentProperties.builtIn.title).toBe('Kept');
	});
});

describe('protecting files', () => {
	const schemes: Array<[string, OfficeEncryptionOptions]> = [
		['xor', { scheme: 'xor' }], ['rc4', { scheme: 'rc4' }], ['40-bit rc4-cryptoapi', { keyBits: 40 }],
		['rc4-cryptoapi with properties', { encryptProperties: true }],
	];
	it.each(schemes)('round-trips a workbook and a document with %s', (_name, options) => {
		const book = load('xls/workbook-features.xls'), protectedBook = encryptOfficeDocument(book, PASSWORD, options);
		expect(streamsOf(decryptOfficeDocument(protectedBook, PASSWORD))).toEqual(streamsOf(book));
		expect(parseXls(protectedBook, { password: PASSWORD }).workbook).toEqual(parseXls(book).workbook);
		const text = load('doc/rich-runs.doc'), protectedText = encryptOfficeDocument(text, PASSWORD, options);
		const document = parseDoc(protectedText, { password: PASSWORD }), original = parseDoc(text);
		expect(document.paragraphs.map((item) => item.runs.map((run) => [run.text, run.directBold, run.directItalic]))).toEqual(original.paragraphs.map((item) => item.runs.map((run) => [run.text, run.directBold, run.directItalic])));
		// A later save keeps the scheme.
		document.paragraphs[0]!.text = 'Changed';
		expect(readOfficeEncryption(document.serialize())).toEqual(readOfficeEncryption(protectedText));
		for (const bytes of [protectedBook, protectedText]) auditCfb(bytes);
	});
	it('hides the properties behind an empty placeholder when asked', () => {
		for (const [path, name] of [['xls/workbook-features.xls', 'encryption'], ['ppt/editing.ppt', 'EncryptedSummary']] as const) {
			const plain = parseOle2(load(path));
			plain.documentProperties.setBuiltIn('title', 'Secret title');
			const saved = encryptOfficeDocument(plain.serialize(), PASSWORD, { encryptProperties: true });
			expect(contains(saved, 'Secret')).toBe(false);
			const names = listCompoundFile(saved).nodes.map((node) => node.path[0]);
			expect(names).toContain(name);
			expect(names).toContain('\x05DocumentSummaryInformation');
			expect(names).not.toContain('\x05SummaryInformation');
			const reopened = parseOle2(saved, { password: PASSWORD });
			expect(reopened.documentProperties.builtIn.title).toBe('Secret title');
			reopened.documentProperties.setBuiltIn('title', 'Secret again');
			expect(contains(reopened.serialize(), 'Secret')).toBe(false);
		}
	});
	it('protects an unprotected document through serialize, with a choice of scheme', () => {
		const document = parseXls(load('xls/workbook-features.xls'));
		expect(readOfficeEncryption(document.serialize({ password: 'New' }))).toMatchObject({ scheme: 'rc4-cryptoapi', keyBits: 128 });
		expect(readOfficeEncryption(document.serialize({ password: 'New', scheme: 'rc4' }))).toMatchObject({ scheme: 'rc4', keyBits: 40 });
		expect(reason(() => document.serialize({ scheme: 'rc4' }))).toBe('encryption-scheme-needs-a-password');
		const old = parseXls(document.serialize({ password: 'New', scheme: 'xor' }), { password: 'New' });
		expect(readOfficeEncryption(old.serialize({ scheme: 'rc4-cryptoapi' }))).toMatchObject({ scheme: 'rc4-cryptoapi', keyBits: 128 });
		expect(parseXls(old.serialize({ scheme: 'rc4-cryptoapi' }), { password: 'New' }).workbook).toEqual(document.workbook);
	});
	it('opens workbooks under Excel\'s default password without one, and keeps it', () => {
		const input = encryptOfficeDocument(load('xls/workbook-features.xls'), 'VelvetSweatshop');
		for (const options of [{}, { password: 'ignored' }]) {
			const document = parseXls(input, options);
			document.sheets[0]!.setCell(40, 3, 'Added');
			expect(parseXls(document.serialize()).sheets[0]!.cell(40, 3).value).toBe('Added');
			expect(document.encryption).toBeDefined();
		}
		expect(code(() => parseDoc(encryptOfficeDocument(load('doc/rich-runs.doc'), 'VelvetSweatshop')))).toBe('password-required');
	});
	it('protects Excel 95 workbooks with XOR obfuscation only', () => {
		const book = load('xls/workbook-biff5.xls'), saved = encryptOfficeDocument(book, PASSWORD);
		expect(readOfficeEncryption(saved)).toMatchObject({ scheme: 'xor' });
		expect(streamsOf(decryptOfficeDocument(saved, PASSWORD))).toEqual(streamsOf(book));
		expect(reason(() => encryptOfficeDocument(book, PASSWORD, { scheme: 'rc4' }))).toBe('excel-95-supports-xor-obfuscation-only');
	});
	it.each(['rc4', 'xor'] as const)('leaves the embedded objects of a document in place under %s, as the format requires', (scheme) => {
		const plain = load('doc/objects.doc'), saved = encryptOfficeDocument(plain, PASSWORD, { scheme }), before = streamsOf(plain), after = streamsOf(saved);
		const pool = [...before.keys()].filter((path) => path.startsWith('ObjectPool/'));
		expect(pool.length).toBeGreaterThan(3);
		for (const path of pool) expect(after.get(path)).toBe(before.get(path));
		const document = parseDoc(saved, { password: PASSWORD });
		expect(document.objects.map((item) => item.progId)).toEqual(parseDoc(plain).objects.map((item) => item.progId));
		document.documentProperties.setBuiltIn('title', 'Changed');
		expect(readOfficeEncryption(document.serialize())).toMatchObject({ scheme });
	});
	it('changes an XOR-obfuscated workbook to RC4 CryptoAPI when it gets a drawing, as Excel does', () => {
		const book = parseXls(encryptOfficeDocument(load('xls/workbook-cell-types.xls'), PASSWORD, { scheme: 'xor' }), { password: PASSWORD });
		book.sheets[0]!.setCell(40, 3, 'Added');
		expect(readOfficeEncryption(book.serialize())).toMatchObject({ scheme: 'xor' });
		book.sheets[0]!.setComment(2, 2, { text: 'A note' });
		const saved = book.serialize();
		expect(readOfficeEncryption(saved)).toEqual({ format: 'xls', scheme: 'rc4-cryptoapi', keyBits: 128, encryptsProperties: false });
		expect(parseXls(saved, { password: PASSWORD }).sheets[0]!.comments).toHaveLength(1);
		expect(reason(() => book.serialize({ scheme: 'xor' }))).toContain('xor-obfuscated-drawings');
	});
	it('refuses what could not be opened', () => {
		expect(reason(() => encryptOfficeDocument(load('xls/workbook-styles.xls'), PASSWORD, { scheme: 'xor' }))).toContain('xor-obfuscated-drawings');
		expect(reason(() => encryptOfficeDocument(load('ppt/editing.ppt'), PASSWORD, { scheme: 'rc4' }))).toBe('presentations-support-rc4-cryptoapi-only');
		expect(reason(() => encryptOfficeDocument(load('protected/protected.xls'), PASSWORD))).toBe('already-encrypted');
		expect(reason(() => parseVsd(load('vsd/native-visio16-v11.vsd')).serialize({ password: PASSWORD }))).toBe('password-protection-not-supported');
		const gap = withNodes(load('ppt/editing.ppt'), (nodes) => {
			const pictures = nodes.find((node) => node.path[0] === 'Pictures')!, end = pictures.data!.length;
			const data = new Uint8Array(end + 600);
			data.set(pictures.data!);
			data[end + 599] = 1;
			pictures.data = data;
		});
		expect(reason(() => encryptOfficeDocument(gap, PASSWORD))).toBe('pictures-stream-has-gaps');
	});
});

describe('the password guide', () => {
	// The code blocks of docs/password-protection.md, run as written.
	const guide = readFileSync(new URL('../docs/password-protection.md', import.meta.url), 'utf8');
	const blocks = [...guide.matchAll(/```ts\r?\n([\s\S]*?)```/g)].map((match) => match[1]!.replace(/^import .*$/m, ''));
	it('asks for a password', () => {
		const run = new Function('parseXls', 'Ole2PasswordError', 'bytes', 'password', 'askForPassword', 'askAgain', `${blocks[0]}; return workbook;`);
		const asked: string[] = [], bytes = load('protected/protected.xls');
		const open = (password?: string) => run(parseXls, Ole2PasswordError, bytes, password, () => asked.push('ask'), () => asked.push('again'));
		expect([open(), open('no'), open(PASSWORD)?.kind]).toEqual([undefined, undefined, 'xls']);
		expect(asked).toEqual(['ask', 'again']);
	});
	it('saves', () => {
		new Function('parseOle2', 'bytes', 'password', blocks[1]!)(parseOle2, load('protected/protected.doc'), PASSWORD);
	});
	it('opens and saves a package', () => {
		const saved = new Function('decryptOfficeDocument', 'encryptOfficeDocument', 'readOfficeEncryption', 'bytes', 'password', `${blocks[2]}; return saved;`)(decryptOfficeDocument, encryptOfficeDocument, readOfficeEncryption, load('protected/protected.docx'), PASSWORD);
		expect(decryptOfficeDocument(saved, PASSWORD)).toEqual(decryptOfficeDocument(load('protected/protected.docx'), PASSWORD));
		// The last two are for other keys; `office-key-protection.test.ts` runs them.
		expect(blocks).toHaveLength(5);
	});
});

describe('malformed protected files', () => {
	it('reports unreadable headers without a model', () => {
		const book = withNodes(load('protected/protected.xls'), (nodes) => {
			const data = nodes.find((node) => node.path[0] === 'Workbook')!.data!;
			// FILEPASS follows the 20-byte BOF record; give it an unknown type.
			data[24] = 9;
		});
		expect(code(() => parseXls(book, { password: PASSWORD }))).toBe('unsupported-encryption');
		const text = withNodes(load('protected/protected.doc'), (nodes) => {
			new DataView(nodes.find((node) => node.path[0] === 'WordDocument')!.data!.buffer).setUint32(0x0e, 0xffffffff, true);
		});
		expect(code(() => parseDoc(text, { password: PASSWORD }))).toBe('unsupported-encryption');
		const deck = withNodes(load('protected/protected.ppt'), (nodes) => {
			new DataView(nodes.find((node) => node.path[0] === 'Current User')!.data!.buffer).setUint32(16, 4, true);
		});
		expect(code(() => parsePpt(deck, { password: PASSWORD }))).toBe('unsupported-encryption');
	});
	it('never fails with anything but a typed error or a model on damaged input', () => {
		for (const [name, stream] of [['protected.xls', 'encryption'], ['protected.xls', 'Workbook'], ['protected.doc', '1Table'], ['protected.ppt', 'PowerPoint Document'], ['protected.ppt', 'Pictures']] as const) {
			for (const seed of [3, 41, 977]) {
				const bytes = withNodes(load(`protected/${name}`), (nodes) => {
					const data = nodes.find((node) => node.path[0] === stream)!.data!;
					for (let at = seed; at < data.length; at += 1511) data[at]! ^= 0x5a;
				});
				const error = thrown(() => parseOle2(bytes, { password: PASSWORD }));
				if (error !== undefined) expect(error).toBeInstanceOf(Ole2PasswordError);
			}
		}
	});
});
