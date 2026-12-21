import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, buildOle2, CfbDocument, editOleDocumentProperties, FMTID_SUMMARY_INFORMATION, parseDoc, parsePpt, parseVsd, parseXls,
	readLegacyOfficeMetadata, readOleDocumentProperties, UnsupportedOle2EditError, writeLegacyOfficeMetadata, type OleDocumentPropertyEdit,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const SUMMARY = '\u0005SummaryInformation', EXTENDED = '\u0005DocumentSummaryInformation';
const FORMATS = [
	['doc', () => parseDoc(load('ole-word-97.doc'))],
	['xls', () => parseXls(load('xls/workbook-features.xls'))],
	['ppt', () => parsePpt(load('ppt/native-text.ppt'))],
	['vsd', () => parseVsd(load('vsd/native-visio16-v11.vsd'))],
	['cfb', () => new CfbDocument(buildCompoundFile([{ path: ['Data'], data: new Uint8Array(5000).fill(3) }], { majorVersion: 4 }))],
] as const;
const created = new Date('2001-02-03T04:05:06.789Z');
const EDITS: OleDocumentPropertyEdit[] = [
	{ builtIn: 'title', value: 'A much longer title than any stored slot has room for' },
	{ builtIn: 'category', value: 'Reports' }, { builtIn: 'created', value: created }, { builtIn: 'editingTime', value: 90_000 },
	{ builtIn: 'pageCount', value: 12 }, { builtIn: 'linksDirty', value: true },
	{ builtIn: 'thumbnail', value: { format: 0xffffffff, data: Uint8Array.of(3, 0, 0, 0, 1, 2) } },
	{ custom: 'Text', value: 'caf\u00e9 \u65e5' }, { custom: 'Whole', value: 5 }, { custom: 'Fraction', value: 0.25 },
	{ custom: 'Large', value: 2 ** 40 }, { custom: 'Yes', value: true }, { custom: 'Date', value: created },
];
const others = (document: CfbDocument | ReturnType<typeof parseDoc>) => document.entries
	.filter((entry) => entry.type === 2 && entry.name !== SUMMARY && entry.name !== EXTENDED)
	.map((entry) => [entry.path!.join('/'), document.getStreamById(entry.id)] as const).sort((a, b) => (a[0] < b[0] ? -1 : 1));

describe.each(FORMATS)('document properties on a %s model', (_, open) => {
	it('creates and changes properties in one revision and keeps every other stream', () => {
		const document = open(), before = others(document as never), handle = document.documentProperties;
		handle.update(EDITS);
		expect([document.revision, document.dirty]).toEqual([1, true]);
		expect(handle).toBe(document.documentProperties);
		expect(others(document as never)).toEqual(before);
		auditCfb(document.serialize());
		const saved = readOleDocumentProperties(document.serialize());
		expect(saved).toEqual({ builtIn: handle.builtIn, custom: handle.custom });
		expect(saved.builtIn).toMatchObject({
			title: 'A much longer title than any stored slot has room for', category: 'Reports', created, editingTime: 90_000, pageCount: 12,
			linksDirty: true, thumbnail: { format: 0xffffffff, data: Uint8Array.of(3, 0, 0, 0, 1, 2) },
		});
		const custom = new Map(saved.custom.map((item) => [item.name, [item.property.type, item.value]]));
		expect([...custom].slice(-6)).toEqual([
			['Text', ['lpstr', 'caf\u00e9 \u65e5']], ['Whole', ['i4', 5]], ['Fraction', ['r8', 0.25]], ['Large', ['r8', 2 ** 40]],
			['Yes', ['bool', true]], ['Date', ['filetime', created]],
		]);
		handle.setCustom('fraction', 3);
		handle.setCustom('Text', undefined);
		handle.setBuiltIn('category', undefined);
		expect(handle.custom.find((item) => item.name === 'Fraction')).toEqual({ name: 'Fraction', value: 3, property: { type: 'r8', value: 3 } });
		expect(handle.custom.some((item) => item.name === 'Text')).toBe(false);
		expect(handle.builtIn.category).toBeUndefined();
	});

	it('leaves the document unchanged when any edit is refused, or nothing changes', () => {
		const document = open(), before = document.serialize();
		for (const bad of [
			{ custom: 'x', value: NaN }, { custom: '', value: 1 }, { custom: 'x', value: new Date(NaN) }, { builtIn: 'title', value: 5 },
			{ builtIn: 'nothing', value: 'x' }, { builtIn: 'pageCount', value: 1.5 }, { builtIn: 'headingPairs', value: [] },
		] as never[]) expect(() => document.documentProperties.update([...EDITS, bad])).toThrow(UnsupportedOle2EditError);
		document.documentProperties.setCustom('absent', undefined);
		document.documentProperties.update([]);
		expect(document.serialize()).toEqual(before);
		expect([document.revision, document.dirty]).toEqual([0, false]);
	});
});

describe('document property storage', () => {
	it('creates missing streams next to the document content', () => {
		const document = new CfbDocument(load('ole-word-97.doc')), had = others(document);
		for (const name of [SUMMARY, EXTENDED]) if (document.findEntry([name])) document.delete([name]);
		expect(readOleDocumentProperties(document.serialize())).toEqual({ builtIn: {}, custom: [] });
		const result = editOleDocumentProperties(document.serialize(), EDITS);
		expect(result.ok).toBe(true);
		const output = parseDoc(result.bytes);
		expect(output.documentProperties.builtIn.title).toBe('A much longer title than any stored slot has room for');
		expect(others(output)).toEqual(had);
		expect(output.findEntry([])!.clsid).toEqual(document.findEntry([])!.clsid);
	});
	it('fills an empty property stream in place', () => {
		const input = buildCompoundFile([{ path: [SUMMARY], data: new Uint8Array() }, { path: ['Data'], data: Uint8Array.of(1) }]);
		const output = writeLegacyOfficeMetadata(input, 'title', 'Filled');
		expect(readLegacyOfficeMetadata(output)).toEqual({ title: 'Filled' });
	});
	it('grows and creates text through writeLegacyOfficeMetadata', () => {
		const input = new Uint8Array(buildOle2(new Map([['Contents', new Uint8Array(5000).fill(1)]])));
		const first = writeLegacyOfficeMetadata(input, 'author', 'Someone'), second = writeLegacyOfficeMetadata(first, 'author', 'Someone else '.repeat(20));
		expect(readLegacyOfficeMetadata(second)).toEqual({ author: 'Someone else '.repeat(20) });
		expect(writeLegacyOfficeMetadata(second, 'author', 'Someone else '.repeat(20))).toBe(second);
		auditCfb(second);
	});
	it('keeps UTF-16 text typed as UTF-16', () => {
		const document = new CfbDocument(buildCompoundFile([{ path: ['Data'], data: Uint8Array.of(1) }]));
		document.documentProperties.editPropertySets('summary', [{ fmtid: FMTID_SUMMARY_INFORMATION, id: 2, value: { type: 'lpwstr', value: 'old' } }]);
		document.documentProperties.setBuiltIn('title', '\u65e5'.repeat(40));
		expect(document.documentProperties.propertySets('summary')!.propertySets[0]).toMatchObject({ codePage: 1252, properties: [{ id: 1 }, { id: 2, value: { type: 'lpwstr' } }] });
	});
	it.each(['EncryptedSummary', 'EncryptedPackage'])('refuses files with a root %s stream', (name) => {
		const input = buildCompoundFile([{ path: [name], data: new Uint8Array(100) }, { path: ['Data'], data: Uint8Array.of(1) }]);
		expect(editOleDocumentProperties(input, EDITS)).toEqual({ ok: false, bytes: input, reason: 'encrypted-document' });
	});
	it('refuses encrypted Word content, malformed streams and irregular containers', () => {
		const word = load('ole-word-97.doc'), encrypted = new CfbDocument(word), fib = encrypted.stream(['WordDocument']).bytes;
		fib[11]! |= 1;
		const nodes = [{ path: ['WordDocument'], data: fib }];
		for (const input of [
			buildCompoundFile(nodes), buildCompoundFile([...nodes, { path: [SUMMARY], data: new Uint8Array(0) }]),
		]) expect(editOleDocumentProperties(input, EDITS)).toEqual({ ok: false, bytes: input, reason: 'container-edit-refused' });
		const malformed = buildCompoundFile([{ path: [SUMMARY], data: new Uint8Array(200).fill(1) }]);
		expect(editOleDocumentProperties(malformed, EDITS)).toEqual({ ok: false, bytes: malformed, reason: 'invalid-property-set' });
		const trailing = new Uint8Array(word.length + 5); trailing.set(word);
		expect(editOleDocumentProperties(trailing, EDITS)).toMatchObject({ ok: false, reason: 'container-edit-refused' });
	});
});
