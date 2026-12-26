import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, editOleDocumentProperties, listCompoundFile, parseDoc, parseOle2, parsePpt, parseXls, readCompoundFileStream, readOfficeEncryption, readOleDocumentProperties,
	repairCompoundFile, replaceCompoundFileStream, resizeCompoundFileStream,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const streams = (bytes: Uint8Array) => new Map(listCompoundFile(bytes).nodes.map(({ path, data }) => [path.join('/'), data]));
const major = (bytes: Uint8Array) => bytes[0x1a];
const trailing = (bytes: Uint8Array) => { const out = new Uint8Array(bytes.length + 5); out.set(bytes); return out; };
const files = (majorVersion: 3 | 4) => buildCompoundFile([
	{ path: ['Small'], data: new Uint8Array(100).fill(1) }, { path: ['Box', 'Large'], data: new Uint8Array(9000).fill(2), stateBits: 7 }, { path: ['Box', 'Other'], data: new Uint8Array(8200).fill(3) },
], { majorVersion });
const sectorSize = (bytes: Uint8Array) => major(bytes) === 4 ? 4096 : 512;
const u32 = (bytes: Uint8Array) => { const view = new DataView(bytes.buffer, bytes.byteOffset); return { get: (at: number) => view.getUint32(at, true), set: (at: number, value: number) => view.setUint32(at, value, true) }; };
/** Offset of a stream's directory entry. */
function slotOf(bytes: Uint8Array, name: string): number {
	const { get } = u32(bytes);
	for (let at = (get(0x30) + 1) * sectorSize(bytes); at < bytes.length; at += 128) if (Buffer.from(bytes.subarray(at, at + name.length * 2)).toString('utf16le') === name) return at;
	throw new Error(name);
}
/** Two streams on the same sectors: the reader gives no warning, but an edit would change both. */
function crossLinked(bytes: Uint8Array): Uint8Array {
	const out = bytes.slice(), { get, set } = u32(out);
	set(slotOf(out, 'Other') + 116, get(slotOf(out, 'Large') + 116));
	return out;
}
/** "Other" starts at a sector that does not exist. */
function unreadable(bytes: Uint8Array): Uint8Array {
	const out = bytes.slice();
	u32(out).set(slotOf(out, 'Other') + 116, 0x00ffffff);
	return out;
}
const directoryCount = (bytes: Uint8Array) => { const out = bytes.slice(); u32(out).set(0x28, 9); return out; };

describe.each([3, 4] as const)('repair before an edit, version %i', (version) => {
	const sound = files(version), path = ['Box', 'Large'], longer = new Uint8Array(12345).fill(9);
	it.each([['trailing bytes', trailing(sound)], ['shared sectors', crossLinked(sound)], ...(version === 4 ? [['a wrong directory count', directoryCount(sound)] as const] : [])] as const)('%s', (_, input) => {
		const before = input.slice();
		expect(resizeCompoundFileStream(input, path, longer)).toMatchObject({ ok: false, bytes: input });
		const result = resizeCompoundFileStream(input, path, longer, { repair: true });
		if (!result.ok) throw new Error(result.reason);
		expect(result.repaired).toMatchObject({ dropped: [] });
		auditCfb(result.bytes);
		expect(major(result.bytes)).toBe(version);
		expect(streams(result.bytes)).toEqual(new Map(streams(input)).set('Box/Large', longer));
		const same = replaceCompoundFileStream(input, ['Small'], new Uint8Array(100).fill(8), { repair: true });
		expect(readCompoundFileStream(same, ['Small'])).toEqual(new Uint8Array(100).fill(8));
		expect(replaceCompoundFileStream(input, ['Small'], new Uint8Array(99), { repair: true })).toBe(input);
		expect(input).toEqual(before);

		expect(() => { parseOle2(input, { expect: 'cfb' }).stream(['Small']).bytes = longer; }).toThrow();
		const document = open(input);
		expect(document.repaired).toEqual({ warnings: listCompoundFile(input).warnings, dropped: [] });
		expect(document.warnings).toEqual([]);
		document.createStream(['New'], longer);
		document.stream(['Small']).bytes = longer;
		document.storage(['Box']).rename('Case');
		const saved = document.serialize();
		auditCfb(saved);
		expect([major(saved), [...streams(saved).keys()].sort()]).toEqual([version, ['Case', 'Case/Large', 'Case/Other', 'New', 'Small']]);
	});
	it('leaves out unreadable streams only when asked', () => {
		const input = unreadable(sound);
		expect(resizeCompoundFileStream(input, path, longer, { repair: true })).toMatchObject({ ok: false, bytes: input });
		expect(resizeCompoundFileStream(input, path, longer, { repair: { dropUnreadable: true } })).toMatchObject({ ok: true, repaired: { dropped: [['Box', 'Other']] } });
		expect(() => open(input)).toThrow();
		const document = parseOle2(input, { expect: 'cfb', repair: { dropUnreadable: true } });
		expect(document.repaired!.dropped).toEqual([['Box', 'Other']]);
	});
	it('does not rebuild a regular container', () => {
		expect(resizeCompoundFileStream(sound, path, longer, { repair: true })).toEqual(resizeCompoundFileStream(sound, path, longer));
		const document = open(sound);
		expect([document.repaired, document.serialize()]).toEqual([undefined, sound]);
		expect(resizeCompoundFileStream(sound, ['Missing'], longer, { repair: true })).toEqual({ ok: false, bytes: sound, reason: 'invalid-or-missing-stream' });
	});
	const open = (input: Uint8Array) => parseOle2(input, { expect: 'cfb', repair: true });
});

describe('repair of Office files', () => {
	it('edits DOC, XLS and PPT files with trailing bytes', () => {
		const doc = parseDoc(trailing(load('ole-word-97.doc')), { repair: true });
		doc.documentProperties.setBuiltIn('title', 'Repaired');
		expect(parseDoc(doc.serialize()).documentProperties.builtIn.title).toBe('Repaired');
		const ppt = parsePpt(trailing(load('sample-deck.ppt')), { repair: true });
		expect(ppt.repaired!.warnings.map(({ code }) => code)).toEqual(['unaligned-length']);
		ppt.documentProperties.setCustom('Checked', true);
		expect(parsePpt(ppt.serialize()).slides.length).toBe(ppt.slides.length);
	});
	it('keeps the protection of a file', () => {
		const original = load('protected/protected.xls'), document = parseXls(trailing(original), { repair: true, password: 'Test-Pass-1' });
		expect(readOfficeEncryption(document.serialize())?.scheme).toBe(readOfficeEncryption(original)?.scheme);
		// A regular protected container is not mistaken for an irregular one.
		expect(parseXls(original, { repair: true, password: 'Test-Pass-1' }).repaired).toBeUndefined();
	});
	it('edits document properties', () => {
		const input = trailing(load('ole-word-97.doc')), edits = [{ builtIn: 'title', value: 'T' }] as const;
		expect(editOleDocumentProperties(input, edits)).toMatchObject({ ok: false, reason: 'container-edit-refused' });
		const result = editOleDocumentProperties(input, edits, { repair: true });
		expect(result).toMatchObject({ ok: true, repaired: { dropped: [] } });
		expect(readOleDocumentProperties(result.bytes).builtIn.title).toBe('T');
	});
	it('keeps version 4 in repairCompoundFile only when asked', () => {
		const input = trailing(files(4));
		expect([major(repairCompoundFile(input).bytes), major(repairCompoundFile(input, { keepVersion: true }).bytes)]).toEqual([3, 4]);
	});
	it('reports a file that is no compound file as before', () => {
		expect(() => parseOle2(new Uint8Array(600), { repair: true })).toThrow('Not a valid OLE2 compound file');
	});
});
