import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, createOlePropertySetStorage, editOleDocumentProperties, editOlePropertySetStorage, FMTID_SUMMARY_INFORMATION, listCompoundFile, listOlePropertySets, olePropertySetName, parseCompoundFile,
	readOleDocumentProperties, readOlePropertySetStorage, type OlePropertyStorageEdit,
} from '../src/index.js';
import { auditCfb } from './helpers/cfb-audit.js';

// Written by the property set functions of Windows; see windows-property-storage.ps1.
const bytes = new Uint8Array(readFileSync(new URL('./fixtures/properties/windows-storage.ole', import.meta.url)));
const FMTID = '01234567-89AB-CDEF-0123-456789ABCDEF', PATH = [olePropertySetName(FMTID)];
const text = (value: string) => new TextEncoder().encode(value);
const read = (input: Uint8Array) => { auditCfb(input); return readOlePropertySetStorage(input, PATH)!; };
const shown = (set: ReturnType<typeof read>) => Object.fromEntries([...set.elements].map(([name, element]) =>
	[name, element instanceof Uint8Array ? new TextDecoder().decode(element) : Object.fromEntries(element.entries.map((node) => [node.path.join('/'), node.data ? new TextDecoder().decode(node.data) : null]))]));
function edited(input: Uint8Array, edits: OlePropertyStorageEdit[]) {
	const result = editOlePropertySetStorage(input, PATH, edits);
	if (!result.ok) throw new Error(result.reason);
	return result.bytes;
}
const property = (set: ReturnType<typeof read>, id: number) => set.propertySets[0]!.properties.find((item) => item.id === id);

describe('property sets that are a storage', () => {
	it('names sets as Windows does', () => {
		expect(PATH).toEqual(['\u0005HlrgsamvJ2112ameF0zsyvwzPh']);
		expect(olePropertySetName(FMTID_SUMMARY_INFORMATION)).toBe('\u0005SummaryInformation');
		expect(olePropertySetName('{56616400-c154-11ce-8553-00aa00a1f95b}')).toBe('\u0005ImageContents');
		expect(() => olePropertySetName('x')).toThrow(TypeError);
		expect(listOlePropertySets(bytes)).toEqual([{ path: PATH, kind: 'storage', fmtids: [FMTID] }]);
	});
	it('reads a set of Windows with the streams and storages of its values', () => {
		const set = read(bytes);
		expect(set).toMatchObject({ path: PATH, version: 1, clsid: '12345678-9ABC-DEF0-0123-456789ABCDEF', unused: [] });
		expect(set.propertySets[0]!.properties.slice(2)).toEqual([
			{ id: 2, value: { type: 'i4', value: 7 } }, { id: 3, value: { type: 'lpwstr', value: 'plain' } },
			{ id: 4, name: 'Drawing', value: { type: 'stream', value: 'prop4' } }, { id: 5, name: 'Parts', value: { type: 'storage', value: 'prop5' } },
			{ id: 6, value: { type: 'streamed-object', value: 'prop6' } }, { id: 7, value: { type: 'stored-object', value: 'prop7' } },
			{ id: 8, value: { type: 'versioned-stream', version: 'F984CA48-CA23-470B-8394-220177907AAD', value: 'prop8' } },
		]);
		expect(shown(set)).toEqual({
			prop4: 'a stream', prop5: { Part: 'a storage', Inner: null, 'Inner/Deep': 'a storage deep' }, prop6: 'a streamed object',
			prop7: { Part: 'a stored object', Inner: null, 'Inner/Deep': 'a stored object deep' }, prop8: 'a versioned stream',
		});
		expect(readOlePropertySetStorage(bytes, ['None'])).toBeUndefined();
		expect(readOlePropertySetStorage(bytes, [])).toBeUndefined();
	});
	it('changes, adds, retypes and deletes values and their elements together', () => {
		const output = edited(bytes, [
			{ fmtid: FMTID, name: 'Drawing', value: { type: 'stream', value: '' }, element: text('changed '.repeat(900)) },
			{ fmtid: FMTID, id: 5 },
			{ fmtid: FMTID, id: 6, value: { type: 'stored-object', value: 'prop6' }, element: { entries: [{ path: ['A', 'B'], data: text('nested') }], clsid: new Uint8Array(16).fill(5), stateBits: 3 } },
			{ fmtid: FMTID, id: 7, value: { type: 'i4', value: 1 } },
			{ fmtid: FMTID, name: 'New', value: { type: 'streamed-object', value: '' }, element: text('added') },
			{ fmtid: FMTID, id: 2, value: { type: 'i4', value: 8 } },
		]);
		const set = read(output);
		expect(shown(set)).toEqual({ prop4: 'changed '.repeat(900), prop6: { A: null, 'A/B': 'nested' }, prop8: 'a versioned stream', prop9: 'added' });
		expect(set.elements.get('prop6')).toMatchObject({ clsid: new Uint8Array(16).fill(5), stateBits: 3 });
		expect(set.unused).toEqual([]);
		expect([property(set, 2)!.value, property(set, 5), property(set, 9)]).toEqual([{ type: 'i4', value: 8 }, undefined, { id: 9, name: 'New', value: { type: 'streamed-object', value: 'prop9' } }]);
		// Only the value of a property changes: its element stays.
		expect(shown(read(edited(output, [{ fmtid: FMTID, id: 4, value: { type: 'streamed-object', value: 'prop4' } }]))).prop4).toBe('changed '.repeat(900));
	});
	it('refuses a reference that would lead nowhere, and changes nothing', () => {
		const before = bytes.slice();
		for (const [edit, reason] of [
			[{ fmtid: FMTID, id: 9, value: { type: 'stream', value: '' } }, 'missing-element'], [{ fmtid: FMTID, id: 4, value: { type: 'storage', value: '' } }, 'missing-element'],
			[{ fmtid: FMTID, id: 4, value: { type: 'stream', value: 'prop5' } }, 'invalid-property-value'], [{ fmtid: FMTID, id: 4, value: { type: 'storage', value: '' }, element: text('x') }, 'invalid-element'],
			[{ fmtid: FMTID, id: 2, value: { type: 'i4', value: 1 }, element: text('x') }, 'invalid-element'], [{ fmtid: FMTID, id: 4, element: text('x') }, 'invalid-element'],
			[{ fmtid: FMTID, id: 5, value: { type: 'storage', value: '' }, element: { entries: [{ path: ['a/b'], data: text('x') }] } }, 'invalid-element'],
			[{ fmtid: FMTID_SUMMARY_INFORMATION, id: 2, value: { type: 'i4', value: 1 } }, 'unsupported-property-set'],
		] as const) expect(editOlePropertySetStorage(bytes, PATH, [edit])).toMatchObject({ ok: false, reason });
		expect(editOlePropertySetStorage(bytes, ['None'], [])).toMatchObject({ ok: false, reason: 'not-a-property-set-storage' });
		expect(bytes).toEqual(before);
	});
	it('creates a set, in any storage or as a whole file', () => {
		const empty = buildCompoundFile([{ path: ['Data'], data: text('kept') }]);
		for (const path of [PATH, []]) {
			const created = createOlePropertySetStorage(empty, path, { fmtid: FMTID, clsid: '12345678-9ABC-DEF0-0123-456789ABCDEF' });
			const result = editOlePropertySetStorage(created.bytes, path, [{ fmtid: FMTID, id: 4, value: { type: 'stream', value: '' }, element: text('content') }]);
			expect([created.ok, result.ok]).toEqual([true, true]);
			auditCfb(result.bytes);
			const set = readOlePropertySetStorage(result.bytes, path)!;
			expect(shown(set)).toEqual({ prop4: 'content' });
			expect(set).toMatchObject({ clsid: '12345678-9ABC-DEF0-0123-456789ABCDEF', unused: path.length ? [] : ['Data'] });
			expect(parseCompoundFile(result.bytes).findEntry(path)!.clsid).toEqual(parseCompoundFile(bytes).findEntry(PATH)!.clsid);
			expect(createOlePropertySetStorage(result.bytes, path, { fmtid: FMTID })).toMatchObject({ ok: false, reason: 'container-edit-refused' });
		}
	});
	it('serves document properties whose set is a storage', () => {
		const path = ['\u0005SummaryInformation'];
		let input = createOlePropertySetStorage(buildCompoundFile([{ path: ['Data'], data: text('kept') }]), path, { fmtid: FMTID_SUMMARY_INFORMATION }).bytes;
		input = editOlePropertySetStorage(input, path, [{ fmtid: FMTID_SUMMARY_INFORMATION, id: 100, value: { type: 'stream', value: '' }, element: text('content') }]).bytes;
		const result = editOleDocumentProperties(input, [{ builtIn: 'title', value: 'In a storage' }]);
		expect(result.ok).toBe(true);
		expect(readOleDocumentProperties(result.bytes).builtIn).toEqual({ title: 'In a storage' });
		expect(readOlePropertySetStorage(result.bytes, path)!.elements.get('prop100')).toEqual(text('content'));
	});
	it('stays within its error results for damaged files', () => {
		let state = 11, read = 0, refused = 0;
		const next = (limit: number) => { state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff; return (state >> 8) % limit; };
		for (let i = 0; i < 500; i++) {
			const damaged = bytes.slice();
			for (let n = 0; n < 1 + next(5); n++) damaged[next(damaged.length)] = next(256);
			try { readOlePropertySetStorage(damaged, PATH, { allowDamaged: true }); } catch (error) { expect((error as Error).name).toBe('Ole2ParseError'); }
			const result = editOlePropertySetStorage(damaged, PATH, [{ fmtid: FMTID, id: 4, value: { type: 'stream', value: '' }, element: text('changed') }], { dropDamaged: true });
			if (!result.ok) { refused++; continue; }
			read++;
			expect(listCompoundFile(result.bytes).nodes.find((node) => node.path[1]?.toLowerCase() === 'prop4')?.data).toEqual(text('changed'));
		}
		expect(read).toBeGreaterThan(100);
		expect(refused).toBeGreaterThan(20);
	});
});
