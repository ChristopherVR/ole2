import { describe, expect, it } from 'vitest';
import { createOlePropertySetStream, editOlePropertySets, readOlePropertySets } from '../src/ole-property-sets.js';
import {
	FMTID_DOCUMENT_SUMMARY_INFORMATION as DOCUMENT,
	FMTID_SUMMARY_INFORMATION as SUMMARY,
	FMTID_USER_DEFINED_PROPERTIES as USER,
	type OlePropertyEdit,
	type OlePropertyValue,
} from '../src/ole-property-types.js';
import { excelDocumentSummary } from './fixtures/ole-property-streams.js';

const set = (bytes: Uint8Array, fmtid: string) => readOlePropertySets(bytes)!.propertySets.find((item) => item.fmtid === fmtid)!;
const values = (bytes: Uint8Array, fmtid: string) => new Map(set(bytes, fmtid).properties.map((item) => [item.name ?? item.id, item.value]));
function edited(bytes: Uint8Array, ...edits: OlePropertyEdit[]): Uint8Array {
	const before = bytes.slice(), result = editOlePropertySets(bytes, edits);
	expect(bytes).toEqual(before);
	if (!result.ok) throw new Error(result.reason);
	return result.bytes;
}
function refused(bytes: Uint8Array, reason: string, ...edits: OlePropertyEdit[]): void {
	const before = bytes.slice(), result = editOlePropertySets(bytes, edits);
	expect(result).toMatchObject({ ok: false, reason });
	expect(result.bytes).toBe(bytes);
	expect(bytes).toEqual(before);
}
/** Every slot offset must be aligned, inside its set and in rising order ([MS-OLEPS] 2.19-2.20). */
function checkOffsets(bytes: Uint8Array, first = 0): void {
	const view = new DataView(bytes.buffer, bytes.byteOffset);
	for (let i = first; i < view.getUint32(24, true); i++) {
		const start = view.getUint32(28 + i * 20 + 16, true), size = view.getUint32(start, true), count = view.getUint32(start + 4, true);
		expect(start % 4 + size % 4).toBe(0);
		let last = 8 + count * 8 - 4;
		for (let p = 0; p < count; p++) {
			const offset = view.getUint32(start + 12 + p * 8, true);
			expect(offset % 4).toBe(0);
			expect(offset).toBeGreaterThan(last);
			last = offset;
		}
		expect(last).toBeLessThan(size);
	}
}

describe('property sets written by Excel', () => {
	it('reads every type, including unpadded vectors at unaligned offsets', () => {
		const stream = readOlePropertySets(excelDocumentSummary())!;
		expect(stream).toMatchObject({ version: 0, systemIdentifier: 0x0002000a, clsid: '00000000-0000-0000-0000-000000000000' });
		expect(stream.propertySets.map((item) => [item.fmtid, item.codePage])).toEqual([[DOCUMENT, 1252], [USER, 1252]]);
		const main = values(excelDocumentSummary(), DOCUMENT);
		expect(main.get(15)).toEqual({ type: 'lpstr', value: 'Acme' });
		expect(main.get(11)).toEqual({ type: 'bool', value: false });
		expect(main.get(13)).toEqual({ type: 'vector', elementType: 'lpstr', value: [{ type: 'lpstr', value: 'Sheet1' }] });
		expect(main.get(12)).toEqual({ type: 'vector', elementType: 'variant', value: [{ type: 'lpstr', value: 'Worksheets' }, { type: 'i4', value: 1 }] });
		expect([...values(excelDocumentSummary(), USER)].slice(1)).toEqual([
			['Num', { type: 'i4', value: 42 }], ['Str', { type: 'lpstr', value: 'hello' }], ['Flag', { type: 'bool', value: true }],
			['Float', { type: 'r8', value: 2.5 }], ['When', { type: 'filetime', value: 0x01da9f305427ec00n }],
		]);
	});

	it('changes only the edited slot when the value fits', () => {
		const input = excelDocumentSummary(), output = edited(input, { fmtid: DOCUMENT, id: 15, value: { type: 'lpstr', value: 'Abc' } });
		const at = 0x44 + 0x58 + 4;
		expect(output.length).toBe(4096);
		expect(output.subarray(0, at)).toEqual(input.subarray(0, at));
		expect(output.subarray(at + 12)).toEqual(input.subarray(at + 12));
		expect(values(output, DOCUMENT).get(15)).toEqual({ type: 'lpstr', value: 'Abc' });
	});

	it('grows, adds, retypes and deletes in both sections while other values stay equal', () => {
		const input = excelDocumentSummary(), long = 'n'.repeat(300);
		const output = edited(input,
			{ fmtid: DOCUMENT, id: 15, value: { type: 'lpstr', value: long } },
			{ fmtid: DOCUMENT, id: 2, value: { type: 'lpstr', value: 'Category' } },
			{ fmtid: USER, name: 'STR', value: { type: 'r8', value: 1.5 } },
			{ fmtid: USER, name: 'Num' },
			{ fmtid: USER, name: 'New', value: { type: 'lpstr', value: 'added' } },
			{ fmtid: USER, name: 'Never existed' },
		);
		checkOffsets(output);
		expect(output.length).toBe(4096); // growth used Excel's zero padding
		const main = values(output, DOCUMENT), user = values(output, USER), before = values(input, DOCUMENT), userBefore = values(input, USER);
		expect(main.get(15)).toEqual({ type: 'lpstr', value: long });
		expect(main.get(2)).toEqual({ type: 'lpstr', value: 'Category' });
		for (const id of [11, 12, 13, 16, 19, 22, 23]) expect(main.get(id)).toEqual(before.get(id));
		expect([...user.keys()]).toEqual([1, 'Str', 'Flag', 'Float', 'When', 'New']);
		expect(user.get('Str')).toEqual({ type: 'r8', value: 1.5 });
		for (const name of ['Flag', 'Float', 'When']) expect(user.get(name)).toEqual(userBefore.get(name));
		expect(edited(output, { fmtid: USER, name: 'New', value: { type: 'lpstr', value: 'added' } })).toBe(output);
	});

	it('converts a set to UTF-8 when its code page cannot hold a value or name', () => {
		const output = edited(excelDocumentSummary(),
			{ fmtid: USER, name: 'Str', value: { type: 'lpstr', value: 'caf\u00e9' } },
			{ fmtid: USER, name: '\u540d\u524d', value: { type: 'lpstr', value: '\u5024 \ud83d\ude00' } },
		);
		checkOffsets(output, 1); // Excel's own unaligned first set is not rewritten
		expect([set(output, DOCUMENT).codePage, set(output, USER).codePage]).toEqual([1252, 65001]);
		expect(values(output, USER).get('Str')).toEqual({ type: 'lpstr', value: 'caf\u00e9' });
		expect(values(output, USER).get('\u540d\u524d')).toEqual({ type: 'lpstr', value: '\u5024 \ud83d\ude00' });
		const main = edited(excelDocumentSummary(), { fmtid: DOCUMENT, id: 15, value: { type: 'lpstr', value: '\u65e5' } });
		expect(values(main, DOCUMENT).get(12)).toEqual(values(excelDocumentSummary(), DOCUMENT).get(12));
	});

	it('removes a content link with its property and when a value is assigned', () => {
		const input = excelDocumentSummary(), view = new DataView(input.buffer), start = view.getUint32(64, true);
		// Turn "Str" (id 3) into the link entry of "Num" (id 2).
		view.setUint32(start + 8 + 3 * 8, 0x01000002, true);
		const id = (bytes: Uint8Array) => set(bytes, USER).properties.map((item) => item.id);
		expect(id(input)).toContain(0x01000002);
		expect(id(edited(input, { fmtid: USER, name: 'Num', value: { type: 'i4', value: 42 } }))).not.toContain(0x01000002);
		expect(id(edited(input, { fmtid: USER, name: 'Num' }))).toEqual([1, 4, 5, 6]);
	});
});

const ALL: OlePropertyValue[] = [
	{ type: 'empty' }, { type: 'null' }, { type: 'i2', value: -2 }, { type: 'i4', value: -0x80000000 }, { type: 'r4', value: 0.5 },
	{ type: 'r8', value: Math.PI }, { type: 'currency', value: -12345n }, { type: 'date', value: 45000.25 }, { type: 'bstr', value: 'b' },
	{ type: 'error', value: 0x80004005 }, { type: 'bool', value: true }, { type: 'ui1', value: 255 }, { type: 'ui2', value: 65535 },
	{ type: 'ui4', value: 0xffffffff }, { type: 'i8', value: -(2n ** 63n) }, { type: 'ui8', value: 2n ** 64n - 1n }, { type: 'lpstr', value: '' },
	{ type: 'lpwstr', value: '\u65e5\u672c' }, { type: 'filetime', value: 1n }, { type: 'blob', value: Uint8Array.of(1, 2, 3) },
	{ type: 'clipboard', format: 0xffffffff, value: Uint8Array.of(3, 0, 0, 0, 9) }, { type: 'clsid', value: SUMMARY },
	{ type: 'vector', elementType: 'i2', value: [{ type: 'i2', value: 1 }, { type: 'i2', value: 2 }, { type: 'i2', value: 3 }] },
	{ type: 'vector', elementType: 'lpwstr', value: [{ type: 'lpwstr', value: 'ab' }, { type: 'lpwstr', value: '' }] },
	{ type: 'vector', elementType: 'variant', value: [{ type: 'lpstr', value: 'abc' }, { type: 'bool', value: true }, { type: 'filetime', value: 7n }] },
	{ type: 'vector', elementType: 'filetime', value: [] },
	{ type: 'unknown', typeCode: 0x2003, data: Uint8Array.of(9, 8, 7, 6) },
];

describe('property values', () => {
	it.each([1252, 65001, 1200, 932])('stores and reads back every type in code page %i', (codePage) => {
		let bytes = createOlePropertySetStream(SUMMARY);
		new DataView(bytes.buffer).setUint16(48 + 16 + 4, codePage, true);
		expect(set(bytes, SUMMARY).codePage).toBe(codePage);
		bytes = edited(bytes, ...ALL.map((value, index) => ({ fmtid: SUMMARY, id: index + 100, value })));
		checkOffsets(bytes);
		expect(set(bytes, SUMMARY).properties.slice(1).map((item) => item.value)).toEqual(ALL);
		// VT_ARRAY requires a version 1 set.
		expect(readOlePropertySets(bytes)!.version).toBe(1);
		// Moving everything again keeps each slot, the undecoded one included.
		const moved = edited(bytes, { fmtid: SUMMARY, id: 103, value: { type: 'lpstr', value: 'z'.repeat(99) } }, { fmtid: SUMMARY, id: 100 });
		expect(set(moved, SUMMARY).properties.slice(1).map((item) => item.value))
			.toEqual(ALL.slice(1).map((value, index) => index === 2 ? { type: 'lpstr', value: 'z'.repeat(99) } : value));
	});

	it.each([1200, 932])('names custom properties in code page %i', (codePage) => {
		let bytes = edited(createOlePropertySetStream(DOCUMENT), { fmtid: USER, name: 'a', value: { type: 'i4', value: 1 } }, { fmtid: USER, name: 'a' });
		const view = new DataView(bytes.buffer), start = view.getUint32(64, true);
		view.setUint16(start + view.getUint32(start + 8 + 8 + 4, true) + 4, codePage, true);
		bytes = edited(bytes, { fmtid: USER, name: '\u65e5\u672c', value: { type: 'lpstr', value: '\u8a9e' } }, { fmtid: USER, name: 'xyz', value: { type: 'i4', value: 3 } });
		expect(set(bytes, USER).codePage).toBe(codePage);
		expect([...values(bytes, USER)].slice(1)).toEqual([['\u65e5\u672c', { type: 'lpstr', value: '\u8a9e' }], ['xyz', { type: 'i4', value: 3 }]]);
	});

	it('reads vectors whose strings are padded, and keeps that layout when growing them', () => {
		const strings = (...items: string[]): OlePropertyValue => ({ type: 'vector', elementType: 'lpstr', value: items.map((value) => ({ type: 'lpstr', value })) });
		const data = Uint8Array.from([2, 0, 0, 0, 3, 0, 0, 0, 97, 98, 0, 0, 2, 0, 0, 0, 99, 0, 0, 0]);
		const bytes = edited(createOlePropertySetStream(DOCUMENT), { fmtid: DOCUMENT, id: 13, value: { type: 'unknown', typeCode: 0x101e, data } });
		expect(values(bytes, DOCUMENT).get(13)).toEqual(strings('ab', 'c'));
		const grown = edited(bytes, { fmtid: DOCUMENT, id: 13, value: strings('ab', 'c', 'd') });
		expect(values(grown, DOCUMENT).get(13)).toEqual(strings('ab', 'c', 'd'));
		expect(Buffer.from(grown).includes(Buffer.from([3, 0, 0, 0, 97, 98, 0, 0, 2, 0, 0, 0, 99]))).toBe(true);
	});
});

describe('refused property edits', () => {
	const input = excelDocumentSummary(), value: OlePropertyValue = { type: 'i4', value: 1 };
	it.each<[string, OlePropertyEdit]>([
		['invalid-property-id', { fmtid: DOCUMENT, id: 1, value }],
		['invalid-property-id', { fmtid: DOCUMENT, id: 0 }],
		['invalid-property-id', { fmtid: DOCUMENT, value }],
		['invalid-property-id', { fmtid: USER, id: 0x01000002, name: 'x', value }],
		['invalid-property-name', { fmtid: USER, id: 50, value }],
		['invalid-property-name', { fmtid: USER, name: '', value }],
		['invalid-property-name', { fmtid: USER, name: 'a\0b', value }],
		['invalid-property-name', { fmtid: USER, name: 'x'.repeat(256), value }],
		['invalid-property-name', { fmtid: USER, id: 3, name: 'Num', value }],
		['invalid-property-value', { fmtid: USER, name: 'x', value: { type: 'i4', value: 1.5 } }],
		['invalid-property-value', { fmtid: USER, name: 'x', value: { type: 'i2', value: 40000 } }],
		['invalid-property-value', { fmtid: USER, name: 'x', value: { type: 'lpstr', value: 'a\0' } }],
		['invalid-property-value', { fmtid: USER, name: 'x', value: { type: 'int', value: 1 } }],
		['invalid-property-value', { fmtid: USER, name: 'x', value: null as never }],
		['unencodable-text', { fmtid: USER, name: 'x', value: { type: 'lpstr', value: '\ud800' } }],
		['unsupported-property-set', { fmtid: SUMMARY, id: 2, value }],
		['unsupported-property-set', { fmtid: 'nonsense', id: 2 }],
		['property-set-too-large', { fmtid: USER, name: 'x', value: { type: 'blob', value: new Uint8Array(2_097_152) } }],
	])('%s', (reason, edit) => {
		// A valid edit before the refused one must not survive.
		refused(input, reason, { fmtid: USER, name: 'Num', value: { type: 'i4', value: 7 } }, edit);
	});

	it('does not convert a code page when some stored text cannot be read', () => {
		const bytes = edited(createOlePropertySetStream(SUMMARY), { fmtid: SUMMARY, id: 30, value: { type: 'unknown', typeCode: 0x2008, data: new Uint8Array(12) } });
		refused(bytes, 'unencodable-text', { fmtid: SUMMARY, id: 2, value: { type: 'lpstr', value: '\u65e5' } });
		expect(values(edited(bytes, { fmtid: SUMMARY, id: 2, value: { type: 'lpwstr', value: '\u65e5' } }), SUMMARY).get(2)).toEqual({ type: 'lpwstr', value: '\u65e5' });
	});

	it('stays bounded and never throws on truncated or corrupted streams', () => {
		const bytes = excelDocumentSummary().slice(0, 0x1cc + 12);
		let seed = 1;
		const random = (limit: number) => (seed = (seed * 48271) % 0x7fffffff) % limit;
		const probe = (stream: Uint8Array) => {
			readOlePropertySets(stream);
			editOlePropertySets(stream, [{ fmtid: USER, name: 'Str', value: { type: 'lpstr', value: '\u65e5'.repeat(20) } }, { fmtid: DOCUMENT, id: 15 }]);
		};
		for (let length = 0; length < bytes.length; length++) probe(bytes.subarray(0, length));
		for (let i = 0; i < 5000; i++) {
			const copy = bytes.slice();
			for (let n = 0; n <= i % 3; n++) copy[random(copy.length)] = random(256);
			probe(copy);
		}
		const vector = edited(createOlePropertySetStream(SUMMARY), { fmtid: SUMMARY, id: 9, value: { type: 'unknown', typeCode: 0x1011, data: new Uint8Array(1_000_004).fill(1).fill(0, 0, 4) } });
		new DataView(vector.buffer).setUint32(vector.length - 1_000_004, 1_000_000, true);
		expect(values(vector, SUMMARY).get(9)!.type).toBe('unknown');
	});
});
