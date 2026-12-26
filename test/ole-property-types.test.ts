import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, createOlePropertySetStream, editOlePropertySets, FMTID_DOCUMENT_SUMMARY_INFORMATION as DOCUMENT, FMTID_SUMMARY_INFORMATION as SUMMARY,
	FMTID_USER_DEFINED_PROPERTIES as USER, parseOle2, readCompoundFileStream, readOleDocumentProperties, readOlePropertySets,
	type OlePropertyEdit, type OlePropertyScalar, type OlePropertyTypeName, type OlePropertyValue,
} from '../src/index.js';
import { excelDocumentSummary } from './fixtures/ole-property-streams.js';

const windows = readCompoundFileStream(new Uint8Array(readFileSync(new URL('./fixtures/properties/windows-types.ole', import.meta.url))), ['\u0005SummaryInformation'])!;
const OTHER = '01234567-89AB-CDEF-0123-456789ABCDEF', CLSID = '12345678-9ABC-DEF0-0123-456789ABCDEF';
const values = (bytes: Uint8Array, fmtid = SUMMARY) => new Map(readOlePropertySets(bytes, { allowDamaged: true })!.propertySets.find((set) => set.fmtid === fmtid)!.properties.map((item) => [item.id, item.value]));
const list = (type: OlePropertyTypeName, items: readonly unknown[]) => items.map((value) => ({ type, value })) as OlePropertyScalar[];
const vector = (type: OlePropertyTypeName, ...items: unknown[]): OlePropertyValue => ({ type: 'vector', elementType: type, value: list(type, items) });
const array = (type: OlePropertyTypeName, ...items: unknown[]): OlePropertyValue => ({ type: 'array', elementType: type, dimensions: [{ size: items.length, lowerBound: 0 }], value: list(type, items) });
const decimals = (...items: [bigint, number][]) => items.map(([value, scale]) => ({ type: 'decimal' as const, value, scale }));

/** What windows-property-sets.ps1 passed to Windows, by property id. */
const STORED = new Map<number, OlePropertyValue>([
	[3, { type: 'null' }], [4, { type: 'i2', value: -2 }], [5, { type: 'i4', value: -70000 }], [6, { type: 'r4', value: 0.5 }], [7, { type: 'r8', value: Math.PI }],
	[8, { type: 'currency', value: -12345n }], [9, { type: 'date', value: 45000.25 }], [10, { type: 'bstr', value: 'bstr' }], [11, { type: 'error', value: 0x80004005 }],
	[12, { type: 'bool', value: true }], [13, { type: 'decimal', value: -12345678901234567n, scale: 4 }], [14, { type: 'i1', value: -5 }], [15, { type: 'ui1', value: 250 }],
	[16, { type: 'ui2', value: 65000 }], [17, { type: 'ui4', value: 4000000000 }], [18, { type: 'i8', value: -5000000000n }], [19, { type: 'ui8', value: 2n ** 64n - 1n }],
	[20, { type: 'int', value: -7 }], [21, { type: 'uint', value: 4000000001 }], [22, { type: 'lpstr', value: 'caf\u00e9' }], [23, { type: 'lpwstr', value: '\u65e5\u672c' }],
	[24, { type: 'filetime', value: 133500000000000000n }], [25, { type: 'blob', value: Uint8Array.of(1, 2, 3) }],
	[26, { type: 'clipboard', format: 0xffffffff, value: Uint8Array.of(3, 0, 0, 0, 9) }], [27, { type: 'clsid', value: CLSID }],
	[28, vector('i2', 1, -2, 3)], [29, vector('i4', 1, -2)], [30, vector('r4', 1.5)], [31, vector('r8', 1.25, -2)], [32, vector('currency', 10000n)], [33, vector('date', 2.5)],
	[34, vector('bstr', 'a', 'bcd')], [35, vector('error', 5)], [36, vector('bool', true, false, true)], [37, vector('i1', 1, -1, 3)], [38, vector('ui1', 1, 2, 3, 4, 255)],
	[39, vector('ui2', 65535)], [40, vector('ui4', 4000000000)], [41, vector('i8', -9n)], [42, vector('ui8', 9n)], [43, vector('lpstr', 'ab', 'c', 'defg')],
	[44, vector('lpwstr', 'ab', 'c')], [45, vector('filetime', 1n, 2n)], [46, vector('clsid', CLSID, SUMMARY)],
	[47, array('i2', 1, 2, 3)],
	// Element [row, column] of the script holds 3 * row + column; Windows stores the first index fastest.
	[48, { type: 'array', elementType: 'i4', dimensions: [{ size: 2, lowerBound: 1 }, { size: 3, lowerBound: -2 }], value: list('i4', [0, 3, 1, 4, 2, 5]) }],
	[49, array('r4', 1.5)], [50, array('r8', 1.5, 2.5)], [51, array('currency', 15000n, -20000n)], [52, array('date', 45000.25)], [53, array('bstr', 'one', '', 'three')],
	[54, array('error', 5)], [55, array('bool', true, false, true)],
	[56, {
		type: 'array', elementType: 'variant', dimensions: [{ size: 6, lowerBound: 0 }],
		value: [{ type: 'i4', value: 7 }, { type: 'bstr', value: 'text' }, { type: 'r8', value: 1.5 }, { type: 'bool', value: true }, { type: 'i2', value: -3 }, ...decimals([225n, 2])],
	}],
	[57, { type: 'array', elementType: 'decimal', dimensions: [{ size: 2, lowerBound: 0 }], value: decimals([15n, 1], [-225n, 2]) }],
	[58, array('i1', -1, 2)], [59, array('ui1', 1, 2, 3)], [60, array('ui2', 9)], [61, array('ui4', 4000000000)],
]);
function edited(bytes: Uint8Array, edits: readonly OlePropertyEdit[], options?: { dropDamaged?: boolean }): Uint8Array {
	const result = editOlePropertySets(bytes, edits, options);
	if (!result.ok) throw new Error(result.reason);
	return result.bytes;
}

describe('property types stored by Windows', () => {
	it('reads every one', () => {
		const stream = readOlePropertySets(windows)!, read = values(windows);
		expect(stream).toMatchObject({ version: 1 });
		expect(stream.damage).toBeUndefined();
		for (const [id, value] of STORED) expect(read.get(id), `property ${id}`).toEqual(value);
		expect([...read.keys()].filter((id) => !STORED.has(id))).toEqual([1, 0x80000000]);
	});
	it('writes the same bytes', () => {
		// Writing a value over itself is no change, so each one takes the place of a shorter value.
		const empty = edited(windows, [...STORED.keys()].map((id) => ({ fmtid: SUMMARY, id, value: { type: 'empty' } })));
		const output = edited(empty, [...STORED].map(([id, value]) => ({ fmtid: SUMMARY, id, value })));
		expect(values(output)).toEqual(values(windows));
		const slots = (bytes: Uint8Array) => {
			const view = new DataView(bytes.buffer, bytes.byteOffset), start = view.getUint32(44, true), count = view.getUint32(start + 4, true);
			const table = Array.from({ length: count }, (_, i) => [view.getUint32(start + 8 + i * 8, true), view.getUint32(start + 12 + i * 8, true)] as const);
			const ends = [...table.map(([, offset]) => offset), view.getUint32(start, true)].sort((a, b) => a - b);
			return new Map(table.map(([id, offset]) => [id, Buffer.from(bytes.subarray(start + offset, start + ends[ends.indexOf(offset) + 1]!)).toString('hex')]));
		};
		const mine = slots(output), theirs = slots(windows);
		for (const id of STORED.keys()) expect(mine.get(id)!.slice(0, theirs.get(id)!.length), `property ${id}`).toBe(theirs.get(id));
	});
});

describe('arrays and references', () => {
	const set = (id: number, value: OlePropertyValue): OlePropertyEdit => ({ fmtid: SUMMARY, id, value });
	it('converts their text with the code page', () => {
		const bytes = edited(createOlePropertySetStream(SUMMARY), [set(20, array('bstr', 'caf\u00e9')), set(2, { type: 'lpstr', value: '\u65e5' })]);
		expect(readOlePropertySets(bytes)!.propertySets[0]!.codePage).toBe(65001);
		expect(values(bytes).get(20)).toEqual(array('bstr', 'caf\u00e9'));
	});
	it.each<[string, OlePropertyValue]>([
		['a count that differs from the sizes', { ...array('i2', 1, 2), dimensions: [{ size: 3, lowerBound: 0 }] } as OlePropertyValue],
		['no dimension', { type: 'array', elementType: 'i2', dimensions: [], value: [] }],
		['32 dimensions', { type: 'array', elementType: 'i2', dimensions: Array.from({ length: 32 }, () => ({ size: 1, lowerBound: 0 })), value: list('i2', [1]) }],
		['a type arrays do not hold', array('lpstr', 'a')],
		['a decimal in a vector', { type: 'vector', elementType: 'variant', value: decimals([1n, 0]) }],
		['a mixed array', { ...array('i2', 1), value: list('i4', [1]) } as OlePropertyValue],
		['a decimal of 97 bits', { type: 'decimal', value: 2n ** 96n, scale: 0 }],
		['a decimal scale of 29', { type: 'decimal', value: 1n, scale: 29 }],
		['a stream reference in a document stream', { type: 'stream', value: 'prop20' }],
	])('refuses %s', (_, value) => {
		const input = createOlePropertySetStream(SUMMARY);
		expect(editOlePropertySets(input, [set(20, value)])).toEqual({ ok: false, bytes: input, reason: 'invalid-property-value' });
	});
	it('refuses arrays next to custom properties, which fix the version at 0', () => {
		expect(editOlePropertySets(excelDocumentSummary(), [{ fmtid: USER, name: 'x', value: array('i4', 1) }])).toMatchObject({ ok: false, reason: 'invalid-property-value' });
	});
	it('stores references to other elements of a property set storage', () => {
		const value = { type: 'versioned-stream', version: CLSID, value: 'prop9' } as const;
		const bytes = edited(createOlePropertySetStream(OTHER), [{ fmtid: OTHER, id: 7, value: { type: 'storage', value: 'prop7' } }, { fmtid: OTHER, id: 9, value }]);
		expect([values(bytes, OTHER).get(7), values(bytes, OTHER).get(9)]).toEqual([{ type: 'storage', value: 'prop7' }, value]);
		expect(editOlePropertySets(bytes, [{ fmtid: OTHER, id: 8, value: { type: 'stream', value: 'prop7' } }])).toMatchObject({ ok: false, reason: 'invalid-property-value' });
	});
	it('sets the language of a property set', () => {
		const id = 0x80000000, value = { type: 'ui4', value: 1036 } as const;
		for (const fmtid of [DOCUMENT, USER]) expect(values(edited(excelDocumentSummary(), [{ fmtid, id, value }]), fmtid).get(id)).toEqual(value);
		expect(editOlePropertySets(excelDocumentSummary(), [{ fmtid: DOCUMENT, id, value: { type: 'i4', value: 1036 } }])).toMatchObject({ ok: false, reason: 'invalid-property-id' });
	});
	it('leaves arrays with impossible sizes as raw bytes', () => {
		const raw = (...words: number[]) => ({ type: 'unknown', typeCode: 0x2003, data: new Uint8Array(Uint32Array.from(words).buffer) }) as const;
		for (const value of [raw(3, 1, 5, 0, 1), raw(3, 2, 0, 0, 0xffffffff, 0), raw(3, 31, 1, 0), raw(2, 1, 1, 0, 1), raw(3, 0)])
			expect(values(edited(createOlePropertySetStream(SUMMARY), [set(20, value)])).get(20)).toEqual(value);
	});
});

describe('damaged property streams', () => {
	/** Positions in the Excel stream: the first set starts at 0x44, its table 8 bytes later. */
	const first = 0x44, slot = (index: number) => first + 8 + index * 8;
	const damaged = (...writes: [number, number][]) => {
		const bytes = excelDocumentSummary(), view = new DataView(bytes.buffer);
		for (const [at, value] of writes) view.setUint32(at, value, true);
		return bytes;
	};
	const company = { type: 'lpstr', value: 'Acme' }, sound = values(excelDocumentSummary(), DOCUMENT);
	const second = new DataView(excelDocumentSummary().buffer).getUint32(64, true);
	it.each([
		['a value outside its set', damaged([slot(2) + 4, 0x7fffffff]), [{ fmtid: DOCUMENT, id: 23, reason: 'property-offset' }], [23]],
		['a value inside the table', damaged([slot(2) + 4, 4]), [{ fmtid: DOCUMENT, id: 23, reason: 'property-offset' }], [23]],
		['a repeated id', damaged([slot(3), 23]), [{ fmtid: DOCUMENT, id: 23, reason: 'duplicate-id' }], [11]],
		['a size past the end', damaged([second, 0x7fffffff]), [{ fmtid: USER, reason: 'set-size' }], []],
		['a set outside the stream', damaged([64, 0x7fffff00]), [{ fmtid: USER, reason: 'set-position' }], []],
		['a shared value', damaged([slot(3) + 4, new DataView(excelDocumentSummary().buffer).getUint32(slot(1) + 4, true)]), [{ fmtid: DOCUMENT, id: 11, reason: 'shared-value' }], []],
	])('reads what %s leaves', (_, bytes, damage, lost) => {
		expect(readOlePropertySets(bytes)).toBeUndefined();
		expect(readOlePropertySets(bytes, { allowDamaged: true })!.damage).toEqual(damage);
		const read = values(bytes, DOCUMENT);
		expect(read.get(15)).toEqual(company);
		expect([...sound.keys()].filter((id) => !read.has(id))).toEqual(lost);
		const file = buildCompoundFile([{ path: ['\u0005DocumentSummaryInformation'], data: bytes }]);
		expect(readOleDocumentProperties(file)).toEqual({ builtIn: {}, custom: [] });
		expect(readOleDocumentProperties(file, { allowDamaged: true }).builtIn.company).toBe('Acme');

		const edit = { fmtid: DOCUMENT, id: 15, value: { type: 'lpstr', value: 'Changed' } } as const;
		expect(editOlePropertySets(bytes, [edit])).toEqual({ ok: false, bytes, reason: 'invalid-property-set' });
		const output = edited(bytes, [edit], { dropDamaged: true }), after = values(output, DOCUMENT);
		expect(readOlePropertySets(output)).toBeDefined();
		expect(after.get(15)).toEqual({ type: 'lpstr', value: 'Changed' });
		for (const [id, value] of read) if (id !== 15) expect(after.get(id)).toEqual(value);

		const document = parseOle2(file, { expect: 'cfb' });
		expect(() => document.documentProperties.setBuiltIn('manager', 'M')).toThrow('invalid-property-set');
		expect(document.documentProperties.read({ allowDamaged: true }).builtIn.company).toBe('Acme');
		document.documentProperties.update([{ builtIn: 'manager', value: 'M' }], { dropDamaged: true });
		expect(document.documentProperties.builtIn).toMatchObject({ manager: 'M', company: 'Acme' });
	});
	it('keeps two properties apart that share one value', () => {
		const offset = new DataView(excelDocumentSummary().buffer).getUint32(slot(1) + 4, true), bytes = damaged([slot(3) + 4, offset]);
		expect(values(bytes, DOCUMENT).get(11)).toEqual(company);
		const output = values(edited(bytes, [{ fmtid: DOCUMENT, id: 11, value: { type: 'bool', value: true } }], { dropDamaged: true }), DOCUMENT);
		expect([output.get(11), output.get(15)]).toEqual([{ type: 'bool', value: true }, company]);
	});
});
