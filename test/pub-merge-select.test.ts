import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, readMergeList, UnsupportedOle2EditError, type PubDocument, type PubMailMergeChange, type PubMergeComparison } from '../src/index.js';

interface List {
	readonly records: readonly (readonly [string, string, string])[];
	readonly sorted: Readonly<Record<string, string>>;
	readonly filtered: readonly (readonly [readonly (readonly [string, PubMergeComparison, 'and' | 'or', string])[], string])[];
}
/** Records that Publisher showed for three lists, by their numbers. */
const lists = JSON.parse(readFileSync(new URL('./fixtures/pub/merge-select.expected.json', import.meta.url), 'utf8')) as readonly List[];
const types = { Id: 'number', Num: 'number', D: 'date' } as const;
function publication(change: PubMailMergeChange = {}): PubDocument {
	const document = createPub();
	document.setMailMerge({ path: 'C:\\lists\\list.csv', columns: ['Id', 'Name', 'Num', 'D'], ...change });
	return parsePub(document.serialize());
}

describe('records that a publication takes', () => {
	it('are those that Publisher shows', () => {
		let count = 0;
		for (const { records, filtered } of lists) {
			const list = records.map(([Name, Num, D], i) => ({ Id: String(i + 1), Name: Name || null, Num, D }));
			for (const [filters, wanted] of filtered) {
				const document = publication({ filters: filters.map(([column, comparison, conjunction, value]) => ({ column, comparison, conjunction, value })) });
				const found = document.selectMergeRecords(list, { types }).map((record) => record.Id);
				expect(found, JSON.stringify(filters)).toEqual(wanted ? wanted.split(',').sort((a, b) => Number(a) - Number(b)) : []);
				count++;
			}
		}
		expect(count).toBe(423);
	});
	it('are in the order of Publisher', () => {
		const orders = { Name: [{ column: 'Name' }, { column: 'Id' }], Num: [{ column: 'Num' }, { column: 'Id' }], D: [{ column: 'D' }, { column: 'Id' }], multi: [{ column: 'Num', descending: true }, { column: 'Name' }, { column: 'Id', descending: true }] };
		for (const [i, { records, sorted }] of lists.entries())
			for (const [name, sort] of Object.entries(orders)) {
				const list = records.map(([Name, Num, D], at) => ({ Id: String(at + 1), Name, Num, D }));
				const numbers = publication({ sort }).selectMergeRecords(list, { types }).map((record) => Number(record.Id));
				// Publisher puts one half before one, which no digit says.
				const without = (items: readonly number[]): number[] => items.filter((id) => !records[id - 1]![0].includes('½'));
				expect(without(numbers), `${i} ${name}`).toEqual(without(sorted[name]!.split(',').map(Number)));
			}
	});
	it('treats empty values as the database does', () => {
		const list = [{ Name: 'a', Num: '1' }, { Name: '', Num: '' }, { Name: null }, { Name: ' ', Num: '3' }];
		const shown = (column: string, comparison: PubMergeComparison, value = ''): number[] => publication({ filters: [{ column, comparison, value }] }).selectMergeRecords(list, { types }).map((record) => list.indexOf(record));
		expect(shown('Name', 'isBlank')).toEqual([1, 2, 3]);
		expect(shown('Name', 'isNotBlank')).toEqual([0]);
		expect(shown('Name', 'contains')).toEqual([1, 2]);
		expect(shown('Name', 'lessThan', 'a')).toEqual([1, 2, 3]);
		expect(shown('Num', 'notEqual', '1')).toEqual([3]);
		expect(shown('Num', 'equal')).toEqual([1, 2]);
		expect(shown('Num', 'notContains', '3')).toEqual([0, 1, 2]);
	});
	it('refuses values that do not fit the type', () => {
		const wrong = (column: string, value: string, record: Record<string, string>): (() => unknown) => () => publication({ filters: [{ column, comparison: 'lessThan', value }] }).selectMergeRecords([record], { types });
		expect(wrong('Num', 'abc', {})).toThrow(/numbers/);
		expect(wrong('Num', '', {})).toThrow(/value/);
		expect(wrong('D', '2020', {})).toThrow(/dates/);
		expect(wrong('D', '2020-02-01', { D: '2020-02-30' })).toThrow(/dates/);
		expect(() => publication().selectMergeRecords([], { types: { Other: 'text' } })).toThrow(/no column/);
		expect(() => createPub().selectMergeRecords([])).toThrow(UnsupportedOle2EditError);
	});
	it('are merged with their pictures', () => {
		const picture = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (letter) => letter.charCodeAt(0));
		const document = publication({ columns: ['Id', 'Name', { name: 'Num', type: 'picture' }], filters: [{ column: 'Name', comparison: 'notEqual', value: 'b' }], sort: [{ column: 'Name' }] });
		document.pages[0]!.addTextBox({ x: 40, y: 40, width: 100, height: 40 }, 'x').text!.insertField(0, { kind: 'merge', name: 'Name' });
		document.pages[0]!.addMergePicture('Num', { x: 40, y: 100, width: 60, height: 60 });
		const { records } = readMergeList('Id,Name,Num\n1,c,c.png\n2,b,b.png\n3,A,\n');
		const asked: string[] = [];
		const merged = document.merge(records, { applyFilters: true, picture: (path) => (asked.push(path), picture) });
		expect(merged.pages.map((page) => page.shapes[0]!.text!.text)).toEqual(['Ax', 'cx']);
		expect(asked).toEqual(['c.png']);
		// A record without a picture keeps the empty one.
		expect(merged.pages.map((page) => page.shapes[1]!.picture?.format)).toEqual(['emf', 'png']);
		expect(document.merge(records.map(({ Id, Name }) => ({ Id, Name }))).pages).toHaveLength(3);
		expect(() => document.merge([{ Name: 'b' }], { applyFilters: true })).toThrow(/no record/);
	});
});

describe('merge lists', () => {
	it('are read from text', () => {
		const list = readMergeList('\ufeffId;"Full ""name""";City\r\n1;"Berg; Ann";\r\n\r\n2;"two\r\nlines"\n3; x ;Oslo');
		expect(list.columns).toEqual(['Id', 'Full "name"', 'City']);
		expect(list.records).toEqual([
			{ Id: '1', 'Full "name"': 'Berg; Ann', City: '' },
			{ Id: '2', 'Full "name"': 'two\r\nlines', City: '' },
			{ Id: '3', 'Full "name"': ' x ', City: 'Oslo' },
		]);
		expect(readMergeList('a\tb,c\td\n1\t2').columns).toEqual(['a', 'b,c', 'd']);
		expect(readMergeList('a:b\n1:2', { delimiter: ':' }).records).toEqual([{ a: '1', b: '2' }]);
		expect(readMergeList('a\n""\n').records).toEqual([{ a: '' }]);
	});
	it('are read from bytes in their encoding', () => {
		const bytes = (text: string): Uint8Array => Uint8Array.from(text, (letter) => letter.charCodeAt(0));
		const wide = Uint8Array.from([0xff, 0xfe, ...'a,b\n\u00e9,\u0416'.split('').flatMap((letter) => [letter.charCodeAt(0) & 255, letter.charCodeAt(0) >> 8])]);
		expect(readMergeList(new TextEncoder().encode('a\n\u0416')).records).toEqual([{ a: '\u0416' }]);
		expect(readMergeList(bytes('a\n\u00e9')).records).toEqual([{ a: '\u00e9' }]);
		expect(readMergeList(bytes('a\n\u00c6'), { encoding: 'windows-1251' }).records).toEqual([{ a: '\u0416' }]);
		expect(readMergeList(wide).records).toEqual([{ a: '\u00e9', b: '\u0416' }]);
	});
	it('are refused when they are damaged', () => {
		for (const [text, reason] of [['', /columns/], ['a,\n1,2', /name/], ['a,A\n', /name/], ['a\n"b', /quote/], ['a\n1,2', /more values/]] as const) expect(() => readMergeList(text)).toThrow(reason);
		expect(() => readMergeList('a', { delimiter: '' })).toThrow(/delimiter/);
		expect(() => readMergeList(new Uint8Array([65]), { encoding: 'nothing' })).toThrow(/encoding/);
		let seed = 3;
		const signs = '",;\n\ra\t| ';
		for (let round = 0; round < 3000; round++) {
			const text = Array.from({ length: 24 }, () => signs[(seed = (seed * 48271) % 2147483647) % signs.length]).join('');
			try {
				const { columns, records } = readMergeList(text);
				for (const record of records) expect(Object.keys(record)).toHaveLength(columns.length);
			} catch (error) {
				expect(error).toBeInstanceOf(UnsupportedOle2EditError);
			}
		}
	});
});
