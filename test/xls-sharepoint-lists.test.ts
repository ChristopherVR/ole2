import { readFileSync } from 'node:fs';
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsDocument } from '../src/index.js';
import { readList } from '../src/legacy-excel-list-codec.js';
import { isListRecord, joinList, serverFieldSize, type XlsList } from '../src/legacy-excel-list-record.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

/**
 * Made from MS-XLS 2.5.266, 2.5.133 and 2.5.129, because no public file has such a list. The file
 * check of Excel 16 accepts it, and refuses it with any other size of the settings of a column.
 */
const fixture = (): Uint8Array => new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-sharepoint-list.xls', import.meta.url)));
const load = (): XlsDocument => parseXls(fixture());
const stored = (bytes: Uint8Array) =>
	parseXlsStream(readCompoundFileStream(bytes, ['Workbook'])!).substreams.flatMap(({ records }) =>
		records.flatMap(({ op }, at) => (isListRecord(op) ? [readList(joinList(records, at))!] : [])));
const lists = (document: XlsDocument): readonly XlsList[] => document.workbook.sheets.flatMap((sheet) => (sheet.lists ?? []) as XlsList[]);

describe('lists of a SharePoint server', () => {
	it('reads their columns', () => {
		const document = load();
		expect(document.workbook.sheets[0]!.lists).toMatchObject([
			{ name: 'Stock1', source: 'sharePoint', columns: ['ID', 'Item', 'Amount'], range: { firstRow: 1, lastRow: 4, firstCol: 1, lastCol: 3 }, filterButtons: true },
		]);
		const [list] = stored(fixture());
		expect(list!.fields.map(({ source, type }) => [source, type])).toEqual([['ID', 10], ['Title', 1], ['Amount', 2]]);
		const view = new DataView(list!.link.buffer);
		const xml = inflateRawSync(readCompoundFileStream(fixture(), ['List Data'])!.subarray(view.getUint32(0, true), view.getUint32(4, true))).toString('utf16le');
		expect(xml).toHaveLength(view.getUint32(8, true));
	});

	it('copies them with their sheet', () => {
		const document = load();
		document.copySheet(0);
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(lists(parseXls(bytes)).map(({ name, source }) => [name, source])).toEqual([['Stock1', 'sharePoint'], ['Stock12', 'sharePoint']]);
		const [list, copy] = stored(bytes);
		expect(copy!.fields).toEqual(list!.fields);
		expect([list!.link[12], copy!.link[12]]).toEqual([0, 1]); // LEMREFRESHCOPY
		expect(copy!.link.with(12, 0)).toEqual(list!.link);
		expect(readCompoundFileStream(bytes, ['List Data'])).toEqual(readCompoundFileStream(fixture(), ['List Data']));
	});

	it('changes what the server does not decide', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		sheet.updateList('Stock1', { name: 'Goods', style: 'TableStyleLight9', totalRow: true, columns: { Amount: { total: 'sum' }, Item: { filter: { type: 'values', values: ['Apples'] } } } });
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		const [before, after] = [stored(fixture())[0]!, stored(bytes)[0]!];
		expect(after).toMatchObject({ name: 'Goods', source: 1, total: true, link: before.link, changes: before.changes, provider: before.provider });
		expect(after.fields.map(({ server }) => server)).toEqual(before.fields.map(({ server }) => server));
		const { range } = sheet.lists[0]!;
		for (const change of [{ range: { ...range, lastRow: 9 } }, { headerRow: false }, { columns: { Amount: { formula: '1' } } }])
			expect(() => sheet.updateList('Goods', change)).toThrow('list-is-sharepoint');
	});

	it('ends the link', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		const range = { firstRow: 1, lastRow: 5, firstCol: 1, lastCol: 4 };
		expect(() => sheet.updateList('Stock1', { source: 'server' } as never)).toThrow('invalid-list-source');
		sheet.updateList('Stock1', { source: 'range', range });
		expect(sheet.lists).toMatchObject([{ source: 'range', range, columns: ['ID', 'Item', 'Amount', 'Column4'] }]);
		expect(readCompoundFileStream(document.serialize(), ['List Data'])).toBeDefined();
		document.compact();
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(readCompoundFileStream(bytes, ['List Data'])).toBeUndefined();
		sheet.removeList('Stock1');
		expect(sheet.lists).toEqual([]);
	});

	it('knows the size of every kind of default value', () => {
		// Each size was tried in a file with Excel 16; it opened these and none of 0, 4, 5 or 8 bytes otherwise.
		const text = [2, 0, 0, 65, 66];
		for (const [type, size] of [[1, 5], [2, 8], [3, 4], [4, 8], [5, 0], [6, 8], [7, 0], [8, 5], [9, 0], [10, 0], [11, 5]] as const) {
			const data = new Uint8Array([...new Array<number>(12).fill(0), 0x10, 1, 0, 0, ...text, ...new Array<number>(20).fill(0)]);
			expect(serverFieldSize(data, 0, type)).toBe(20 + size);
		}
		const formula = new Uint8Array([...new Array<number>(12).fill(0), 0x50, 1, 0, 0, ...text, ...text, 0, 0, 0, 0]);
		expect(serverFieldSize(formula, 0, 1)).toBe(30);
	});

	it('refuses damaged ones', () => {
		const stream = readCompoundFileStream(fixture(), ['Workbook'])!;
		const { substreams } = parseXlsStream(stream);
		const { records } = substreams[0]!;
		const joined = joinList(records, records.findIndex(({ op }) => isListRecord(op)));
		for (let length = 0; length < joined.data.length; length++) expect(readList({ ...joined, data: joined.data.slice(0, length) })).toBeUndefined();
		for (let at = 19; at < joined.data.length; at++) {
			const data = joined.data.slice();
			data[at] = 0xff;
			readList({ ...joined, data });
		}
	});
});
