import { readFileSync } from 'node:fs';
import { inflateSync } from 'node:zlib';
import { graphToWorkbook } from '../src/chart-picture/graph-workbook.js';
import { shownChart } from '../src/chart-picture/index.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { describe, expect, it } from 'vitest';
import {
	createDoc, createPpt, createXls, decryptOfficeDocument, DocDocument, encryptOfficeDocument, listCompoundFile, parseDoc, parseXls, readDocModel,
	readOfficeEncryption,
} from '../src/index.js';
import { zlibCompress } from '../src/utils/deflate.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const objects = load('doc/objects.doc');
const graph = load('doc/objects-graph.doc');
const picture = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'));
const reopen = (doc: DocDocument) => {
	const saved = doc.serialize();
	expect(readDocModel(saved).warnings).toStrictEqual([]);
	return new DocDocument(saved);
};
const pool = (bytes: Uint8Array) => listCompoundFile(bytes).nodes.filter((n) => n.path[0] === 'ObjectPool' && n.path.length === 2).length;
const kinds = (doc: DocDocument) => doc.objects.map((o) => [o.progId, o.file?.type, o.file?.name]);

describe('DOC embedded objects', () => {
	it('embeds Office files and packages, and takes them out again', () => {
		const book = createXls().serialize(), inner = createDoc().serialize(), show = createPpt().serialize();
		const doc = createDoc();
		doc.paragraphs[0]!.text = 'A\nB\nC\nD';
		const end = (i: number) => doc.paragraphs[i]!.cpEnd - 1;
		doc.addObject(end(0), { data: book, preview: picture, widthTwips: 1440, heightTwips: 720, alt: 'A sheet' });
		doc.addObject(end(1), { data: new Uint8Array([1, 2, 3]), fileName: 'café.bin', showAsIcon: true });
		doc.addObject(end(2), { data: inner });
		doc.addObject(end(3), { data: show });
		const after = reopen(doc);
		expect(kinds(after)).toStrictEqual([
			['Excel.Sheet.8', 'compound', undefined], ['Package', 'file', 'café.bin'], ['Word.Document.8', 'compound', undefined], ['PowerPoint.Show.8', 'compound', undefined],
		]);
		expect(after.objects[0]!.preview).toMatchObject({ widthTwips: 1440, heightTwips: 720, alt: 'A sheet' });
		expect(parseXls(after.objects[0]!.file!.data).sheets).toHaveLength(1);
		expect(after.objects[1]!.file!.data).toStrictEqual(new Uint8Array([1, 2, 3]));
		expect(after.objects.map((o) => o.showAsIcon)).toStrictEqual([false, true, false, false]);
		expect(parseDoc(after.objects[2]!.file!.data).paragraphs).toHaveLength(1);
		// Later edits keep the storages; deleting the text around an object drops its storage.
		after.paragraphs[0]!.text = 'A only';
		after.objects[0]!.remove();
		expect(kinds(reopen(after)).map((k) => k[0])).toStrictEqual(['Word.Document.8', 'PowerPoint.Show.8']);
		expect(pool(after.serialize())).toBe(2);
		expect(after.fields).toHaveLength(2);
	}, 30_000);

	it('replaces the file and the preview of an object Word embedded', () => {
		const doc = new DocDocument(objects), [object] = doc.objects;
		const { widthTwips } = object!.preview!, others = doc.objects.length;
		object!.replace({ data: new Uint8Array([9, 9]), fileName: 'x.dat' });
		expect(object!.progId).toBe('Package');
		expect(object!.preview!.widthTwips).toBe(widthTwips);
		object!.setPreview(picture, { widthTwips: 600, heightTwips: 300 });
		const after = reopen(doc);
		expect(after.objects).toHaveLength(others);
		expect(after.objects[0]!.file).toMatchObject({ type: 'file', name: 'x.dat' });
		expect(after.objects[0]!.preview).toMatchObject({ widthTwips: 600, heightTwips: 300 });
	});

	it('lists and keeps the objects of an encrypted document', () => {
		const input = load('protected/word-objects.doc');
		const doc = parseDoc(input, { password: 'secret' });
		expect(kinds(doc)).toStrictEqual([['Excel.Sheet.8', 'compound', undefined]]);
		expect(parseXls(doc.objects[0]!.file!.data).sheets).toHaveLength(1);
		doc.addObject(0, { data: new Uint8Array(70_000).map((_, i) => (i * 7919) >>> 5), fileName: 'big.bin' });
		const saved = doc.serialize();
		expect(readOfficeEncryption(saved)).toMatchObject({ scheme: 'rc4-cryptoapi' });
		// The storages are inside the encrypted stream, not next to it.
		expect(pool(saved)).toBe(0);
		expect(Buffer.from(saved).includes(Buffer.from('big.bin'))).toBe(false);
		const again = parseDoc(saved, { password: 'secret' });
		expect(kinds(again)).toStrictEqual([['Package', 'file', 'big.bin'], ['Excel.Sheet.8', 'compound', undefined]]);
		expect(again.objects[0]!.file!.data).toStrictEqual(doc.objects[0]!.file!.data);
		// Opening and saving again does not make the file grow.
		expect(encryptOfficeDocument(decryptOfficeDocument(saved, 'secret'), 'secret').length).toBeLessThanOrEqual(saved.length);
	}, 30_000);

	it('refuses what cannot be embedded', () => {
		const zip = new Uint8Array([0x50, 0x4b, 3, 4, 0, 0, 0, 0]);
		expectRefused(objects, (d) => d.addObject(0, { data: new Uint8Array([1]) }), 'object-needs-file-name');
		expectRefused(objects, (d) => d.addObject(0, { data: zip }), 'object-needs-file-name');
		expectRefused(objects, (d) => d.addObject(0, { data: new Uint8Array([1]), fileName: 'a\u0000b' }), 'invalid-file-name');
		expectRefused(objects, (d) => d.addObject(0, { data: createDoc().serialize(), chart: true }), 'invalid-object');
		expectRefused(objects, (d) => d.addObject(0, { data: zip, fileName: 'a.zip', preview: new Uint8Array([1, 2]) }), 'unsupported-picture');
		expectRefused(objects, (d) => d.objects[0]!.setChart({ title: 'x' }), 'not-a-chart');
	});
});

describe('DOC Microsoft Graph charts', () => {
	it('adds and removes series of charts with trend lines, error bars and a second axis', () => {
		const parts = load('doc/objects-graph-parts.doc');
		const data = (count: number) => Array.from({ length: count }, (_, i) => ({ name: `Row ${i}`, values: [i + 1, i + 3, i + 2, i + 5] }));
		const chartOf = (bytes: Uint8Array, index: number) => shownChart(graphToWorkbook(readCompoundFileStream(new DocDocument(bytes).objects[index]!.file!.data, ['Workbook'])!))!.chart;
		for (const count of [5, 3, 2, 1]) {
			const doc = new DocDocument(parts);
			for (const object of doc.objects) object.setChart({ series: data(count) });
			const saved = doc.serialize();
			for (const { chart } of new DocDocument(saved).objects) {
				expect(chart!.series).toEqual(data(count));
				expect(chart!.categories).toHaveLength(4);
			}
			const [first, second] = [chartOf(saved, 0), chartOf(saved, 1)];
			// The line and the bars stay with the first two series, the second axis with the third.
			expect(first.series.map(({ trendlines, errorBars }) => [trendlines?.length ?? 0, errorBars?.y !== undefined])).toEqual([[1, false], [0, true], [0, false], [0, false], [0, false]].slice(0, count));
			expect(second.series.map(({ group, trendlines }) => [second.groups[group]!.secondary, trendlines?.length ?? 0])).toEqual([[false, 0], [false, 0], [true, 1], [false, 0], [false, 0]].slice(0, count));
		}
	});
	it('reads and changes the data of a chart Word inserted', () => {
		const doc = new DocDocument(graph), [object] = doc.objects;
		expect(object!.chart).toStrictEqual({
			type: 'column', title: undefined, categories: ['1st Qtr', '2nd Qtr', '3rd Qtr', '4th Qtr'],
			series: [
				{ name: 'East', values: [20.4, 27.4, 90, 20.4] }, { name: 'West', values: [30.6, 38.6, 34.6, 31.6] }, { name: 'North', values: [45.9, 46.9, 45, 43.9] },
			],
		});
		const series = [1, 2, 3, 4].map((n) => ({ name: `S${n}`, values: [n, undefined] }));
		object!.setChart({ title: 'Sales é', categories: ['a', 'b'], series });
		expect(reopen(doc).objects[0]!.chart).toMatchObject({ title: 'Sales é', categories: ['a', 'b'], series });
		object!.setChart({ title: null, series: series.slice(0, 1) });
		expect(reopen(doc).objects[0]!.chart).toMatchObject({ title: undefined, categories: ['a', 'b'], series: series.slice(0, 1) });
	});

	it('creates charts, also under a password', () => {
		const doc = createDoc();
		const data = { categories: ['x', 'y'], series: [{ name: 'One', values: [1, 2] }, { name: 'Two', values: [3.5, undefined] }] };
		const types = ['column', 'bar', 'line', 'area', 'pie'] as const;
		for (const type of types) doc.addChart(0, { type, title: type, ...data });
		const expected = [...types].reverse().map((type) => ({ type, title: type, ...data }));
		expect(reopen(doc).objects.map((o) => o.chart)).toStrictEqual(expected);
		expect(parseDoc(doc.serialize({ password: 'p' }), { password: 'p' }).objects.map((o) => o.chart)).toStrictEqual(expected);
	});

	it('draws the picture of a chart from its data', () => {
		const drawn = (doc: DocDocument) => {
			const { blip, ...size } = reopen(doc).objects[0]!.preview!;
			expect(blip!.format).toBe('emf');
			const bytes = blip!.data!, view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
			const texts: string[] = [];
			let at = 0, records = 0;
			for (; at < bytes.length; at += view.getUint32(at + 4, true), records++) {
				if (view.getUint32(at, true) !== 84) continue; // EMR_EXTTEXTOUTW
				const from = at + view.getUint32(at + 48, true);
				texts.push(Array.from({ length: view.getUint32(at + 44, true) }, (_, i) => String.fromCharCode(view.getUint16(from + i * 2, true))).join(''));
			}
			expect([at, records]).toStrictEqual([view.getUint32(48, true), view.getUint32(52, true)]);
			return { texts, size: [size.widthTwips, size.heightTwips] };
		};
		const doc = createDoc();
		const chart = doc.addChart(0, { type: 'column', title: 'Sales', categories: ['North', 'South'], series: [{ name: 'May', values: [3, 9] }], widthTwips: 5000, heightTwips: 3000 });
		const first = drawn(doc);
		expect(first.size).toStrictEqual([5000, 3000]);
		expect(first.texts).toEqual(expect.arrayContaining(['Sales', 'North', 'South', 'May', '0', '10']));
		chart.setChart({ title: null, series: [{ name: 'June', values: [300, 900] }] });
		const second = drawn(doc);
		expect(second.size).toStrictEqual([5000, 3000]);
		expect(second.texts).toEqual(expect.arrayContaining(['June', '1000']));
		expect(second.texts).not.toContain('Sales');
		// A chart Graph made, and a caller's own picture.
		const word = new DocDocument(graph), size = word.objects[0]!.preview!;
		word.objects[0]!.setChart({ title: 'Changed' });
		expect(drawn(word)).toMatchObject({ texts: expect.arrayContaining(['Changed']) as string[], size: [size.widthTwips, size.heightTwips] });
		word.objects[0]!.setPreview(picture);
		expect(reopen(word).objects[0]!.preview!.blip!.format).toBe('png');
	});

	it('refuses data a chart cannot hold', () => {
		const good = { type: 'line' as const, categories: ['x'], series: [{ name: 'a', values: [1] }] };
		expectRefused(graph, (d) => d.addChart(0, { ...good, categories: [] }), 'invalid-chart');
		expectRefused(graph, (d) => d.addChart(0, { ...good, series: [{ name: 'a', values: [1, 2] }] }), 'invalid-chart');
		expectRefused(graph, (d) => d.objects[0]!.setChart({ series: [{ name: 'a', values: [Number.NaN] }] }), 'invalid-chart');
	});
});

describe('zlibCompress', () => {
	it('writes data that inflates to the input, and shrinks what repeats', () => {
		const inputs = [0, 1, 3, 300, 65_535, 65_536, 140_001].flatMap((n) => [
			new Uint8Array(n), new Uint8Array(n).map((_, i) => i >> 4), new Uint8Array(n).map((_, i) => Math.imul(i, 0x9e3779b1) >>> 24),
		]);
		for (const input of inputs) expect(Buffer.compare(inflateSync(zlibCompress(input)), Buffer.from(input))).toBe(0);
		expect(zlibCompress(new Uint8Array(140_001)).length).toBeLessThan(2000);
	});
});
