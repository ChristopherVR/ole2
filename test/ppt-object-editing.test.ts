import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { buildOle2, parseOle2, parseXls, UnsupportedOle2EditError } from '../src/index.js';
import { PptDocument, type PptObject } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf, walk } from '../src/ppt/edit/record-node.js';
import { buildPackageStorage } from '../src/ppt/writer/ole-writer.js';
import { describeSlide, expectRefusal, fixture, reopen } from './ppt-editing-helpers.js';

const objects = () => new PptDocument(fixture('ppt/objects.ppt'), { ooxmlMirror: 'discard' });
const png = new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-a.png', import.meta.url)));
const text = (value: string) => new TextEncoder().encode(value);
const info = ({ kind, progId, typeName, showAsIcon, path }: PptObject) => ({ kind, progId, typeName, showAsIcon, path });
const plain = (data: Uint8Array | undefined) => data && new TextDecoder().decode(data);
const bounds = { x: 400, y: 2400, width: 1200, height: 800 };
/** The start of an OOXML workbook as far as class detection is concerned. */
const xlsx = Uint8Array.from([...[0x50, 0x4b, 3, 4], ...text('....xl/workbook.xml....')]);
/** Records that describe or store objects, and those that name one. */
function stored(document: PptDocument) {
	const pkg = new PptPackage(document.serialize());
	const live = [...new Set([...pkg.directory.keys()])].map((id) => pkg.object(id));
	const root = live.find((node) => node.type === 0x03e8)!;
	return {
		listed: (childOf(root, 0x0409)?.children ?? []).filter((node) => node.children && node.type !== 0x0fd7).length,
		storages: live.filter((node) => node.type === 0x1011).length,
		sounds: (childOf(root, 0x07e4)?.children ?? []).filter((node) => node.type === 0x07e6).length,
	};
}
const wave = (samples: number): Uint8Array => {
	const data = new Uint8Array(44 + samples);
	const view = new DataView(data.buffer);
	data.set(text('RIFF'), 0);
	view.setUint32(4, 36 + samples, true);
	data.set(text('WAVEfmt '), 8);
	for (const [at, value] of [[16, 16], [20, 0x10001], [24, 8000], [28, 8000], [32, 0x80001], [40, samples]] as const) view.setUint32(at, value, true);
	data.set(text('data'), 36);
	return data;
};

describe('PPT embedded objects and media', () => {
	it('lists objects that PowerPoint stored, with their files', () => {
		const document = objects();
		const [file] = document.slides[0]!.objects;
		expect(info(file!)).toEqual({ kind: 'embedded', progId: 'Package', typeName: 'Packager Shell Object', showAsIcon: true, path: undefined });
		expect(file!.shape.name).toBe('File');
		expect(file!.shape.object).toBe(file);
		expect(file!.file).toMatchObject({ type: 'file', name: 'note.txt' });
		expect(plain(file!.file?.data)).toBe('Packaged text');
		const [sound, link] = document.slides[1]!.objects;
		expect(sound!.kind).toBe('sound');
		expect(sound!.file).toMatchObject({ type: 'wave' });
		expect(sound!.file!.data).toHaveLength(4044);
		expect([link!.kind, link!.path, link!.file]).toEqual(['linkedSound', 'C:\\media\\tone.wav', undefined]);
		expect(document.slides[2]!.objects).toEqual([]);
		expect(document.slides[2]!.shapes[0]!.object).toBeUndefined();
	});

	it('replaces a packaged file, a sound and a link and keeps everything else', () => {
		const document = objects();
		const others = JSON.stringify([describeSlide(document.slides[2]!), document.slides[2]!.animations]);
		document.slides[0]!.objects[0]!.replace(text('new'), { name: 'über.txt', preview: png });
		document.slides[1]!.objects[0]!.replace(wave(800), { name: 'short.wav' });
		document.slides[1]!.objects[1]!.path = 'D:\\other.wav';
		const saved = reopen(document);
		expect(saved.slides[0]!.objects[0]!.file).toMatchObject({ name: 'über.txt' });
		expect(plain(saved.slides[0]!.objects[0]!.file?.data)).toBe('new');
		expect(saved.pictures[saved.slides[0]!.shapes[0]!.pictureIndex! - 1]!.image?.data).toEqual(png);
		expect(saved.slides[1]!.objects[0]!.file).toEqual({ type: 'wave', name: 'short.wav', data: wave(800) });
		expect(saved.slides[1]!.objects[1]!.path).toBe('D:\\other.wav');
		expect(JSON.stringify([describeSlide(saved.slides[2]!), saved.slides[2]!.animations])).toBe(others);
		const root = new PptPackage(document.serialize()).object(1);
		const length = [...walk(root)].find(({ node }) => node.type === 0x1013)!.node.data!;
		expect(new DataView(length.buffer, length.byteOffset).getUint32(4, true)).toBe(100);
	});

	it('refuses replacements that do not fit the object', () => {
		const document = objects();
		const [sound, link] = document.slides[1]!.objects;
		expectRefusal(document, () => sound!.replace(text('no sound')), /WAV file/);
		expectRefusal(document, () => link!.replace(wave(10)), /no embedded file/);
		expectRefusal(document, () => (sound!.path = 'x'), /not linked to a file/);
		expectRefusal(document, () => document.slides[0]!.objects[0]!.replace(new Uint8Array()), /nonempty/);
		expectRefusal(document, () => document.slides[0]!.objects[0]!.replace(text('a'), { name: '' }), /File name/);
		const strict = new PptDocument(fixture('ppt/objects.ppt'));
		expectRefusal(strict, () => strict.slides[1]!.objects[0]!.replace(wave(10)), /OOXML/);
	});

	it('gives a duplicated slide objects of its own', () => {
		const document = objects();
		document.slides[0]!.duplicate();
		document.slides[2]!.duplicate();
		expect(stored(document)).toEqual({ listed: 6, storages: 2, sounds: 1 });
		document.slides[1]!.objects[0]!.replace(text('copy'));
		document.slides[3]!.objects[0]!.replace(wave(80));
		expect(stored(document).sounds).toBe(2);
		const saved = reopen(document);
		expect(saved.slides.slice(0, 2).map((slide) => plain(slide.objects[0]!.file?.data))).toEqual(['Packaged text', 'copy']);
		expect(saved.slides.slice(2, 4).map((slide) => slide.objects[0]!.file?.data.length)).toEqual([4044, 124]);
	});

	it('removes an object with its shape or slide', () => {
		const document = objects();
		document.slides[1]!.duplicate();
		document.slides[1]!.shapes.find((shape) => shape.name === 'Sound')!.delete();
		expect(stored(document)).toEqual({ listed: 4, storages: 1, sounds: 1 });
		document.slides[2]!.delete();
		expect(stored(document)).toEqual({ listed: 2, storages: 1, sounds: 0 });
		document.slides[0]!.objects[0]!.shape.delete();
		// The data itself stays in the save history until the file is compacted.
		document.compact();
		expect(stored(document)).toEqual({ listed: 1, storages: 0, sounds: 0 });
		expect(Buffer.from(document.serialize()).includes('Packaged text')).toBe(false);
		expect(reopen(document).slides[1]!.objects.map((item) => item.kind)).toEqual(['linkedSound']);
	});

	it('embeds Office files for their own application and other files as packages', () => {
		const document = objects();
		const slide = document.addSlide();
		const workbook = fixture('xls/workbook-editing.xls');
		slide.addObject({ data: xlsx, preview: png, bounds, name: 'xlsx' });
		slide.addObject({ data: workbook, preview: png, bounds, name: 'xls' });
		slide.addObject({ data: workbook, chart: true, preview: png, bounds, name: 'chart' });
		slide.addObject({ data: xlsx, fileName: 'a.xlsx', preview: png, bounds, name: 'pack', showAsIcon: true });
		const saved = reopen(document);
		const added = saved.slides.at(-1)!;
		expect(added.objects.map((item) => [item.shape.name, item.progId, item.showAsIcon, item.file?.type, item.file?.name])).toEqual([
			['xlsx', 'Excel.Sheet.12', false, 'zip', undefined],
			['xls', 'Excel.Sheet.8', false, 'compound', undefined],
			['chart', 'Excel.Chart.8', false, 'compound', undefined],
			['pack', 'Package', true, 'zip', 'a.xlsx'],
		]);
		expect(added.objects[0]!.file!.data).toEqual(xlsx);
		expect(saved.pictures[added.objects[0]!.shape.pictureIndex! - 1]!.image?.data).toEqual(png);
		expect(added.objects[0]!.shape.bounds).toMatchObject(bounds);
		expectRefusal(document, () => slide.addObject({ data: xlsx, chart: true, preview: png, bounds }), /binary Excel workbook/);
		expectRefusal(document, () => slide.addObject({ data: xlsx, preview: text('x'), bounds }), /picture|image/i);
	});

	it('edits the workbook of a chart and refuses another application', () => {
		const document = objects();
		const slide = document.addSlide();
		slide.addObject({ data: fixture('xls/workbook-editing.xls'), chart: true, preview: png, bounds });
		const chart = slide.objects[0]!;
		const workbook = parseXls(chart.file!.data);
		const cell = workbook.sheets.flatMap((sheet) => sheet.cells).find((item) => typeof item.value === 'number')!;
		const { row, col } = cell;
		cell.value = 4242;
		chart.replace(new Uint8Array(workbook.serialize()));
		const after = reopen(document).slides.at(-1)!.objects[0]!;
		expect(after.progId).toBe('Excel.Chart.8');
		expect(parseXls(after.file!.data).sheets.flatMap((sheet) => sheet.cells).some((item) => item.row === row && item.col === col && item.value === 4242)).toBe(true);
		const root = parseOle2(after.file!.data).entries.find((entry) => entry.type === 5)!;
		expect([...root.clsid.subarray(0, 4)]).toEqual([0x21, 8, 2, 0]);
		const other = new Uint8Array(buildOle2(new Map([['WordDocument', new Uint8Array(4096)]])));
		expectRefusal(document, () => chart.replace(other), /same application/);
		expectRefusal(document, () => chart.replace(xlsx), /binary compound file/);
	});

	it('reports a damaged object instead of returning wrong data', () => {
		const bytes = fixture('ppt/objects.ppt');
		const pkg = new PptPackage(bytes);
		const id = [...pkg.directory.keys()].find((item) => pkg.object(item).type === 0x1011)!;
		const node = structuredClone(pkg.object(id));
		node.data!.fill(0xff, 12, 40);
		const document = new PptDocument(pkg.commit(new Map([[id, node]])), { ooxmlMirror: 'discard' });
		const object = document.slides[0]!.objects[0]!;
		expect(() => object.file).toThrow(UnsupportedOle2EditError);
		expectRefusal(document, () => object.replace(text('a')), /damaged/);
		object.shape.delete();
		expect(reopen(document).slides[0]!.objects).toEqual([]);
	});

	it('names the streams of a package as the packager expects them', () => {
		const names = parseOle2(buildPackageStorage('a.txt', 'a.txt', text('a'))).entries.map((entry) => entry.name);
		expect(names).toEqual(expect.arrayContaining(['\u0001CompObj', '\u0001Ole10Native']));
	});
});
