import { readFileSync } from 'node:fs';
import samples from './fixtures/pictures/pictures.json' with { type: 'json' };
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument } from '../src/index.js';
import { bmpImage, emfImage, wmfImage } from './helpers/images.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const file = (path: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url)));
const load = (): XlsDocument => parseXls(file('xls/workbook-objects.xls'));
const png = file('doc/objects-input-a.png');
const jpg = file('doc/objects-input-b.jpg');

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	const { revision, workbook } = document;
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect(document.revision).toBe(revision);
	expect(document.workbook).toEqual(workbook);
}

/** Records of the stream joined into one text, to look for image bytes. */
const holds = (document: XlsDocument, image: Uint8Array): boolean =>
	Buffer.from(document.getStream('Workbook')!).includes(image.subarray(image.length - 60));

describe('XLS pictures', () => {
	it('reads pictures with their position, labels, crop and image', () => {
		const [, sheet] = load().sheets;
		expect(sheet!.pictures.map((item) => [item.name, item.format, item.snapshot.grouped])).toEqual([
			['First', 'png', false],
			['Cropped', 'jpeg', false],
			['Same image', 'png', false],
			['In group', 'jpeg', true],
		]);
		const [first, cropped, same, grouped] = sheet!.pictures;
		expect(first!.description).toBe('Two colours 日本');
		expect(first!.mime).toBe('image/png');
		expect(first!.data).toEqual(png);
		expect(cropped!.data).toEqual(jpg);
		expect(first!.snapshot).toMatchObject({ widthPx: 64, heightPx: 48, hidden: false });
		expect(same!.snapshot.uid).toBe(first!.snapshot.uid);
		expect(sheet!.pictures.map((item) => item.anchor?.placement)).toEqual([
			'move',
			'moveAndSize',
			'free',
			undefined,
		]);
		// Excel drew it at 60, 30 with 120 x 80 points.
		const { left, top, width, height } = first!.bounds!;
		expect([left, top, width, height].map(Math.round)).toEqual([60, 30, 120, 80]);
		expect(cropped!.snapshot.crop!.left).toBeCloseTo(1 / 6, 3);
		expect(cropped!.snapshot.crop!.bottom).toBeCloseTo(0.5, 3);
		const inGroup = grouped!.bounds!;
		expect([inGroup.left, inGroup.top, inGroup.width, inGroup.height].map(Math.round)).toEqual([260, 150, 60, 30]);
		expect(sheet!.snapshot.unsupported).toEqual([]);
	});

	it('inserts every supported format into a new workbook', () => {
		const document = createXls({ sheets: ['One', 'Two'] });
		const [one, two] = document.sheets;
		const images = [png, jpg, bmpImage(40, 20), emfImage(), wmfImage()];
		images.forEach((image, i) => one!.insertPicture(image, { row: i * 10, col: 1 }));
		const again = two!.insertPicture(png, { row: 0, col: 0, name: 'Logo', description: 'Alt' });
		expect(again.id).toBe(1);
		const saved = reopen(document);
		expect(saved.sheets[0]!.pictures.map((item) => item.data)).toEqual(images);
		expect(saved.sheets[0]!.pictures.map((item) => item.name)).toEqual(
			images.map((_, i) => `Picture ${i + 1}`),
		);
		const sizes = saved.sheets[0]!.pictures.map(({ bounds }) => [
			Math.round(bounds!.width),
			Math.round(bounds!.height),
		]);
		// 96 dpi bitmaps, a 50.8 x 25.4 mm EMF and a 1 x 0.5 inch WMF.
		expect(sizes).toEqual([[48, 36], [60, 30], [30, 15], [144, 72], [72, 36]]);
		expect(saved.sheets[1]!.pictures[0]!.snapshot).toMatchObject({ name: 'Logo', description: 'Alt' });
		expect(saved.sheets[0]!.snapshot.unsupported).toEqual([]);
	});

	it('moves, resizes, relabels, replaces and removes pictures', () => {
		const document = load();
		const sheet = document.sheets[1]!;
		const [first, cropped, same, grouped] = sheet.pictures;
		first!.place({ row: 20, col: 2, offsetX: 6, offsetY: 5 });
		expect(first!.anchor!.from).toMatchObject({ row: 20, col: 2 });
		expect(Math.round(first!.bounds!.width)).toBe(120);
		const corner = first!.anchor!.from;
		first!.place({ width: 30, placement: 'free' });
		expect(first!.anchor).toMatchObject({ from: corner, placement: 'free' });
		expect([first!.bounds!.width, first!.bounds!.height].map(Math.round)).toEqual([30, 80]);
		first!.place({ to: { row: 22, col: 4 } });
		expect(first!.anchor!.to).toEqual({ row: 22, col: 4, x: 0, y: 0 });
		first!.name = 'Moved';
		first!.description = '';
		expect([first!.name, first!.description]).toEqual(['Moved', undefined]);
		cropped!.replace(bmpImage(8, 8));
		expect(cropped!.snapshot).toMatchObject({ name: 'Cropped', format: 'bmp', widthPx: 8 });
		expect(cropped!.snapshot.crop).toBeUndefined();
		grouped!.replace(png);
		expect(grouped!.data).toEqual(png);
		// Nothing shows the JPEG any more, so its data is gone.
		expect(holds(document, jpg)).toBe(false);
		first!.remove();
		expect(holds(document, png)).toBe(true);
		const saved = reopen(document).sheets[1]!;
		expect(saved.pictures.map((item) => item.name)).toEqual(['Cropped', 'Same image', 'In group']);
		expect(saved.comments).toHaveLength(1);
		expect(() => first!.name).toThrow('picture-not-found');
		same!.remove();
		expect(sheet.pictures).toHaveLength(2);
	});

	it('keeps comments, charts and shapes next to picture edits', () => {
		const document = load();
		const [, pictures, , charts] = document.sheets;
		const picture = pictures!.insertPicture(jpg, { row: 40, col: 0 });
		pictures!.setComment(1, 1, { text: 'later' });
		pictures!.removeComment(19, 0);
		picture.place({ row: 41 });
		const chart = document.sheets.find((sheet) => sheet.name === 'Charts')!;
		chart.insertPicture(png, { row: 60, col: 0 });
		expect(charts!.index).toBe(3);
		const saved = reopen(document);
		expect(saved.sheets[1]!.comments.map((item) => item.text)).toEqual(['later']);
		expect(saved.sheets[1]!.pictures.at(-1)!.data).toEqual(jpg);
		expect(saved.sheets[chart.index]!.pictures).toHaveLength(1);
	});

	it('refuses what it cannot place or read', () => {
		const document = load();
		const [data, sheet] = document.sheets;
		refuses(document, () => data!.insertPicture(new Uint8Array([1, 2, 3]), { row: 0, col: 0 }), 'picture-format-not-supported');
		refuses(document, () => data!.insertPicture(png, { row: 65536, col: 0 }), 'invalid-cell-coordinate');
		refuses(document, () => data!.insertPicture(png, { row: 0, col: 255, width: 4000 }), 'object-outside-sheet');
		refuses(document, () => data!.insertPicture(png, { row: 0, col: 0, width: -1 }), 'invalid-placement');
		refuses(document, () => data!.insertPicture(png, { row: 5, col: 5, to: { row: 4, col: 6 } }), 'invalid-placement');
		refuses(document, () => sheet!.pictures[3]!.place({ placement: 'free' }), 'object-in-group');
		refuses(document, () => sheet!.pictures[0]!.adjust({ brightness: 2 }), 'invalid-shape-format');
		refuses(document, () => sheet!.pictures[0]!.adjust({ crop: { left: 0.6, right: 0.5 } }), 'invalid-shape-format');
		refuses(document, () => data!.insertPicture({ link: 'C:\\a.png' }, { row: 0, col: 0 }), 'linked-picture-needs-size');
		refuses(document, () => document.sheets[2]!.insertPicture(png, { row: 0, col: 0 }), 'sheet-not-supported');
	});

	it('moves and removes a picture inside a group', () => {
		const document = load();
		const sheet = document.sheets[1]!;
		const picture = sheet.pictures[3]!;
		const group = sheet.shapes.find((shape) => shape.kind === 'group')!;
		expect(group.snapshot.members).toContain(picture.id);
		picture.place({ row: 1, col: 1 });
		expect(picture.bounds!.left).toBeCloseTo(48, 1);
		// The group reaches around the picture at its new place.
		expect(group.bounds!.left).toBeCloseTo(48, 1);
		picture.remove();
		expect(group.snapshot.members).toHaveLength(1);
		expect(holds(document, jpg)).toBe(true);
		sheet.shapes.find((shape) => shape.name === 'Box')!.remove();
		expect(sheet.shapes).toHaveLength(0);
		reopen(document);
	});

	it('crops, turns and recolours pictures and links them to files', () => {
		const document = createXls({ sheets: ['One'] });
		const sheet = document.sheets[0]!;
		const picture = sheet.insertPicture(png, {
			row: 1,
			col: 1,
			crop: { left: 0.25, bottom: 0.125 },
			rotation: 90,
			flipH: true,
			brightness: 0.5,
			contrast: 0.5,
			colorMode: 'grayscale',
			transparentColor: 'FF0000',
			line: { color: { rgb: '00FF00' }, width: 2 },
		});
		expect(picture.snapshot).toMatchObject({
			crop: { left: 0.25, top: 0, right: 0, bottom: 0.125 },
			rotation: 90,
			flipH: true,
			brightness: 0.5,
			contrast: 0.5,
			colorMode: 'grayscale',
			transparentColor: 'FF0000',
		});
		// Turning a picture keeps its centre and its size.
		expect(picture.bounds!.width).toBeCloseTo(48, 0);
		expect(picture.bounds!.height).toBeCloseTo(36, 0);
		picture.adjust({ colorMode: 'watermark', rotation: 0, transparentColor: null, flipH: false });
		expect(picture.snapshot).toMatchObject({ brightness: 0.7, contrast: -0.7 });
		expect(picture.snapshot.rotation).toBeUndefined();
		picture.adjust({ colorMode: 'automatic', brightness: 0, contrast: 0, crop: { left: 0, bottom: 0 } });
		expect(Object.keys(picture.snapshot)).not.toEqual(expect.arrayContaining(['crop']));
		const linked = sheet.insertPicture({ link: 'C:\\images\\a.png' }, { row: 9, col: 0, width: 50, height: 40 });
		const both = sheet.insertPicture({ link: 'https://example.com/a.png', data: jpg }, { row: 9, col: 4 });
		expect(linked.snapshot).toMatchObject({ link: 'C:\\images\\a.png' });
		expect(linked.data).toBeUndefined();
		expect(both.snapshot).toMatchObject({ link: 'https://example.com/a.png', format: 'jpeg' });
		expect(both.data).toEqual(jpg);
		linked.replace(png);
		expect(linked.snapshot.link).toBeUndefined();
		expect(linked.data).toEqual(png);
		reopen(document);
	});

	it('stores SVG files as EMF of the same size, and says why it cannot', () => {
		const svg = (body: string) => new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48">${body}</svg>`);
		const document = createXls(), sheet = document.sheets[0]!, picture = sheet.insertPicture(svg('<circle cx="20" cy="20" r="15"/>'), { row: 1, col: 1 });
		expect([picture.snapshot.format, Math.round(picture.bounds!.width), Math.round(picture.bounds!.height)]).toEqual(['emf', 72, 36]);
		reopen(document);
		refuses(document, () => sheet.insertPicture(svg('<g filter="url(#a)"/>'), { row: 1, col: 1 }), 'unsupported-picture: the SVG file has a filter');
	});

	it('converts GIF and TIFF files and sizes them for the screen that is asked for', () => {
		const file = (name: 'gif' | 'tiff-rgb-none'): Uint8Array => new Uint8Array(Buffer.from(samples[name].file, 'base64'));
		const document = createXls();
		const sheet = document.sheets[0]!;
		const natural = sheet.insertPicture(file('gif'), { row: 1, col: 1 });
		expect(natural.snapshot.format).toBe('png');
		expect(natural.bounds!.width).toBeCloseTo((samples.gif.width * 72) / 96, 0);
		expect(() => { document.screenDpi = 0; }).toThrow(RangeError);
		document.screenDpi = 144;
		sheet.setColumns(3, 3, { width: 30 });
		// Excel at 150 % shows both exactly 300 by 90 and 500 by 200 points large.
		const wide = sheet.insertPicture(file('tiff-rgb-none'), { row: 1, col: 2, offsetX: 10, width: 300, height: 90 });
		const large = sheet.insertPicture(file('tiff-rgb-none'), { row: 12, col: 0, width: 500, height: 200 });
		expect(wide.snapshot.anchor!.to).toMatchObject({ row: 8, col: 6 });
		expect(large.snapshot.anchor!.to).toMatchObject({ row: 28, col: 7 });
	});
});
