import { readFileSync } from 'node:fs';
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
		expect(grouped!.bounds).toBeUndefined();
		expect(sheet!.snapshot.unsupported).toEqual(['shapes and form controls']);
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
		refuses(document, () => sheet!.pictures[3]!.place({ row: 1 }), 'object-in-group');
		refuses(document, () => sheet!.pictures[3]!.remove(), 'object-in-group');
		refuses(document, () => document.sheets[2]!.insertPicture(png, { row: 0, col: 0 }), 'sheet-not-supported');
	});
});
