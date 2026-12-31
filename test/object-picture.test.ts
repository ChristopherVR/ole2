import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, createPpt, createPub, createXls, DocDocument, drawObjectPicture, PptDocument, PubDocument, XlsDocument } from '../src/index.js';
import { recordsOf, streamOf } from '../src/xls-objects.js';
import { read, sizeOf, texts } from './helpers/emf.js';
import { bmpImage } from './helpers/images.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`fixtures/${name}`, import.meta.url)));
const isEmf = (data: Uint8Array | undefined) => data?.[0] === 1 && data[40] === 0x20 && data[41] === 0x45;
function book(fill: (document: XlsDocument) => void): Uint8Array {
	const document = createXls();
	fill(document);
	return document.serialize();
}
const table = book((document) => {
	const sheet = document.sheets[0]!;
	sheet.setCells([
		{ row: 3, col: 2, value: 'Item' },
		{ row: 3, col: 3, value: 'Amount' },
		{ row: 4, col: 2, value: 'Alpha' },
		{ row: 4, col: 3, value: 1234.5 },
		{ row: 5, col: 2, value: true },
		{ row: 5, col: 3, value: 123456789012 },
	]);
	sheet.cell(4, 3).setStyle({ numFmt: '#,##0.00' });
	sheet.cell(5, 3).setStyle({ numFmt: '0.00' });
	sheet.cell(3, 2).setStyle({ fill: { pattern: 'solid', fg: { rgb: 'FFCC99' } }, border: { bottom: { style: 'thin', color: { rgb: '0000FF' } } } });
});

describe('pictures of embedded files', () => {
	it('shows the used cells of a workbook in their formats', () => {
		const picture = drawObjectPicture({ data: table });
		// The empty rows and columns before the first cell are not shown.
		expect(sizeOf(picture).width).toBeCloseTo(2 * 48 + 0.75, 0);
		expect(sizeOf(picture).height).toBeLessThan(3 * 16);
		expect(texts(picture).filter((text) => !text.startsWith('#'))).toEqual(['Item', 'Amount', 'Alpha', '1,234.50', 'TRUE']);
		// A number that does not fit is not cut off.
		expect(texts(picture).at(-1)).toMatch(/^#+$/);
		const items = read(picture);
		expect(items.some(({ type, rgb }) => type === 39 && rgb === 'FFCC99')).toBe(true);
		const at = (text: string) => items.find((item) => item.text === text)!.at!;
		expect(at('Item')[0]).toBeLessThan(5);
		expect(at('1,234.50')[0]).toBeGreaterThan(48);
		expect(at('Alpha')[1]).toBeCloseTo(at('1,234.50')[1], 1);
	});
	it('keeps the proportions of the cells in a frame of another shape', () => {
		const { width, height } = sizeOf(drawObjectPicture({ data: table }, { width: 300, height: 300 }));
		expect(width / height).toBeCloseTo(1, 1);
	});
	it('shows ten rows of a workbook without cells', () => {
		const { width } = sizeOf(drawObjectPicture({ data: createXls().serialize() }));
		expect(width).toBeCloseTo(7 * 48 + 0.75, 0);
	});
	it('wraps, merges, turns and spills text', () => {
		const picture = drawObjectPicture({
			data: book((document) => {
				const sheet = document.sheets[0]!;
				sheet.setCells([
					{ row: 0, col: 0, value: 'several words in one cell' },
					{ row: 1, col: 0, value: 'text over the next cells' },
					{ row: 2, col: 0, value: 'up' },
					{ row: 3, col: 2, value: 'end' },
				]);
				sheet.cell(0, 0).setStyle({ alignment: { wrap: true } });
				sheet.cell(2, 0).setStyle({ alignment: { rotation: 45 } });
			}),
		});
		expect(texts(picture)).toContain('text over the next cells');
		expect(texts(picture)).toContain('up');
		expect(texts(picture)).not.toContain('several words in one cell');
	});
	it('lays out a chart no newer Excel saved for the resolution of the screen', () => {
		const data = book((document) => {
			const sheet = document.sheets[0]!;
			sheet.setCells([5, 2, 7].flatMap((value, row) => [{ row, col: 0, value: `Branch ${row}` }, { row, col: 1, value }]));
			sheet.insertChart({ type: 'column', series: [{ values: 'Sheet1!$B$1:$B$3', categories: 'Sheet1!$A$1:$A$3' }] }, { row: 5, col: 0 });
		});
		for (const chart of [true, false]) {
			const drawn = (dpi?: number) => Buffer.from(drawObjectPicture({ data, chart, dpi }, { width: 360, height: 240 })).toString('base64');
			expect(drawn(96)).toBe(drawn());
			expect(drawn(192)).not.toBe(drawn());
			expect(drawn(144)).toBe(drawn(192));
		}
		for (const dpi of [0, 47, 961, NaN]) expect(() => drawObjectPicture({ data, dpi })).toThrow(RangeError);
	});
	it('draws the charts, shapes and bitmaps on a sheet, and a chart sheet', () => {
		const chart = { type: 'column', title: 'On the sheet', series: [{ values: 'Sheet1!$A$1:$A$3' }] } as const;
		const cells = [5, 2, 7].map((value, row) => ({ row, col: 0, value }));
		const drawn = drawObjectPicture({
			data: book(({ sheets: [sheet] }) => {
				sheet!.setCells(cells);
				sheet!.insertChart(chart, { row: 5, col: 1, width: 200, height: 120 });
				sheet!.insertPicture(bmpImage(8, 8), { row: 0, col: 2, width: 20, height: 20 });
				sheet!.insertShape('ellipse', { row: 0, col: 4, width: 40, height: 20 });
			}),
		});
		expect(texts(drawn)).toContain('On the sheet');
		const items = read(drawn);
		expect(items.some(({ type }) => type === 81)).toBe(true);
		expect(items.some(({ type, points }) => type === 3 && points!.length >= 60)).toBe(true);
		const sheet = drawObjectPicture({
			data: book((document) => {
				document.sheets[0]!.setCells(cells);
				document.addChartSheet('Chart', chart, 0);
			}),
			chart: true,
		}, { width: 300, height: 200 });
		expect(sizeOf(sheet).width).toBeCloseTo(300, 0);
		expect(texts(sheet)).toContain('On the sheet');
	});
	it('draws the chart of Microsoft Graph', () => {
		const [object] = new DocDocument(fixture('doc/objects-graph.doc')).objects;
		expect(texts(drawObjectPicture({ data: object!.file!.data })).length).toBeGreaterThan(3);
	});
	it('draws an icon with the name for other files', () => {
		expect(texts(drawObjectPicture({ data: Uint8Array.of(1), fileName: 'notes.txt' }))).toEqual(['notes.txt']);
		expect(texts(drawObjectPicture({ path: 'C:\\Files\\list.xlsx' }))).toEqual(['list.xlsx']);
		expect(texts(drawObjectPicture({ data: table, icon: true })).join(' ')).toBe('Microsoft Excel 97-2003 Worksheet');
		expect(texts(drawObjectPicture({ data: table, icon: true, caption: 'Prices' }))).toEqual(['Prices']);
		expect(texts(drawObjectPicture({ data: Uint8Array.of(1, 2), progId: 'Acme.Part' }))).toEqual(['Acme.Part']);
		const long = texts(drawObjectPicture({ data: Uint8Array.of(1), fileName: `${'long name '.repeat(30)}.txt` }));
		expect(long).toHaveLength(3);
		expect(long.at(-1)).toMatch(/\.\.\.$/);
	});
	it('has a sign of its own for the common kinds of files', () => {
		const icon = (name: string) => JSON.stringify(read(drawObjectPicture({ data: Uint8Array.of(1), fileName: name, caption: 'x' })));
		const names = ['a.xlsx', 'a.docx', 'a.pptx', 'a.vsd', 'a.pdf', 'a.txt', 'a.png', 'a.zip', 'a.mp3', 'a.mp4', 'a.html', 'a.eml', 'a.json', 'a.accdb', 'a.exe', 'a.bin'];
		expect(new Set(names.map(icon)).size).toBe(names.length);
		expect(icon('B.JPEG')).toBe(icon('a.png'));
		expect(icon('noextension')).toBe(icon('a.bin'));
		// A folder with a dot in its name is not a file type.
		expect(texts(drawObjectPicture({ path: 'C:\\a.zip\\file' }))).toEqual(['file']);
	});
	it('draws an icon for files that are damaged', () => {
		const damaged = table.slice(0, 1200);
		expect(isEmf(drawObjectPicture({ data: damaged }))).toBe(true);
		expect(isEmf(drawObjectPicture({ data: Uint8Array.of(0x50, 0x4b, 3, 4) }))).toBe(true);
		const broken = table.slice();
		for (let at = 600; at < broken.length; at += 97) broken[at]! ^= 0x55;
		expect(isEmf(drawObjectPicture({ data: broken }))).toBe(true);
	});
});

describe('objects added without a preview', () => {
	const bounds = { x: 100, y: 100, width: 800, height: 400 };
	it('gets a picture in Word', () => {
		const document = createDoc({ text: 'x' });
		document.addObject(0, { data: table });
		document.addObject(0, { data: Uint8Array.of(1), fileName: 'a.bin' });
		const [icon, cells] = new DocDocument(document.serialize()).objects;
		expect(texts(icon!.preview!.blip!.data)).toEqual(['a.bin']);
		expect(texts(cells!.preview!.blip!.data)).toContain('1,234.50');
	});
	it('gets a picture in PowerPoint', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addObject({ data: table, bounds });
		slide.addObject({ path: 'C:\\Files\\list.xls', bounds });
		const saved = new PptDocument(document.serialize());
		const pictures = saved.slides[0]!.objects.map(({ shape }) => saved.pictures[shape.pictureIndex! - 1]!.image!.data);
		expect(pictures.map((data) => texts(data)[0])).toEqual(['Item', 'list.xls']);
	});
	it('gets a picture in Excel, also of the cells a camera looks at', () => {
		const document = new XlsDocument(table);
		const [sheet] = document.sheets;
		sheet!.insertOleObject({ data: table, row: 10, col: 1 });
		sheet!.insertOleObject({ range: 'Sheet1!$C$4:$C$5', row: 20, col: 1 });
		sheet!.insertOleObject({ path: 'C:\\Files\\list.xls', row: 30, col: 1 });
		const objects = new XlsDocument(document.serialize()).sheets[0]!.oleObjects;
		expect(texts(objects[0]!.preview!)).toContain('1,234.50');
		expect(texts(objects[1]!.preview!)).toEqual(['Item', 'Alpha']);
		expect(texts(objects[2]!.preview!)).toEqual(['list.xls']);
		// Excel stops when it prints a camera picture whose shape claims to be an OLE object.
		const drawing = recordsOf(streamOf(document), 0).filter(({ op }) => op === 0x5d).map(({ data }) => data[8]! | (data[9]! << 8));
		expect(drawing[1]).toBe(0x6011);
	});
	it('gets a picture in Publisher', () => {
		const document = createPub();
		document.pages[0]!.addObject({ x: 20, y: 20, width: 100, height: 60, data: table });
		const [shape] = new PubDocument(document.serialize()).pages[0]!.shapes;
		expect(texts(shape!.picture!.data)).toContain('1,234.50');
	});
});
