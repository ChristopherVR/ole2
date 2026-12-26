import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/index.js';
import { bitmapFile } from '../src/chart-picture/bitmap.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { paintChart } from '../src/chart-picture/index.js';
import { readMetafile } from '../src/chart-picture/metafile.js';
import { chartSource } from '../src/chart-picture/source.js';
import { read, texts, type Item } from './helpers/emf.js';

const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-chart-fill-pictures.xls', import.meta.url))));
const chartOf = (name: string) => document.sheets[0]!.charts.find(({ snapshot }) => snapshot.title?.text === name)!.snapshot;
const pictureOf = (name: string): Uint8Array => chartOf(name).plotArea!.fill.picture!.data;
function paint(name: string): Uint8Array {
	const canvas = new EmfCanvas(280, 210);
	paintChart(canvas, chartSource(document, chartOf(name)), 280, 210);
	return canvas.toBytes();
}
/** A metafile drawn on its own at 240 by 160 points. */
function play(data: Uint8Array): Item[] {
	const canvas = new EmfCanvas(240, 160);
	readMetafile(data)!.draw(canvas, { x: 0, y: 0, w: 240, h: 160 });
	return read(canvas.toBytes());
}
const boxOf = ({ points = [] }: Item): number[] => [0, 1].flatMap((i) => [Math.min(...points.map((point) => point[i]!)), Math.max(...points.map((point) => point[i]!))]).map(Math.round);
const count = (emf: Uint8Array, type: number): number => read(emf).filter((item) => item.type === type).length;

describe('fills of charts with pictures', () => {
	it('draws GIF and TIFF pictures as bitmaps', () => {
		for (const name of ['gif', 'tif']) {
			expect(bitmapFile(pictureOf(name))).toMatchObject({ width: 48, height: 32 });
			expect(count(paint(name), 81)).toBe(1);
		}
		// 48 pixels are 36 points: tiles fill the plot area.
		expect(count(paint('tilegif'), 81)).toBeGreaterThan(20);
	});
	it('reads GIF and TIFF files themselves', () => {
		// One red pixel.
		const gif = Uint8Array.from([0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 255, 0, 0, 0, 0, 0, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2, 2, 0x44, 1, 0, 0x3b]);
		expect([...bitmapFile(gif)!.pixels.subarray(0, 3)]).toEqual([0, 0, 255]);
		const tiff = Uint8Array.from([0x49, 0x49, 42, 0, 8, 0, 0, 0, 8, 0, ...[[256, 3, 1, 1], [257, 3, 1, 1], [258, 3, 1, 8], [259, 3, 1, 1], [262, 3, 1, 1], [273, 4, 1, 110], [278, 3, 1, 1], [279, 4, 1, 1]].flatMap(([tag, type, number, value]) => [tag! & 255, tag! >> 8, type!, 0, number!, 0, 0, 0, value! & 255, value! >> 8, 0, 0]), 0, 0, 0, 0, 77]);
		expect([...bitmapFile(tiff)!.pixels.subarray(0, 3)]).toEqual([77, 77, 77]);
	});
	it('plays an enhanced metafile', () => {
		const emf = pictureOf('emf');
		expect(readMetafile(emf)).toMatchObject({ rgb: 'F0FFF0' });
		const items = play(emf);
		expect(items.filter(({ text }) => text).map(({ text }) => text).join('')).toContain('Sample');
		expect(items.filter(({ type }) => type === 81)).toHaveLength(1);
		expect(items.filter(({ type, rgb }) => type === 39 && rgb).map(({ rgb }) => rgb)).toEqual(expect.arrayContaining(['F0FFF0', 'DC143C', 'FF8C00', '4169E1']));
	});
	it('plays a Windows metafile', () => {
		const items = play(pictureOf('wmf'));
		const boxes = items.filter(({ type }) => type === 3).map(boxOf);
		// The window of 1500 by 1000 units fills the picture: 0.16 points to the unit.
		expect(boxes).toEqual(expect.arrayContaining([[0, 240, 0, 160], [8, 104, 8, 72], [128, 232, 10, 72], [16, 112, 88, 144]]));
		expect(items.find(({ text }) => text)).toMatchObject({ text: 'Sample' });
	});
	it('stretches metafiles over the area or repeats them at their own size', () => {
		expect(texts(paint('emf'))).toContain('Sample');
		expect(count(paint('emf'), 81)).toBe(1);
		// 313 by 208 pixels are larger than the plot area.
		expect(readMetafile(pictureOf('tileemf'))!.width).toBeGreaterThan(180);
		expect(texts(paint('wmf'))).toContain('Sample');
	});
	it('refuses or shortens damaged metafiles', () => {
		let seed = 11;
		const random = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		for (const name of ['emf', 'wmf'])
			for (let round = 0; round < 400; round++) {
				const data = pictureOf(name).slice(0, round % 5 ? undefined : random(pictureOf(name).length));
				for (let i = 0; i < 1 + (round % 9) && data.length; i++) data[random(data.length)] = [0, 255, 127, 128, random(256)][random(5)]!;
				const drawing = readMetafile(data);
				const canvas = new EmfCanvas(240, 160);
				drawing?.draw(canvas, { x: 0, y: 0, w: 240, h: 160 });
				const { length } = canvas.toBytes();
				expect(length).toBeLessThan(3_000_000);
			}
	});
});
