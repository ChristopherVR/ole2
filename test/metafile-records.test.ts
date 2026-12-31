import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { EmfCanvas, type Point } from '../src/chart-picture/emf-canvas.js';
import { clipOf, combined, movedClip, type Clip } from '../src/chart-picture/metafile-clip.js';
import { bitmapAt } from '../src/chart-picture/metafile-dib.js';
import { operated, tableOfPen, usesBrush, usesGround, usesSource } from '../src/chart-picture/metafile-ground.js';
import { readMetafile } from '../src/chart-picture/metafile.js';
import { parseXls } from '../src/index.js';
import { read, sizeOf } from './helpers/emf.js';

const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-metafile-records.xls', import.meta.url))));
const pictureOf = (name: string): Uint8Array => document.sheets[0]!.charts.find(({ snapshot }) => snapshot.title?.text === name)!.snapshot.plotArea!.fill.picture!.data;
/** A metafile drawn on its own, a point to the pixel. */
function play(data: Uint8Array): Uint8Array {
	const canvas = new EmfCanvas(240, 160);
	readMetafile(data)!.draw(canvas, { x: 0, y: 0, w: 240, h: 160 });
	return canvas.toBytes();
}
/** Bitmaps of the output: where they lie in points, and their pixels as red, green, blue and opacity. */
function bitmaps(emf: Uint8Array): { type: number; box: number[]; at: (x: number, y: number) => number[] }[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	const { width, height } = sizeOf(emf);
	const window = [1, 1];
	const out: ReturnType<typeof bitmaps> = [];
	for (let at = 0; at + 8 <= emf.length; at += view.getUint32(at + 4, true)) {
		const type = view.getUint32(at, true);
		if (type === 9) window.splice(0, 2, view.getInt32(at + 8, true), view.getInt32(at + 12, true));
		if (type !== 81 && type !== 114) continue;
		const int = (place: number): number => view.getInt32(at + place, true);
		const [x, y, w, h] = [int(24) * (width / window[0]!), int(28) * (height / window[1]!), int(type === 81 ? 72 : 32) * (width / window[0]!), int(type === 81 ? 76 : 36) * (height / window[1]!)] as [number, number, number, number];
		const [header, bits] = [at + int(type === 81 ? 48 : 84), at + int(type === 81 ? 56 : 92)];
		const [columns, rows, bytes] = [view.getInt32(header + 4, true), view.getInt32(header + 8, true), view.getUint16(header + 14, true) / 8];
		out.push({
			type,
			box: [x, y, x + w, y + h].map(Math.round),
			at: (px, py) => {
				const from = bits + (rows - 1 - Math.floor(((py - y) / h) * rows)) * Math.ceil((columns * bytes) / 4) * 4 + Math.floor(((px - x) / w) * columns) * bytes;
				if (bytes === 1) return [2, 1, 0, 4].map((i) => (i === 4 ? 255 : emf[header + 40 + emf[from]! * 4 + i]!));
				const opacity = type === 114 ? emf[from + 3]! : 255;
				return [...[2, 1, 0].map((i) => (opacity ? Math.min(255, Math.round((emf[from + i]! * 255) / opacity)) : 0)), opacity];
			},
		});
	}
	return out;
}
const near = (actual: number[], expected: string, tolerance: number, what: string): void => {
	const [rgb, opacity] = expected.split('/') as [string, string | undefined];
	[...rgb.match(/../g)!.map((part) => Number.parseInt(part, 16)), Number(opacity ?? 255)].forEach((level, i) => expect(Math.abs(actual[i]! - level), `${what}: ${actual} instead of ${expected}`).toBeLessThanOrEqual(tolerance));
};
/** Whether a place lies inside a clip; outlines cut holes into each other. */
const seen = (clip: Clip, x: number, y: number): boolean =>
	!clip || clip.some((choice) => choice.every(({ points }) => points.reduce((inside, [ax, ay], i) => {
		const [bx, by] = points[(i + 1) % points.length]!;
		return ay > y !== by > y && x < ax + ((y - ay) / (by - ay)) * (bx - ax) ? !inside : inside;
	}, false)));
const box = (left: number, top: number, right: number, bottom: number): Point[] => [[left, top], [right, top], [right, bottom], [left, bottom]];

describe('raster operations of metafiles', () => {
	it('give the colours that Excel shows', () => {
		const laid = bitmaps(play(pictureOf('operations'))).filter(({ type }) => type === 114);
		expect(laid).toHaveLength(1);
		const { at } = laid[0]!;
		// What Excel 16 exported at the middle of each bar; the last column has nothing below it.
		const bars: [number, string][] = [
			[95, 'FFDE7E FFF8EC FFC864 FFFFFF C80804 1E4840 000000 FFC864 37D67A E1B0AC FFC864 00379B 00161A 003088 000000 00379B C80008 082008 000000 C8A028 640F0F/169 0F3D65/139 000000 000000/0'],
			[45, 'FFFFFF FFFFFF FFFFFF FFFFFF C81E1E 1E78C8 000000 FFFFFF 37E1E1 E18737 FFFFFF 000000'],
		];
		for (const [y, list] of bars) list.split(' ').forEach((expected, i) => {
			const found = at(4 + 40 * Math.floor(i / 4) + 4 + 8 * (i % 4), y);
			// Nothing is laid over places that an operation leaves as they were.
			if (found[3]) near(found, expected, 2, `bar ${i} at ${y}`);
			else expect(['FFC864', 'FFFFFF', '000000/0']).toContain(expected);
		});
		'37684C C88020 00379B FFE86C C8A028 644F15/122'.split(' ').forEach((expected, i) => i === 4 || near(at(20 + 40 * i, 120), expected, 2, `brush ${i}`));
		'19924C E64820 FFDA6C 00379B E66DB3 808080/240'.split(' ').forEach((expected, i) => near(at(20 + 40 * i, 146), expected, 2, `shape ${i}`));
	});
	it('are told apart by what they need', () => {
		// SRCCOPY, NOTSRCCOPY, PATCOPY, SRCPAINT, PATINVERT and BLACKNESS.
		expect([0xcc, 0x33, 0xf0, 0xee, 0x5a, 0].map((table) => [usesSource(table), usesBrush(table), usesGround(table)].map(Number).join(''))).toEqual(['100', '100', '010', '101', '011', '000']);
		// Pens and brushes: a copy, its opposite, and with the ground.
		expect([13, 4, 7, 9].map(tableOfPen)).toEqual([0xf0, 0x0f, 0x5a, 0xa0]);
		expect(operated(tableOfPen(4), '1E78C8')).toBe('E18737');
	});
});
describe('clip regions of metafiles', () => {
	const [a, b] = [clipOf(box(0, 0, 20, 20)), clipOf(box(10, 0, 30, 20))];
	const parts = (clip: Clip): string => [5, 15, 25, 35].map((x) => Number(seen(clip, x, 10))).join('');
	it('join in all modes', () => {
		expect((['and', 'or', 'xor', 'exclude', 'replace', 'complement'] as const).map((mode) => parts(combined(a, b, mode)))).toEqual(['0100', '1110', '1010', '1000', '0110', '0010']);
		// A region of several parts, and none at all.
		const xor = combined(a, b, 'xor');
		expect([parts(combined(xor, clipOf(box(0, 0, 12, 20)), 'exclude')), parts(combined(xor, xor, 'xor')), parts(combined(undefined, a, 'exclude')), parts(combined(undefined, a, 'or'))]).toEqual(['0010', '0000', '0011', '1111']);
		expect(parts(movedClip(a, 10, 0))).toBe('0110');
	});
	it('are drawn as paths around what they hold', () => {
		const items = read(play(pictureOf('regions')));
		// Ten pairs of circles, of which five modes need one, two or three paths, and one circle with a hole.
		expect(items.filter(({ type }) => type === 67).length).toBeGreaterThanOrEqual(14);
		expect(items.filter(({ type }) => type === 33)).toHaveLength(items.filter(({ type }) => type === 34).length);
		// GDI+ fills regions with the brush that is selected, not with the one the record names.
		expect(items.filter(({ type, rgb }) => type === 39 && rgb).map(({ rgb }) => rgb)).toEqual(['DC143C']);
	});
});
describe('bitmaps of metafiles', () => {
	it('take their colours from the palette', () => {
		const emf = play(pictureOf('tables'));
		const [first, second] = bitmaps(emf);
		'0A5A14 F0C850 1E78C8 C81E1E'.split(' ').forEach((expected, i) => near(first!.at(20 + 20 * i, 40), expected, 0, `place ${i}`));
		([[130, 20, 'F0C850'], [130, 60, '1E78C8'], [175, 60, 'F0C850']] as const).forEach(([x, y, expected]) => near(second!.at(x, y), expected, 0, `run at ${x}`));
		expect(read(emf).filter(({ type, rgb }) => type === 39 && rgb).map(({ rgb }) => rgb)).toEqual(['1E78C8', '7828A0']);
	});
	it('refuse what does not fit into the record', () => {
		const data = new Uint8Array(60);
		const view = new DataView(data.buffer);
		[40, 4, 4].forEach((value, i) => view.setInt32(i * 4, value, true));
		view.setUint16(14, 24, true);
		expect(bitmapAt(data, 0, 0)).toBeUndefined();
		view.setInt32(8, 1, true);
		expect(bitmapAt(data, 0, 0)).toMatchObject({ width: 4, height: 1 });
		expect(bitmapAt(data, 30, 0)).toBeUndefined();
	});
});
describe('EMF+ records', () => {
	it('are drawn instead of the other records of a file', () => {
		const emf = play(pictureOf('plus'));
		const items = read(emf);
		const images = bitmaps(emf);
		// See-through box, two gradients and the turned picture; colours are those Excel 16 exported.
		const [over, linear, round, turned] = images as [(typeof images)[0], (typeof images)[0], (typeof images)[0], (typeof images)[0]];
		expect([over.box, turned.box]).toEqual([[10, 20, 60, 80], [102, 103, 120, 119]]);
		near(over.at(30, 65), 'C80000/128', 1, 'see-through box');
		(['160E75', '805340', 'E9970B'] as const).forEach((expected, i) => near(linear.at(85 + 25 * i, 30), expected, 4, `gradient ${i}`));
		near(round.at(190, 40), 'ECF3EC', 12, 'centre');
		near(round.at(190, 15), '2C7F2C', 8, 'edge');
		expect(items.filter(({ type, rgb }) => type === 39 && rgb).map(({ rgb }) => rgb)).toEqual(expect.arrayContaining(['F0E68C', '008080', 'DC143C']));
		expect(items.flatMap(({ text }) => text ?? []).join('')).toContain('Plus');
	});
	it('give way to the other records when they hold something unknown', () => {
		const data = pictureOf('plus').slice();
		const view = new DataView(data.buffer);
		// Make the first object of the file a brush of a kind that does not exist.
		for (let at = 0, done = false; at < data.length && !done; at += view.getUint32(at + 4, true)) {
			if (view.getUint32(at, true) !== 70 || String.fromCharCode(...data.subarray(at + 12, at + 16)) !== 'EMF+') continue;
			for (let from = at + 16; from + 12 <= at + 12 + view.getUint32(at + 8, true) && !done; from += view.getUint32(from + 4, true))
				if (view.getUint16(from, true) === 0x4008 && ((view.getUint16(from + 2, true) >> 8) & 0x7f) === 1) {
					view.setUint32(from + 16, 99, true);
					done = true;
				}
		}
		const emf = play(data);
		expect(read(emf).flatMap(({ text }) => text ?? []).join('')).toContain('Plus');
		expect(emf.length).not.toBe(play(pictureOf('plus')).length);
	});
	it('survive damage', () => {
		let seed = 5;
		const random = (limit: number): number => (seed = (seed * 48271) % 2147483647) % limit;
		for (const name of ['operations', 'regions', 'tables', 'plus'])
			for (let round = 0; round < 60; round++) {
				const data = pictureOf(name).slice();
				for (let i = 0; i < 1 + (round % 9); i++) data[100 + random(data.length - 100)] = [0, 255, 127, 128, random(256)][random(5)]!;
				const canvas = new EmfCanvas(60, 40);
				readMetafile(data)?.draw(canvas, { x: 0, y: 0, w: 60, h: 40 });
				expect(canvas.toBytes().length).toBeLessThan(6_000_000);
			}
	}, 60_000);
});
