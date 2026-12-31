import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, upgradePublisher98 } from '../src/index.js';
import { convertPictureForOffice } from '../src/utils/picture-convert.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { readItems } from '../src/pub/publisher98-shapes.js';
import { boxesOf, combineAreas } from '../src/utils/area-combine.js';
import { convexOutline, sharedArea, type ClipArea } from '../src/utils/clip-figures.js';
import { EmfConversionError, emfToWmf } from '../src/utils/emf-to-wmf.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const PLACEABLE = 22;
const drawings = ['shapes', 'text', 'image', 'paths', 'wide', 'cutouts'];
const frame = { x: 20, y: 20, width: 200, height: 100 };

describe('EMF pictures as WMF', () => {
	it.each(drawings)('converts %s as it was compared in Windows', (name) => {
		expect(emfToWmf(load(`emf/${name}.emf`))).toEqual(load(`emf/${name}.wmf`).slice(PLACEABLE));
	});
	it('names what it cannot draw', () => {
		expect(() => emfToWmf(new Uint8Array(200))).toThrow(EmfConversionError);
		const file = load('emf/shapes.emf');
		// A record that no program writes.
		const view = new DataView(file.buffer);
		view.setUint32(view.getUint32(4, true), 200, true);
		expect(() => emfToWmf(file)).toThrow(EmfConversionError);
	});
	it.each(drawings)('stops at damage in %s', (name) => {
		const file = load(`emf/${name}.emf`);
		let seed = 11;
		const next = (limit: number): number => ((seed = (Math.imul(seed, 1103515245) + 12345) >>> 0), Math.floor((seed / 2 ** 32) * limit));
		const tries = [...Array.from({ length: 40 }, () => file.slice(0, next(file.length))), ...Array.from({ length: 160 }, () => {
			const copy = file.slice();
			for (let i = 0; i < 4; i++) copy[88 + next(copy.length - 88)] = next(3) ? next(256) : 0xff;
			return copy;
		})];
		for (const damaged of tries)
			try {
				expect(emfToWmf(damaged).length).toBeLessThan(5_000_000);
			} catch (error) {
				expect(error).toBeInstanceOf(EmfConversionError);
			}
	});
});

const svg = (definitions: string, body: string): Uint8Array =>
	convertPictureForOffice(new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="400" height="300"><defs>${definitions}</defs>${body}</svg>`))!.bytes;
const COLORS = '<stop offset="0" stop-color="#f00"/><stop offset="1" stop-color="#00f"/>';
const STAR = 'M200 10 L240 110 L390 110 L270 180 L320 290 L200 220 L80 290 L130 180 L10 110 L160 110 Z';
/** Areas of a metafile with their colours; every place comes with the last colour that covers it. */
function colorAt(file: Uint8Array, x: number, y: number): number | undefined {
	const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
	const objects: (number | undefined)[] = [];
	let [brush, color, scale]: (number | undefined)[] = [];
	for (let at = 18; at < file.length; at += view.getUint32(at, true) * 2) {
		const name = view.getUint16(at + 4, true);
		if (name === 0x020c) scale = view.getInt16(at + 8, true) / 400;
		if (name === 0x02fa) objects.push(undefined);
		if (name === 0x02fc) objects.push(view.getUint32(at + 8, true));
		if (name === 0x012d) brush = objects[view.getUint16(at + 6, true)] ?? brush;
		if (name !== 0x0538) continue;
		const count = view.getUint16(at + 6, true);
		let inside = false;
		for (let i = 0, start = at + 8 + count * 2; i < count; i++) {
			const length = view.getUint16(at + 8 + i * 2, true);
			const points = Array.from({ length }, (_, k) => [view.getInt16(start + k * 4, true) / scale!, view.getInt16(start + k * 4 + 2, true) / scale!] as const);
			points.forEach(([ax, ay], k) => {
				const [bx, by] = points.at(k - 1)!;
				if (ay > y !== by > y && x < ((bx - ax) * (y - ay)) / (by - ay) + ax) inside = !inside;
			});
			start += length * 4;
		}
		if (inside) color = brush;
	}
	return color;
}

describe('gradients and forms that cut others', () => {
	const linear = `<linearGradient id="g">${COLORS}</linearGradient>`;
	it('draws a gradient in a form with dents as steps of one colour each', () => {
		const file = emfToWmf(svg(linear, `<path d="${STAR}" fill="url(#g)"/>`));
		for (const [x, y] of [[60, 120], [200, 60], [200, 200], [340, 120], [100, 270], [300, 270]] as const) {
			const share = (x - 10) / 380, color = colorAt(file, x, y)!;
			expect(Math.abs((color & 255) - 255 * (1 - share)), `red at ${x},${y}`).toBeLessThan(4);
			expect(Math.abs((color >>> 16) - 255 * share), `blue at ${x},${y}`).toBeLessThan(4);
		}
		// Between the tips of the star nothing is drawn.
		for (const [x, y] of [[60, 60], [200, 270], [340, 200], [60, 200]] as const) expect(colorAt(file, x, y)).toBeUndefined();
	});
	it('draws a round gradient around a hole', () => {
		const file = emfToWmf(svg(`<radialGradient id="g">${COLORS}</radialGradient>`, '<path fill="url(#g)" fill-rule="evenodd" d="M200 10 A140 140 0 1 0 201 10 Z M200 80 A70 70 0 1 0 201 80 Z"/>'));
		expect(colorAt(file, 200, 150)).toBeUndefined();
		const near = colorAt(file, 200 + 75, 150)!, far = colorAt(file, 200 + 135, 150)!;
		expect(near & 255).toBeGreaterThan(far & 255);
		expect(far >>> 16).toBeGreaterThan(230);
	});
	it('draws the rectangles of a gradient record', () => {
		// The last record before the end becomes a gradient from red at the left to blue at the right.
		const [head, end] = [load('emf/shapes.emf').slice(0, 88), new Uint8Array(20)];
		const record = new Uint8Array(76), view = new DataView(record.buffer);
		const header = new DataView(head.buffer);
		header.setUint32(4, 88, true);
		[0, 0, 7999, 5999].forEach((value, i) => header.setInt32(24 + i * 4, value, true));
		[320, 240].forEach((value, i) => header.setInt32(80 + i * 4, value, true));
		[1280, 960].forEach((value, i) => header.setInt32(72 + i * 4, value, true));
		[118, 76].forEach((value, i) => view.setUint32(i * 4, value, true));
		[2, 1, 0].forEach((value, i) => view.setUint32(24 + i * 4, value, true));
		view.setUint16(36 + 8, 0xff00, true);
		view.setInt32(52, 320, true);
		view.setInt32(56, 240, true);
		view.setUint16(52 + 12, 0xff00, true);
		view.setUint32(68 + 4, 1, true);
		new DataView(end.buffer).setUint32(0, 14, true);
		new DataView(end.buffer).setUint32(4, 20, true);
		const build = (): Uint8Array => Uint8Array.from([...head, ...record, ...end]);
		const middle = colorAt(emfToWmf(build()), 200, 100)!;
		expect(Math.abs((middle & 255) - 127)).toBeLessThan(4);
		expect(Math.abs((middle >>> 16) - 127)).toBeLessThan(4);
		view.setUint32(68 + 4, 9, true);
		expect(() => emfToWmf(build())).toThrow('damaged');
		view.setUint32(32, 3, true);
		expect(() => emfToWmf(build())).toThrow('damaged');
	});
	it('cuts a form with dents by another one, and a bitmap by a form', () => {
		const clip = `<clipPath id="c"><path d="${STAR}"/></clipPath>`;
		const turned = emfToWmf(svg(clip, `<path d="${STAR}" transform="rotate(20 200 150)" fill="#c06" clip-path="url(#c)"/>`));
		expect(colorAt(turned, 200, 150)).toBe(0x6600cc);
		// The tip at the top belongs to one star only.
		expect(colorAt(turned, 200, 20)).toBeUndefined();
		expect(() => emfToWmf(svg('<linearGradient id="g"><stop offset="0" stop-color="#f00" stop-opacity="0"/><stop offset="1" stop-color="#00f"/></linearGradient>', `<path d="${STAR}" fill="url(#g)"/>`))).not.toThrow();
	});
	it('combines areas with holes and crossing outlines as every single place says', () => {
		let seed = 5;
		const next = (limit: number): number => ((seed = (Math.imul(seed, 1103515245) + 12345) >>> 0), Math.floor((seed / 2 ** 32) * limit));
		const area = (): ClipArea => ({ figures: Array.from({ length: 1 + next(3) }, () => Array.from({ length: 3 + next(7) }, () => ({ x: next(200), y: next(200) }))), winding: next(2) === 1 });
		const holds = ({ figures, winding }: ClipArea, x: number, y: number): boolean => {
			let [rounds, passed] = [0, 0];
			for (const points of figures)
				points.forEach((a, i) => {
					const b = points[(i + 1) % points.length]!;
					if (a.y > y === b.y > y || x >= a.x + ((b.x - a.x) * (y - a.y)) / (b.y - a.y)) return;
					rounds += b.y > a.y ? 1 : -1;
					passed++;
				});
			return winding ? rounds !== 0 : passed % 2 === 1;
		};
		const choices = [(a: boolean, b: boolean) => a && b, (a: boolean, b: boolean) => a || b, (a: boolean, b: boolean) => a !== b, (a: boolean, b: boolean) => a && !b];
		for (let round = 0; round < 60; round++) {
			const [a, b, choose] = [area(), area(), choices[round % 4]!];
			const both = combineAreas(a, b, choose, { take: () => true })!;
			for (let i = 0; i < 200; i++) {
				const [x, y] = [next(200) + 0.4137, next(200) + 0.6173];
				expect(holds(both, x, y)).toBe(choose(holds(a, x, y), holds(b, x, y)));
			}
		}
		expect(combineAreas(area(), area(), choices[0]!, { take: () => false })).toBeUndefined();
	});
	it('covers a form with rectangles', () => {
		const ring = { figures: [[0, 0, 30, 0, 30, 30, 0, 30], [10, 10, 20, 10, 20, 20, 10, 20]].map((all) => [0, 1, 2, 3].map((i) => ({ x: all[i * 2]!, y: all[i * 2 + 1]! }))), winding: false };
		const everywhere = { left: -99, top: -99, right: 99, bottom: 99 };
		expect(boxesOf(ring, everywhere, 10, { take: () => true })).toHaveLength(4);
		expect(boxesOf(ring, { ...everywhere, right: 5 }, 10, { take: () => true })).toEqual([{ left: 0, top: 0, right: 5, bottom: 30 }]);
	});
	it('cuts one outline into pieces', () => {
		const comb = [[0, 0], [10, 0], [10, 10], [8, 10], [8, 2], [6, 2], [6, 10], [4, 10], [4, 2], [2, 2], [2, 10], [0, 10]].map(([x, y]) => ({ x: x!, y: y! }));
		const box = [[-1, 5], [11, 5], [11, 20], [-1, 20]].map(([x, y]) => ({ x: x!, y: y! }));
		for (const winding of [true, false]) expect(sharedArea({ figures: [comb], winding }, { figures: [box], winding: true })!.figures).toHaveLength(3);
		expect(sharedArea({ figures: [comb], winding: true }, { figures: [comb], winding: true })).toBeUndefined();
		expect(convexOutline(box)).toHaveLength(4);
	});
	it('takes border art with a gradient', () => {
		const document = createPub();
		document.addBorderArt('Shade', new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="40" height="40"><defs>${linear}</defs><circle cx="20" cy="20" r="18" fill="url(#g)"/></svg>`));
		document.pages[0]!.addShape('rectangle', frame).setBorderArt({ name: 'Shade', widthPoints: 12 });
		expect(parsePub(document.serialize()).pages[0]!.shapes[0]!.borderArt).toMatchObject({ name: 'Shade' });
	});
});

describe('border art of several pictures', () => {
	it('has an own picture in every corner and along every side', () => {
		const document = createPub();
		const [shapes, wide, paths] = ['shapes', 'wide', 'paths'].map((name) => load(`emf/${name}.emf`)) as [Uint8Array, Uint8Array, Uint8Array];
		document.addBorderArt('Mixed', { topLeft: shapes, topRight: shapes, bottomRight: shapes, bottomLeft: shapes, top: wide, bottom: wide, left: paths, right: paths });
		document.pages[0]!.addShape('rectangle', frame).setBorderArt({ name: 'Mixed', widthPoints: 12 });
		const saved = parsePub(document.serialize());
		expect(saved.pages[0]!.shapes[0]!.borderArt).toMatchObject({ name: 'Mixed', widthPoints: 12 });
		const parts = saved.borderArtPictures('Mixed');
		expect(parts.topLeft).toEqual(emfToWmf(shapes));
		expect(parts.bottomLeft).toEqual(parts.topLeft);
		expect(parts.bottom).toEqual(emfToWmf(wide));
		expect(parts.left).toEqual(emfToWmf(paths));
		// It goes into another publication as it is.
		const other = createPub();
		other.addBorderArt('Again', parts);
		expect(other.borderArtPictures('Again')).toEqual(parts);
		expect(() => other.addBorderArt('Part', { top: wide } as never)).toThrow(UnsupportedOle2EditError);
		expect(() => other.borderArtPictures('Unknown')).toThrow(UnsupportedOle2EditError);
	});
	/** A metafile of one rectangle. */
	const small = (color: number): number[] => [1, 9, 0x300, 28, 0, 0, 7, 0, 0, /* mode */ 4, 0, 0x103, 8, /* extent */ 5, 0, 0x20c, 100, 100, /* rectangle */ 7, 0, 0x41b, 90, color, 10, 10, /* end */ 3, 0, 0].flatMap((word) => [word & 255, word >> 8]);
	/** kinds-98.pub with two pictures in the place of the one its border art has. */
	function withTwo(change: (view: DataView, art: number) => void = () => {}): Uint8Array {
		const { nodes, options } = listCompoundFile(load('pub/kinds-98.pub'));
		const node = nodes.find((item) => item.path.join('/') === 'Contents')!;
		node.data = new Uint8Array(node.data!);
		const item = [...readItems(node.data).values()].find((found) => found.type === 0x1f)!;
		const art = item.view.getUint32(0x16, true) + 0x16;
		const [first, second] = [small(60), small(90)];
		item.data.set([...first, ...second], art + 0x6c);
		for (let place = 0; place < 8; place++) item.view.setUint16(art + 0x5c + place * 2, 0x6c + (place % 2 ? first.length : 0), true);
		change(item.view, art);
		return buildCompoundFile(nodes, options);
	}
	it('keeps its pictures when a file of Publisher 98 is upgraded', () => {
		const { document } = upgradePublisher98(withTwo());
		const parts = parsePub(document.serialize()).borderArtPictures('Blue frames');
		for (const place of ['topLeft', 'topRight', 'bottomRight', 'bottomLeft'] as const) expect([...parts[place]]).toEqual(small(60));
		for (const place of ['top', 'right', 'bottom', 'left'] as const) expect([...parts[place]].slice(0, 56)).toEqual(small(90));
	});
	it('is named as lost when it is damaged', () => {
		const { document, lost } = upgradePublisher98(withTwo((view, art) => view.setUint16(art + 0x5c, 0xfff0, true)));
		expect(document.borderArts).toEqual([]);
		expect(lost).toContain('damaged border art');
	});
});
