import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, upgradePublisher98 } from '../src/index.js';
import { buildCompoundFile, listCompoundFile } from '../src/ole2-tree-write.js';
import { readItems } from '../src/pub/publisher98-shapes.js';
import { EmfConversionError, emfToWmf } from '../src/utils/emf-to-wmf.js';

const load = (name: string): Uint8Array => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const PLACEABLE = 22;
const drawings = ['shapes', 'text', 'image', 'paths', 'wide'];
const frame = { x: 20, y: 20, width: 200, height: 100 };

describe('EMF pictures as WMF', () => {
	it.each(drawings)('converts %s as it was compared in Windows', (name) => {
		expect(emfToWmf(load(`emf/${name}.emf`))).toEqual(load(`emf/${name}.wmf`).slice(PLACEABLE));
	});
	it('names what it cannot draw', () => {
		expect(() => emfToWmf(new Uint8Array(200))).toThrow(EmfConversionError);
		const file = load('emf/shapes.emf');
		// A gradient, which no WMF record has.
		const view = new DataView(file.buffer);
		view.setUint32(view.getUint32(4, true), 118, true);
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
