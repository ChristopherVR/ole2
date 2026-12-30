import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { XlsDocument } from '../src/index.js';
import type { XlsPicture } from '../src/legacy-excel-objects-types.js';
import { drawCells } from '../src/object-picture/cells.js';
import { colorChange, openPicture, sampler } from '../src/object-picture/picture-paint.js';
import { castShadow, type Shadow } from '../src/object-picture/shadows.js';
import { read } from './helpers/emf.js';

const document = new XlsDocument(new Uint8Array(readFileSync(new URL('fixtures/xls/workbook-shape-looks.xls', import.meta.url))));
const cells = { firstRow: 0, lastRow: 30, firstCol: 0, lastCol: 10 };
const picture = (sheet: number) => drawCells(document, document.sheets[sheet]!, undefined, cells);
const draw = (sheet: number) => read(picture(sheet));
type Items = ReturnType<typeof read>;
/** Bounds of polygons filled with a colour, in points. */
function filled(emf: Uint8Array, rgb: string): number[][] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	const brushes = new Map<number, string>();
	const out: number[][] = [];
	let brush: string | undefined;
	let at = 0;
	for (const { type, rgb: color, points } of read(emf)) {
		const handle = view.getUint32(at + 8, true);
		if (type === 39) brushes.set(handle, color!);
		// Stock objects have the highest bit; pens and fonts leave the brush as it is.
		if (type === 37 && (brushes.has(handle) || handle === 0x80000005)) brush = brushes.get(handle);
		at += view.getUint32(at + 4, true);
		if (type !== 3 || brush !== rgb || !points) continue;
		const [xs, ys] = [points.map(([x]) => x), points.map(([, y]) => y)];
		out.push([Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)].map((value) => Math.round(value)));
	}
	return out;
}
const count = (items: Items, type: number) => items.filter((item) => item.type === type).length;
const levels = (rgb: string) => rgb.match(/../g)!.map((part) => Number.parseInt(part, 16));

describe('changed pictures', () => {
	it('gives bitmaps the colours that Excel prints', () => {
		// Colours of the four bars of each picture in what Excel 16 printed of the fixture.
		const excel = ['FF8484 84DEFF FFFFB6 E6E6E6', '610000 001161 896100 191919', 'FF0000 006CFF FFFF08 808080', '9C5858 587C9C AC9C6C 7F7F7F', 'F37C7C 7CBBF3 FFF39F C0C0C0', '424242 6A6A6A C7C7C7 808080', '000000 000000 CBCBCB CBCBCB', '- 1E78C8 F0C850 808080'];
		const pictures = document.sheets[2]!.snapshot.pictures as XlsPicture[];
		excel.forEach((bars, index) => {
			const picture = pictures.find(({ name }) => name === `p${index}`)!;
			const { pixels, clear } = openPicture(document.sheets[2]!.pictures.find(({ id }) => id === picture.id)!.data!, picture)!;
			bars.split(' ').forEach((expected, bar) => {
				const [r, g, b, a] = pixels!.rgba.subarray((8 * pixels!.width + bar * 8 + 4) * 4);
				if (expected === '-') expect([a, clear]).toEqual([0, true]);
				else levels(expected).forEach((level, i) => expect(Math.abs([r!, g!, b!][i]! - level), `${index} ${bar}`).toBeLessThanOrEqual(1));
			});
		});
	});
	it('makes black and white before it changes the brightness, and grey after it', () => {
		expect(colorChange({ colorMode: 'blackAndWhite', brightness: 0.5 })!([200, 100, 100])).toEqual([64 + 64, 128, 128]);
		expect(colorChange({ colorMode: 'grayscale' })!([200, 30, 30])).toEqual([66, 66, 66]);
		expect(colorChange({})).toBeUndefined();
	});
	it('draws the parts that can be seen of a picture with a transparent colour', () => {
		const items = draw(2);
		expect([count(items, 81), count(items, 114)]).toEqual([7, 1]);
	});
});
describe('shadows of shapes on a sheet', () => {
	const sheet = picture(0);
	it('throws them where Excel prints them', () => {
		// Shapes of 60 by 40 points; the distances were measured in what Excel 16 printed.
		expect(filled(sheet, 'FF0000')).toEqual(expect.arrayContaining([
			[38, 36, 98, 76], // 8 points to the right and 6 down
			[268, 100, 308, 160], // stays on the right when the shape turns
			[370, 108, 410, 168], // turns with the shape
		].map((box) => box.map((value) => expect.closeTo(value, -0.31)))));
	});
	it('blends blurred and see-through shadows, glow and soft edges', () => {
		// A see-through shadow and its fill, a blurred and a slanted shadow, two of a double one, glow and a soft fill.
		expect(count(read(sheet), 114)).toBe(8);
	});
	it('slants shadows about a point, and leaves a hole where only the outline throws one', () => {
		const canvas = (areas: boolean, change: Partial<Shadow> = {}) => {
			const shadow: Shadow = { rgb: '112233', opacity: 1, blur: 0, x: 5, y: 5, scaleX: 1, scaleY: 1, skewX: 0, skewY: 0, originX: 0, originY: 0, turns: false, ...change };
			const points = [[0, 0], [20, 0], [20, 10], [0, 10]] as const;
			const target = new EmfCanvas(40, 40);
			castShadow(target, shadow, { areas: areas ? [[points]] : [], lines: [{ points, closed: true }], stroke: { rgb: '000000', width: 1, sharp: true }, opacity: 1, place: (point) => point });
			return target.toBytes();
		};
		expect(filled(canvas(true), '112233')).toEqual([[5, 5, 25, 15]]);
		// The lower edge stays; the upper one is half as far from it, and moves to the left by 0.8 of the height.
		expect(filled(canvas(true, { x: 0, y: 0, scaleY: 0.5, skewX: 0.8, originY: 0.5 }), '112233')).toEqual([[-8, 5, 20, 10]]);
		expect(filled(canvas(false), '112233')).toEqual([]);
	});
});
describe('picture fills of shapes on a sheet', () => {
	it('stretches pictures and repeats textures', () => {
		// One stretched picture, 5 whole and one cut texture across in 7 rows, 3 at twice the width with one before the edge, one turned picture.
		const items = draw(1);
		expect(count(items, 81)).toBe(1 + 5 * 7 + 4 * 7 + 1);
		// A see-through picture, and one with see-through parts and its shadow.
		expect(count(items, 114)).toBe(3);
	});
	it('finds the colour of a place in a turned and mirrored shape', () => {
		const pixels = { width: 2, height: 1, rgba: Uint8Array.from([255, 0, 0, 255, 0, 0, 255, 255]) };
		const picture = { width: 2, height: 1, pixels, clear: true, opacity: 0.5, rgb: '800080' };
		const turn = { degrees: 90, flipH: true, flipV: false, width: 20, height: 20 };
		const at = (degrees: number, flipH: boolean) => sampler(picture, { x: 0, y: 0, w: 20, h: 20 }, false, { ...turn, degrees, flipH })!;
		expect(at(0, false)(5, 5, 1)).toEqual([1, 0, 0, 0.5]);
		expect(at(0, true)(5, 5, 1)).toEqual([0, 0, 1, 0.5]);
		expect(at(90, false)(15, 15, 1)).toEqual([0, 0, 1, 0.5]);
		expect(at(90, false)(15, 5, 1)).toEqual([1, 0, 0, 0.5]);
		expect(sampler(picture, { x: 0, y: 0, w: 4, h: 4 }, true, { ...turn, degrees: 0, flipH: false })!(9, 9, 0.1)).toEqual([1, 0, 0, 0.5]);
	});
});
