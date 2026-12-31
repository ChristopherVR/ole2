import { describe, expect, it } from 'vitest';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { readMetafile } from '../src/chart-picture/metafile.js';

// Files made here ask for far more than their size; each must end soon, with a picture or without one.

const join = (...parts: readonly Uint8Array[]): Uint8Array => {
	const out = new Uint8Array(parts.reduce((sum, { length }) => sum + length, 0));
	parts.reduce((at, part) => (out.set(part, at), at + part.length), 0);
	return out;
};
const u32 = (...values: number[]): Uint8Array => new Uint8Array(Uint32Array.from(values).buffer);
const u16 = (...values: number[]): Uint8Array => new Uint8Array(Uint16Array.from(values).buffer);
const f32 = (...values: number[]): Uint8Array => new Uint8Array(Float32Array.from(values).buffer);
const padded = (data: Uint8Array): Uint8Array => join(data, new Uint8Array(-data.length & 3));
const times = (count: number, ...parts: readonly Uint8Array[]): Uint8Array => join(...Array.from({ length: count }, () => parts).flat());
const VERSION = 0xdbc01002;

const record = (type: number, ...data: readonly Uint8Array[]): Uint8Array => {
	const body = padded(join(...data));
	return join(u32(type, 8 + body.length), body);
};
/** A file of 100 by 100 pixels. */
function emf(...records: readonly Uint8Array[]): Uint8Array {
	const header = new Uint8Array(88);
	const view = new DataView(header.buffer);
	[1, 88, 0, 0, 100, 100, 0, 0, 2646, 2646, 0x464d4520, 0x10000, 0, records.length + 2].forEach((value, i) => view.setUint32(i * 4, value, true));
	view.setUint16(56, 1, true);
	[1000, 1000, 265, 265].forEach((value, i) => view.setUint32(72 + i * 4, value, true));
	return join(header, ...records, u32(14, 20, 0, 16, 20));
}
const plus = (type: number, flags: number, ...data: readonly Uint8Array[]): Uint8Array => {
	const body = padded(join(...data));
	return join(u32((flags << 16) | type, 12 + body.length, body.length), body);
};
const plusFile = (...records: readonly Uint8Array[]): Uint8Array => {
	const all = join(plus(0x4001, 0, u32(VERSION, 0, 96, 96)), ...records);
	return emf(record(70, u32(all.length + 4), new TextEncoder().encode('EMF+'), all));
};
const RED = u32(0xffff0000);
const fillBox = (x: number, y: number, w: number, h: number): Uint8Array => plus(0x400a, 0x8000, RED, u32(1), f32(x, y, w, h));
const object = (id: number, type: number, ...data: readonly Uint8Array[]): Uint8Array => plus(0x4008, (type << 8) | id, ...data);
const draw = (id = 0, size = 90): Uint8Array => plus(0x401a, id, u32(0, 2), f32(0, 0, 100, 100), f32(0, 0, size, size));
const metafileObject = (inner: Uint8Array): Uint8Array => object(0, 5, u32(VERSION, 2, 3, inner.length), padded(inner));
/** A picture of one bit to the pixel. */
const dots = (width: number, height: number): Uint8Array => join(u32(VERSION, 1, width, height, Math.ceil(width / 32) * 4, 0x30101, 0, 0, 2, 0xffffffff, 0xff00ff00), new Uint8Array(Math.ceil(width / 32) * 4 * height));
/** Points from one end to the other. */
const zigzag = (count: number): Uint8Array => u16(...Array.from({ length: count * 2 }, (_, i) => (i % 4 < 2 ? 0 : 100)));
const path = (id: number, points: number): Uint8Array => object(id, 3, u32(VERSION, points, 0x4000), zigzag(points), new Uint8Array(points).fill(1).fill(0, 0, 1));

/** What the file gives: how many records its picture takes, or `undefined`. */
function play(data: Uint8Array): number | undefined {
	const drawing = readMetafile(data);
	if (!drawing) return undefined;
	const canvas = new EmfCanvas(200, 200);
	drawing.draw(canvas, { x: 0, y: 0, w: 200, h: 200 });
	return new DataView(canvas.toBytes().buffer).getUint32(52, true);
}
/** Far more than each needs, for machines under load. */
const LONG = 30_000;

describe('metafiles in metafiles', () => {
	const nested = (depth: number, draws: number, clip: readonly Uint8Array[] = []): Uint8Array => {
		let file = plusFile(fillBox(0, 0, 50, 50));
		for (let i = 0; i < depth; i++) file = plusFile(metafileObject(file), ...clip, times(draws, draw()));
		return file;
	};
	it('are drawn as often as a file asks', () => {
		const [one, more] = [play(nested(1, 1))!, play(nested(2, 6))!];
		expect(more).toBeGreaterThan(one * 6);
	}, LONG);
	it('take no more together than one file may', () => {
		const file = nested(4, 60);
		expect(file.length).toBeLessThan(16_000);
		expect(play(file)).toBeUndefined();
		// Each part of a clip draws all of it again.
		const parts = [0, 20, 40, 60].map((at) => plus(0x4032, 0x200, f32(at, 0, 10, 100)));
		expect(play(nested(4, 12, [plus(0x4032, 0, f32(80, 0, 10, 100)), ...parts]))).toBeUndefined();
	}, LONG);
	it('are left out below a few levels', () => {
		expect(play(nested(4, 2))).toBeGreaterThan(16);
		expect(play(nested(5, 2))).toBeUndefined();
		expect(play(nested(400, 1))).toBeUndefined();
	}, LONG);
	it('are read once', () => {
		// The inner file holds many points and is drawn often in no place at all.
		const inner = plusFile(path(1, 20_000), plus(0x4014, 0x8001, RED));
		expect(play(plusFile(metafileObject(inner), plus(0x4032, 0, f32(0, 0, 0, 0)), times(40, draw()), fillBox(0, 0, 9, 9)))).toBeGreaterThan(0);
	}, LONG);
	it('share the work of raster operations', () => {
		const invert = record(76, u32(0, 0, 100, 100, 0, 0, 100, 100, 0x00550009), new Uint8Array(60));
		const inner = emf(record(43, u32(0, 0, 60, 60)), times(30, invert));
		expect(play(plusFile(metafileObject(inner), ...Array.from({ length: 300 }, (_, i) => draw(0, 20 + i / 4))))).toBeGreaterThan(0);
	}, LONG);
});
describe('clips of metafiles', () => {
	it.each([3, 4, 5])('do not grow without end in mode %i', (mode) => {
		const file = plusFile(path(1, 5000), plus(0x4033, 1), times(3000, plus(0x4033, (mode << 8) | 1), fillBox(0, 0, 90, 90)));
		expect(play(file)).toBeUndefined();
	}, LONG);
	it('count for each shape that is drawn in another one', () => {
		const other = [plus(0x4033, 1), fillBox(0, 0, 9, 9), plus(0x4031, 0), fillBox(0, 0, 9, 9)];
		expect(play(plusFile(path(1, 3000), times(20, ...other)))).toBeGreaterThan(0);
		expect(play(plusFile(path(1, 3000), times(2000, ...other)))).toBeUndefined();
	}, LONG);
	it('count when they are moved', () => {
		expect(play(plusFile(path(1, 5000), plus(0x4033, 1), times(20_000, plus(0x4035, 0, f32(1, 1))), fillBox(0, 0, 9, 9)))).toBeUndefined();
	}, LONG);
	it('of GDI count too', () => {
		const region = record(75, u32(16 * 2000 + 32, 3, 32, 1, 2000, 0, 0, 0, 0, 0), ...Array.from({ length: 2000 }, (_, i) => u32(i, 0, i + 1, 100)));
		expect(play(emf(times(200, region), record(43, u32(0, 0, 60, 60))))).toBeUndefined();
	}, LONG);
});
describe('pictures in metafiles', () => {
	it('are left out above 16 million pixels', () => {
		expect(play(plusFile(object(0, 5, dots(16384, 1025)), draw()))).toBeUndefined();
		expect(play(plusFile(object(0, 5, dots(16384, 64)), draw()))).toBeGreaterThan(0);
	}, LONG);
	it('count together', () => {
		const picture = dots(4096, 4096);
		expect(play(plusFile(...[0, 1, 2, 3, 4].map((id) => object(id, 5, picture)), draw()))).toBeUndefined();
	}, LONG);
	it('count each time they are drawn', () => {
		const picture = object(0, 5, dots(2048, 2048));
		expect(play(plusFile(picture, times(3, draw())))).toBeGreaterThan(0);
		expect(play(plusFile(picture, times(3000, draw())))).toBeUndefined();
	}, LONG);
	it('are left out when a picture file claims to be huge', () => {
		// The start of a PNG file of 65,535 by 65,535 pixels, and of a JPEG file that goes over the same ones again and again.
		const big = (...bytes: number[]): number[] => [...bytes, 0, 0, 0xff, 0xff, 0, 0, 0xff, 0xff, 8, 2, 0, 0, 0];
		const png = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 13, 10, 26, 10, ...big(0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52), 0, 0, 0, 0]);
		const jpeg = Uint8Array.from([0xff, 0xd8, 0xff, 0xc2, 0, 11, 8, 8, 0, 8, 0, 1, 1, 0x11, 0, ...Array.from({ length: 1000 }, () => [0xff, 0xda, 0, 8, 1, 1, 0, 0, 0, 0]).flat()]);
		for (const file of [png, jpeg]) {
			const pictures = Array.from({ length: 200 }, () => join(object(0, 5, u32(VERSION, 1, 0, 0, 0, 0, 1), file), draw()));
			expect(play(plusFile(...pictures, fillBox(0, 0, 9, 9)))).toBeGreaterThan(0);
		}
	}, LONG);
	/** Run lengths make a large bitmap from a few bytes. */
	const packed = (width: number, height: number): Uint8Array => join(u32(40, width, height, 1 | (8 << 16), 1, 4, 0, 0, 1, 0), u32(0xff), new Uint8Array([0, 1, 0, 0]));
	it('count when they are packed', () => {
		const bitmap = packed(4096, 4096);
		const stretch = record(81, u32(0, 0, 0, 0, 0, 0, 0, 0, 4096, 4096, 80, 44, 124, bitmap.length - 44, 0, 0x00cc0020, 100, 100), bitmap);
		expect(play(emf(times(400, stretch)))).toBeUndefined();
	}, LONG);
	it('are not repeated without end in brushes', () => {
		const bitmap = packed(2000, 2000);
		const brush = record(94, u32(1, 0, 32, 44, 76, bitmap.length - 44), bitmap);
		expect(play(emf(brush, record(37, u32(1)), times(300, record(43, u32(-60_000, -60_000, 60_000, 60_000)))))).toBeGreaterThan(300);
	}, LONG);
});
describe('other records of metafiles', () => {
	const pen = (color: number, width: number, dash?: number): Uint8Array => object(2, 2, u32(VERSION, 0, dash === undefined ? 0 : 0x20, 0), f32(width), ...(dash === undefined ? [] : [u32(dash)]), u32(VERSION, 0, color));
	it('draw a limited number of dashes', () => {
		const line = plus(0x400d, 0x4002, u32(2), u16(0, 5, 32767, 5));
		expect(play(plusFile(pen(0xff000000, 1, 2), times(3000, line)))).toBeGreaterThan(3000);
	}, LONG);
	it('draw long lines one can see through', () => {
		expect(play(plusFile(pen(0x80000000, 3), path(1, 60_000), times(5, plus(0x4015, 1, u32(2)))))).toBeGreaterThan(0);
	}, LONG);
	it('fill areas with gradients along long paths', () => {
		const edge = 50_000;
		const brush = object(3, 1, u32(VERSION, 3, 0, 0, 0xff00ff00), f32(50, 50), u32(1, 0xffff0000, edge), f32(...Array.from({ length: edge }, (_, i) => [50 + Math.cos(i / 8000) * 40, 50 + Math.sin(i / 8000) * 40]).flat()));
		expect(play(plusFile(brush, times(300, plus(0x400a, 0, u32(3, 1), f32(0, 0, 100, 100)))))).toBeGreaterThan(0);
	}, LONG);
	it('break long texts into lines', () => {
		const text = 'a '.repeat(100_000);
		const font = object(4, 6, u32(VERSION), f32(9), u32(0, 0, 0, 5), u16(...[...'Arial'].map((letter) => letter.charCodeAt(0))));
		expect(play(plusFile(font, plus(0x401c, 0x8004, RED, u32(9, text.length), f32(0, 0, 1e9, 50), Uint8Array.from({ length: text.length * 2 }, (_, i) => (i % 2 ? 0 : text.charCodeAt(i / 2))))))).toBeGreaterThan(0);
	}, LONG);
	it('draw nothing with invisible brushes at no cost', () => {
		expect(play(plusFile(path(1, 60_000), times(20_000, plus(0x4014, 0x8001, u32(0))), fillBox(0, 0, 9, 9)))).toBeUndefined();
	}, LONG);
});
