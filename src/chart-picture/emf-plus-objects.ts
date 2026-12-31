/**
 * Brushes, pens, paths, regions, pictures and fonts of EMF+ records
 * ([MS-EMFPLUS] 2.2).
 *
 * @module chart-picture/emf-plus-objects
 */

import { pixelsFile, type Pixels } from './bitmap.js';
import type { Point } from './emf-canvas.js';
import type { ClipMode } from './metafile-clip.js';
import { IDENTITY, type Matrix } from './metafile-player.js';

/** Something that this reader does not draw. */
export class PlusGap extends Error {}
const gap = (what: string): never => {
	throw new PlusGap(what);
};

export interface PlusColor {
	readonly rgb: string;
	/** 0 to 1. */
	readonly opacity: number;
}
export interface Ramp {
	readonly at: number;
	readonly color: PlusColor;
}
export type PlusBrush =
	| { readonly kind: 'solid'; readonly color: PlusColor }
	| { readonly kind: 'hatch'; readonly rows: readonly number[]; readonly fore: PlusColor; readonly back: PlusColor }
	| { readonly kind: 'linear'; readonly box: readonly [number, number, number, number]; readonly wrap: number; readonly ramp: readonly Ramp[]; readonly matrix: Matrix }
	| { readonly kind: 'path'; readonly center: Point; readonly ramp: readonly Ramp[] | undefined; readonly factors: readonly (readonly [number, number])[]; readonly middle: PlusColor; readonly around: readonly PlusColor[]; readonly edge: readonly Point[]; readonly matrix: Matrix }
	| { readonly kind: 'texture'; readonly image: Pixels; readonly wrap: number; readonly matrix: Matrix };
export interface PlusPen {
	readonly brush: PlusBrush;
	readonly width: number;
	readonly unit: number;
	readonly dash?: readonly number[];
	readonly caps: readonly [number, number];
	readonly round: boolean;
}
export interface PlusPart {
	points: Point[];
	closed: boolean;
}
export type PlusRegion =
	| { readonly kind: 'all' | 'none' }
	| { readonly kind: 'shape'; readonly parts: readonly PlusPart[] }
	| { readonly kind: 'pair'; readonly mode: ClipMode; readonly a: PlusRegion; readonly b: PlusRegion };
export interface PlusFont {
	readonly size: number;
	readonly unit: number;
	readonly bold: boolean;
	readonly italic: boolean;
	readonly underline: boolean;
	readonly strikethrough: boolean;
	readonly face: string;
}
export interface PlusFormat {
	readonly align: number;
	readonly lineAlign: number;
	readonly lead: number;
	readonly noWrap: boolean;
}
export type PlusObject =
	| { readonly type: 'brush'; readonly value: PlusBrush }
	| { readonly type: 'pen'; readonly value: PlusPen }
	| { readonly type: 'path'; readonly value: readonly PlusPart[] }
	| { readonly type: 'region'; readonly value: PlusRegion }
	| { readonly type: 'image'; readonly value: { readonly pixels: Pixels } | { readonly metafile: Uint8Array } }
	| { readonly type: 'font'; readonly value: PlusFont }
	| { readonly type: 'format'; readonly value: PlusFormat }
	| { readonly type: 'other' };

/** The patterns of the hatch styles of GDI+, 8 rows of 8 dots each, as it draws them. */
const HATCH_ROWS = 'ff00000000000000 8080808080808080 8040201008040201 0102040810204080 ff80808080808080 8142241818244281 8000000008000000 8000080080000800 8800220088002200 8822882288228822 aa44aa11aa44aa11 aa55aa51aa55aa15 aa55aa55aa55aa55 ee55bb55ee55bb55 77dd77dd77dd77dd 77ffddff77ffddff effffeffeffffeff fffffff7ffffff7f 8844221188442211 1122448811224488 cc663399cc663399 3366cc993366cc99 c1e070381c0e0783 83070e1c3870e0c1 8888888888888888 ff000000ff000000 5555555555555555 ff00ff00ff00ff00 cccccccccccccccc ffff0000ffff0000 0000884422110000 0000112244880000 f00000000f000000 8080808008080808 8008400210012004 b130031bd8c00c8d 8142241881422418 001825c0001825c0 0102040818244281 ff808080ff080808 8854224588142251 aa55aa55f0f0f0f0 0010081000800180 aa00800080008000 8000220008002200 038448300c020101 ff66ff99ff66ff99 77898f8f7798f8f8 ff888888ff888888 9966669999666699 f0f0f0f00f0f0f0f 8244281028448201 10387cfe7c381000'
	.split(' ')
	.map((rows) => (rows.match(/../g) ?? []).map((row) => Number.parseInt(row, 16)));
const MAX_ITEMS = 100_000;
const MAX_SIDE = 32767;
const MAX_PIXELS = 1 << 24;
/** The same for picture files, which need less room than their pixels. */
const MAX_WORK = 1 << 26;
/** What a GIF or TIFF file counts for before it is known how large it is. */
const UNKNOWN_PIXELS = 1 << 21;

/** Reads values one after the other. */
export class PlusReader {
	readonly #view: DataView;
	at = 0;
	/** `room` is told how many pixels a picture has before it is read. */
	constructor(readonly data: Uint8Array, readonly room: (pixels: number) => void = () => {}) {
		this.#view = new DataView(data.buffer, data.byteOffset, data.byteLength);
	}
	get left(): number {
		return this.data.length - this.at;
	}
	#next(bytes: number): number {
		if (this.left < bytes) gap('short record');
		this.at += bytes;
		return this.at - bytes;
	}
	u8(): number {
		return this.data[this.#next(1)]!;
	}
	u16(): number {
		return this.#view.getUint16(this.#next(2), true);
	}
	i16(): number {
		return this.#view.getInt16(this.#next(2), true);
	}
	u32(): number {
		return this.#view.getUint32(this.#next(4), true);
	}
	i32(): number {
		return this.#view.getInt32(this.#next(4), true);
	}
	f32(): number {
		const value = this.#view.getFloat32(this.#next(4), true);
		return Number.isFinite(value) ? value : 0;
	}
	floats(count: number): number[] {
		return Array.from({ length: this.count(count, 4) }, () => this.f32());
	}
	/** A number of items that must fit into what is left. */
	count(value: number, bytes: number): number {
		return value > MAX_ITEMS || value * bytes > this.left ? gap('too many items') : value;
	}
	matrix(): Matrix {
		return this.floats(6) as unknown as Matrix;
	}
	color(): PlusColor {
		const value = this.u32();
		return { rgb: (value & 0xffffff).toString(16).padStart(6, '0').toUpperCase(), opacity: (value >>> 24) / 255 };
	}
	point(small = false): Point {
		return small ? [this.i16(), this.i16()] : [this.f32(), this.f32()];
	}
	points(count: number, small: boolean): Point[] {
		return Array.from({ length: this.count(count, small ? 4 : 8) }, () => this.point(small));
	}
	/** Points of which each one is a distance from the one before, in one or two bytes. */
	steps(count: number): Point[] {
		let at: Point = [0, 0];
		const value = (): number => {
			const first = this.u8();
			if (!(first & 0x80)) return ((first & 0x7f) << 25) >> 25;
			return ((((first & 0x7f) << 8) | this.u8()) << 17) >> 17;
		};
		return Array.from({ length: this.count(count, 2) }, () => (at = [at[0] + value(), at[1] + value()]));
	}
	box(small = false): [number, number, number, number] {
		return small ? [this.i16(), this.i16(), this.i16(), this.i16()] : (this.floats(4) as [number, number, number, number]);
	}
	bytes(length: number): Uint8Array {
		const start = this.#next(length);
		return this.data.subarray(start, start + length);
	}
}

const mixed = (a: PlusColor, b: PlusColor, share: number): PlusColor => ({
	rgb: [0, 2, 4].map((at) => {
		const [from, to] = [a, b].map(({ rgb }) => Number.parseInt(rgb.slice(at, at + 2), 16)) as [number, number];
		return Math.round(from + (to - from) * share).toString(16).padStart(2, '0');
	}).join('').toUpperCase(),
	opacity: a.opacity + (b.opacity - a.opacity) * share,
});
/** The colour of a ramp at a place from 0 to 1. */
export function rampAt(ramp: readonly Ramp[], at: number): PlusColor {
	const next = ramp.findIndex((stop) => stop.at >= at);
	if (next <= 0) return (next ? ramp.at(-1) : ramp[0])!.color;
	const [a, b] = [ramp[next - 1]!, ramp[next]!];
	return mixed(a.color, b.color, (at - a.at) / (b.at - a.at || 1));
}

function readPath(r: PlusReader): PlusPart[] {
	r.u32();
	const count = r.u32();
	const flags = r.u32();
	const points = flags & 0x800 ? r.steps(count) : r.points(count, (flags & 0x4000) !== 0);
	const types: number[] = [];
	if (flags & 0x1000)
		while (types.length < count) {
			const run = r.u8() & 0x3f;
			const type = r.u8();
			for (let i = 0; i < run; i++) types.push(type);
			if (!run) gap('path');
		}
	else for (let i = 0; i < count; i++) types.push(r.u8());
	const parts: PlusPart[] = [];
	for (let i = 0; i < count; i++) {
		const kind = types[i]! & 7;
		const last = parts.at(-1);
		if (kind === 0 || !last) parts.push({ points: [points[i]!], closed: false });
		else if (kind === 3 && i + 2 < count) {
			last.points.push(...bezier(last.points.at(-1)!, points[i]!, points[i + 1]!, points[i + 2]!));
			i += 2;
		} else last.points.push(points[i]!);
		if (types[i]! & 0x80) parts.at(-1)!.closed = true;
	}
	return parts;
}
/** Points on a curve after its start. */
export function bezier(a: Point, b: Point, c: Point, d: Point): Point[] {
	return Array.from({ length: 14 }, (_, i): Point => {
		const [t, u] = [(i + 1) / 14, 1 - (i + 1) / 14];
		const value = (axis: 0 | 1): number => u ** 3 * a[axis] + 3 * u * u * t * b[axis] + 3 * u * t * t * c[axis] + t ** 3 * d[axis];
		return [value(0), value(1)];
	});
}
/** Curve through points with a tension. */
export function curveThrough(points: readonly Point[], tension: number, closed: boolean): Point[] {
	const count = points.length;
	if (count < 2) return [...points];
	const at = (i: number): Point => (closed ? points[((i % count) + count) % count]! : points[Math.max(0, Math.min(count - 1, i))]!);
	const slope = (i: number): Point => [((at(i + 1)[0] - at(i - 1)[0]) * tension) / 3, ((at(i + 1)[1] - at(i - 1)[1]) * tension) / 3];
	const out: Point[] = [points[0]!];
	for (let i = 0; i < (closed ? count : count - 1); i++) {
		const [a, d, from, to] = [at(i), at(i + 1), slope(i), slope(i + 1)];
		out.push(...bezier(a, [a[0] + from[0], a[1] + from[1]], [d[0] - to[0], d[1] - to[1]], d));
	}
	return out;
}
const boxPart = ([x, y, w, h]: readonly [number, number, number, number]): PlusPart => ({ closed: true, points: [[x, y], [x + w, y], [x + w, y + h], [x, y + h]] });

function readRegion(r: PlusReader, depth = 0): PlusRegion {
	const kind = r.u32();
	if (depth > 40) return gap('region');
	const mode = ({ 1: 'and', 2: 'or', 3: 'xor', 4: 'exclude', 5: 'complement' } as const)[kind];
	if (mode) {
		const a = readRegion(r, depth + 1);
		return { kind: 'pair', mode, a, b: readRegion(r, depth + 1) };
	}
	if (kind === 0x10000000) return { kind: 'shape', parts: [boxPart(r.box())] };
	if (kind === 0x10000001) {
		const inner = new PlusReader(r.bytes(r.u32()));
		return { kind: 'shape', parts: readPath(inner) };
	}
	return kind === 0x10000002 ? { kind: 'none' } : kind === 0x10000003 ? { kind: 'all' } : gap('region');
}

/** Bits to the pixel of the formats, by their number. */
const FORMATS = { rgb555: 0x21005, rgb565: 0x21006, rgb24: 0x21808, rgb32: 0x22009, argb32: 0x26200a, pargb32: 0xe200b, index1: 0x30101, index4: 0x30402, index8: 0x30803 } as const;
/** About how much work a picture file is, in pixels. */
function workOfFile(file: Uint8Array): number {
	const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
	if (file[0] === 0x89) return file.length < 24 ? 0 : view.getUint32(16) * view.getUint32(20);
	if (file[0] === 0x42) return file.length < 26 ? 0 : Math.abs(view.getInt32(18, true) * view.getInt32(22, true));
	if (file[0] !== 0xff) return UNKNOWN_PIXELS;
	let [size, scans] = [0, 0];
	for (let at = 2; at + 9 < file.length; at++) {
		if (file[at] !== 0xff) continue;
		const marker = file[at + 1]!;
		if (marker >= 0xc0 && marker <= 0xc2) size = Math.max(size, view.getUint16(at + 5) * view.getUint16(at + 7));
		else if (marker === 0xda) scans++;
	}
	// A file can go over the same pixels many times.
	return size * (1 + scans / 8);
}
function readBitmap(r: PlusReader): Pixels {
	const [width, height, stride, format, packed] = [r.i32(), r.i32(), r.i32(), r.u32(), r.u32()];
	if (packed) {
		const file = r.data.slice(r.at);
		const work = workOfFile(file);
		if (work > MAX_WORK) return gap('picture size');
		r.room(work);
		return pixelsFile(file) ?? gap('picture file');
	}
	if (width < 1 || height < 1 || width > MAX_SIDE || height > MAX_SIDE || width * height > MAX_PIXELS) return gap('picture size');
	const depth = (format >> 8) & 0xff;
	const palette: number[] = [];
	if (format & 0x10000 && depth <= 8) {
		r.u32();
		const count = r.count(r.u32(), 4);
		for (let i = 0; i < count; i++) palette.push(r.u32());
	} else if (![FORMATS.rgb555, FORMATS.rgb565, FORMATS.rgb24, FORMATS.rgb32, FORMATS.argb32, FORMATS.pargb32].includes(format as never)) return gap('picture format');
	const row = Math.abs(stride);
	if (row * 8 < width * depth || row * height > r.left + 3) return gap('picture rows');
	r.room(width * height);
	const data = r.data.subarray(r.at);
	const rgba = new Uint8Array(width * height * 4);
	for (let y = 0; y < height; y++)
		for (let x = 0; x < width; x++) {
			const line = (stride < 0 ? height - 1 - y : y) * row;
			const to = (y * width + x) * 4;
			let value = 0;
			if (depth <= 8) value = palette[(data[line + ((x * depth) >> 3)]! >> (8 - depth - ((x * depth) & 7))) & ((1 << depth) - 1)] ?? 0;
			else if (depth === 16) {
				const word = data[line + x * 2]! | (data[line + x * 2 + 1]! << 8);
				const wide = format === FORMATS.rgb565;
				const [red, green] = wide ? [word >> 11, ((word >> 5) & 63) / 63] : [(word >> 10) & 31, ((word >> 5) & 31) / 31];
				value = (0xff000000 | (Math.round((red * 255) / 31) << 16) | (Math.round(green * 255) << 8) | Math.round(((word & 31) * 255) / 31)) >>> 0;
			} else {
				const at = line + (x * depth) / 8;
				value = ((depth === 32 && format !== FORMATS.rgb32 ? data[at + 3]! << 24 : 0xff000000) | (data[at + 2]! << 16) | (data[at + 1]! << 8) | data[at]!) >>> 0;
			}
			const alpha = value >>> 24;
			const back = (part: number): number => (format === FORMATS.pargb32 && alpha ? Math.min(255, Math.round((part * 255) / alpha)) : part);
			rgba[to] = back((value >> 16) & 255);
			rgba[to + 1] = back((value >> 8) & 255);
			rgba[to + 2] = back(value & 255);
			rgba[to + 3] = alpha;
		}
	return { width, height, rgba };
}
function readImage(r: PlusReader): { pixels: Pixels } | { metafile: Uint8Array } {
	r.u32();
	const kind = r.u32();
	if (kind === 1) return { pixels: readBitmap(r) };
	if (kind !== 2) return gap('picture');
	r.u32();
	const size = r.u32();
	return { metafile: r.bytes(Math.min(size, r.left)).slice() };
}

/** Colours along a gradient from its flags: a list of its own, or shares between two colours. */
function readRamp(r: PlusReader, flags: number, from: PlusColor, to: PlusColor): { ramp: Ramp[] | undefined; factors: [number, number][] } {
	if (flags & 4) {
		const count = r.count(r.u32(), 8);
		const places = r.floats(count);
		return { ramp: places.map((at) => ({ at, color: r.color() })), factors: [] };
	}
	if (flags & 8) {
		const count = r.count(r.u32(), 8);
		const places = r.floats(count);
		const factors = places.map((at): [number, number] => [at, r.f32()]);
		return { ramp: factors.map(([at, share]) => ({ at, color: mixed(from, to, share) })), factors };
	}
	return { ramp: undefined, factors: [] };
}
export function readBrush(r: PlusReader): PlusBrush {
	r.u32();
	const kind = r.u32();
	switch (kind) {
		case 0: return { kind: 'solid', color: r.color() };
		case 1: {
			const rows = HATCH_ROWS[r.u32()] ?? gap('hatch');
			return { kind: 'hatch', rows, fore: r.color(), back: r.color() };
		}
		case 2: {
			const [flags, wrap] = [r.u32(), r.i32()];
			const matrix = flags & 2 ? r.matrix() : IDENTITY;
			const image = readImage(r);
			return 'pixels' in image ? { kind: 'texture', image: image.pixels, wrap, matrix } : gap('texture');
		}
		case 3: {
			const [flags, , middle, center] = [r.u32(), r.i32(), r.color(), r.point()];
			const around = Array.from({ length: r.count(r.u32(), 4) }, () => r.color());
			let edge: Point[];
			if (flags & 1) edge = readPath(new PlusReader(r.bytes(r.u32()))).flatMap(({ points }) => points);
			else edge = r.points(r.u32(), false);
			const matrix = flags & 2 ? r.matrix() : IDENTITY;
			const { ramp, factors } = readRamp(r, flags, around[0] ?? middle, middle);
			if (flags & 0x40) gap('focus');
			return edge.length > 2 && around.length ? { kind: 'path', center, ramp: flags & 4 ? ramp : undefined, factors, middle, around, edge, matrix } : gap('path gradient');
		}
		case 4: {
			const [flags, wrap, box, from, to] = [r.u32(), r.i32(), r.box(), r.color(), r.color()];
			r.u32();
			r.u32();
			const matrix = flags & 2 ? r.matrix() : IDENTITY;
			const { ramp } = readRamp(r, flags, from, to);
			return { kind: 'linear', box, wrap, matrix, ramp: ramp ?? [{ at: 0, color: from }, { at: 1, color: to }] };
		}
		default: return gap('brush');
	}
}
const DASHES: Readonly<Record<number, readonly number[]>> = { 1: [3, 1], 2: [1, 1], 3: [3, 1, 1, 1], 4: [3, 1, 1, 1, 1, 1] };
function readPen(r: PlusReader): PlusPen {
	r.u32();
	r.u32();
	const [flags, unit, width] = [r.u32(), r.u32(), r.f32()];
	if (flags & 1) r.matrix();
	const caps: [number, number] = [flags & 2 ? r.i32() : 0, flags & 4 ? r.i32() : 0];
	const join = flags & 8 ? r.i32() : 0;
	if (flags & 0x10) r.f32();
	let dash = flags & 0x20 ? DASHES[r.i32()] : undefined;
	if (flags & 0x40) r.i32();
	if (flags & 0x80) r.f32();
	if (flags & 0x100) dash = r.floats(r.u32());
	if (flags & 0x200) r.i32();
	if (flags & 0x400 && r.floats(r.u32()).length > 2) gap('compound line');
	for (const bit of [0x800, 0x1000])
		if (flags & bit) {
			r.bytes(r.u32());
			// Ends of a program's own shape are drawn as arrowheads.
			caps[bit === 0x800 ? 0 : 1] = 0x14;
		}
	return { brush: readBrush(r), width, unit, ...(dash?.length ? { dash: dash.length % 2 ? [...dash, ...dash] : dash } : {}), caps, round: join === 2 || caps.includes(2) };
}
export function readObject(type: number, data: Uint8Array, room?: (pixels: number) => void): PlusObject {
	const r = new PlusReader(data, room);
	switch (type) {
		case 1: return { type: 'brush', value: readBrush(r) };
		case 2: return { type: 'pen', value: readPen(r) };
		case 3: return { type: 'path', value: readPath(r) };
		case 4:
			r.u32();
			r.u32();
			return { type: 'region', value: readRegion(r) };
		case 5: return { type: 'image', value: readImage(r) };
		case 6: {
			r.u32();
			const [size, unit, style] = [r.f32(), r.u32(), r.i32()];
			r.u32();
			const face = new TextDecoder('utf-16le').decode(r.bytes(r.u32() * 2));
			return { type: 'font', value: { size, unit, bold: (style & 1) !== 0, italic: (style & 2) !== 0, underline: (style & 4) !== 0, strikethrough: (style & 8) !== 0, face } };
		}
		case 7: {
			r.u32();
			const flags = r.u32();
			r.u32();
			const [align, lineAlign] = [r.u32(), r.u32()];
			r.u32();
			r.u32();
			r.f32();
			r.u32();
			return { type: 'format', value: { align, lineAlign, lead: r.f32(), noWrap: (flags & 0x1000) !== 0 } };
		}
		default: return { type: 'other' };
	}
}
const MEANS = new WeakMap<PlusBrush, PlusColor>();
/** One colour that stands for a brush. */
export function meanOf(brush: PlusBrush): PlusColor {
	let mean = MEANS.get(brush);
	if (!mean) MEANS.set(brush, (mean = meanFrom(brush)));
	return mean;
}
function meanFrom(brush: PlusBrush): PlusColor {
	switch (brush.kind) {
		case 'solid': return brush.color;
		case 'hatch': return mixed(brush.back, brush.fore, brush.rows.reduce((sum, row) => sum + row.toString(2).replaceAll('0', '').length, 0) / 64);
		case 'linear': return rampAt(brush.ramp, 0.5);
		case 'path': return mixed(brush.middle, brush.around[0]!, 0.6);
		default: {
			// Its first pixel in the bottom row, on white.
			const { width, height, rgba } = brush.image;
			const at = (height - 1) * width * 4;
			const share = rgba[at + 3]! / 255;
			return { rgb: [0, 1, 2].map((i) => Math.round(rgba[at + i]! * share + 255 * (1 - share)).toString(16).padStart(2, '0')).join('').toUpperCase(), opacity: 1 };
		}
	}
}
