/**
 * Draws lines, areas and text into an enhanced metafile ([MS-EMF]).
 * Coordinates are points; the file stores twentieths of a point.
 *
 * @module chart-picture/emf-canvas
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { ByteWriter } from '../ppt/writer/byte-writer.js';

export type Point = readonly [x: number, y: number];
export interface Stroke {
	rgb: string;
	/** Points. */
	width: number;
	/** Lengths of dashes and gaps in points. */
	dash?: readonly number[];
}
export interface TextStyle {
	size: number;
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strikethrough?: boolean;
	/** Typeface; Arial when left out. */
	face?: string;
	rgb?: string;
	align?: 'left' | 'center' | 'right';
	/** Turned a quarter to the left. */
	vertical?: boolean;
}

const UNIT = 20;
/** Reference screen: 96 dots per inch. */
const DEVICE = { width: 1920, height: 1080, mmWidth: 508, mmHeight: 286 };
/** Advance widths of the printable ASCII characters of the substitute sans-serif face, in thousandths. */
const WIDTHS =
	'278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 722 500 500 500 334 260 334 584'
		.split(' ')
		.map(Number);
const advance = (code: number): number => (WIDTHS[code - 32] ?? (code >= 0x2e80 ? 1000 : 556)) / 1000;
export function textWidth(text: string, size: number, bold = false): number {
	let width = 0;
	for (let i = 0; i < text.length; i++) width += advance(text.charCodeAt(i));
	return width * size * (bold ? 1.06 : 1);
}

export class EmfCanvas {
	readonly #records: Uint8Array[] = [];
	readonly #objects = new Map<string, number>();
	#selected: Record<string, string> = {};
	#color = '';

	constructor(
		readonly width: number,
		readonly height: number,
		/** Size of the picture relative to the drawing. */
		readonly scale = 1,
	) {
		const pair = (type: number, x: number, y: number): void => this.#add(type, new ByteWriter().i32(x).i32(y));
		this.#add(17, new ByteWriter().u32(8)); // anisotropic mapping
		pair(10, 0, 0);
		pair(9, Math.round(width * UNIT), Math.round(height * UNIT));
		pair(12, 0, 0);
		pair(11, this.#pixels(width), this.#pixels(height));
		this.#add(18, new ByteWriter().u32(1)); // transparent text background
		this.#add(22, new ByteWriter().u32(24)); // text sits on its baseline
		this.#add(19, new ByteWriter().u32(1));
	}
	#pixels(points: number): number {
		return Math.max(1, Math.round((points * this.scale * 96) / 72));
	}
	#add(type: number, body: ByteWriter): void {
		const data = body.toBytes();
		this.#records.push(new ByteWriter().u32(type).u32(data.length + 8).bytes(data).toBytes());
	}
	#rgb(w: ByteWriter, rgb: string): ByteWriter {
		const value = Number.parseInt(rgb, 16) || 0;
		return w.u8(value >> 16).u8(value >> 8).u8(value).u8(0);
	}
	#select(kind: string, key: string, create: (handle: number) => void): void {
		if (this.#selected[kind] === key) return;
		let handle = this.#objects.get(kind + key);
		if (handle === undefined) {
			handle = this.#objects.size + 1;
			this.#objects.set(kind + key, handle);
			create(handle);
		}
		this.#add(37, new ByteWriter().u32(handle));
		this.#selected[kind] = key;
	}
	#stock(kind: string, handle: number): void {
		if (this.#selected[kind] === 'stock') return;
		this.#add(37, new ByteWriter().u32(0x80000000 + handle));
		this.#selected[kind] = 'stock';
	}
	#pen(stroke: Stroke | undefined): void {
		if (!stroke) {
			this.#stock('pen', 8);
			return;
		}
		const width = Math.max(1, Math.round(stroke.width * UNIT));
		this.#select('pen', `${stroke.rgb} ${width}`, (handle) =>
			this.#add(38, this.#rgb(new ByteWriter().u32(handle).u32(0).i32(width).i32(0), stroke.rgb)),
		);
	}
	#brush(rgb: string | undefined): void {
		if (rgb === undefined) {
			this.#stock('brush', 5);
			return;
		}
		this.#select('brush', rgb, (handle) =>
			this.#add(39, this.#rgb(new ByteWriter().u32(handle).u32(0), rgb).u32(0)),
		);
	}
	#points(type: number, points: readonly Point[]): void {
		const list = points.map(([x, y]) => [this.#at(x), this.#at(y)] as const);
		const w = new ByteWriter();
		this.#bounds(w, list).u32(list.length);
		for (const [x, y] of list) w.i32(x).i32(y);
		this.#add(type, w);
	}
	#at(value: number): number {
		return Math.max(-0x7ffffff, Math.min(0x7ffffff, Math.round(value * UNIT) || 0));
	}
	/** Bounds are kept in pixels. */
	#bounds(w: ByteWriter, list: readonly (readonly [number, number])[]): ByteWriter {
		let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
		for (const [x, y] of list) {
			left = Math.min(left, x);
			top = Math.min(top, y);
			right = Math.max(right, x);
			bottom = Math.max(bottom, y);
		}
		for (const value of [left, top, right, bottom]) w.i32(Math.round((value / UNIT) * this.scale * (96 / 72)));
		return w;
	}

	polygon(points: readonly Point[], fill: string | undefined, stroke?: Stroke): void {
		if (points.length < 2 || (fill === undefined && !stroke)) return;
		this.#brush(fill);
		this.#pen(stroke?.dash ? undefined : stroke);
		if (fill !== undefined || !stroke?.dash) this.#points(3, points);
		if (stroke?.dash) this.polyline([...points, points[0]!], stroke);
	}
	rect(x: number, y: number, width: number, height: number, fill: string | undefined, stroke?: Stroke): void {
		this.polygon(
			[
				[x, y],
				[x + width, y],
				[x + width, y + height],
				[x, y + height],
			],
			fill,
			stroke,
		);
	}
	/** Dashes are drawn as separate lines, because pens scale them differently from one program to the next. */
	polyline(points: readonly Point[], stroke: Stroke): void {
		if (points.length < 2) return;
		this.#pen(stroke);
		if (!stroke.dash) {
			this.#points(4, points);
			return;
		}
		let index = 0;
		let left = stroke.dash[0]!;
		let part: Point[] = [points[0]!];
		let budget = 20000;
		for (let i = 1; i < points.length; i++) {
			let [x, y] = points[i - 1]!;
			const [tx, ty] = points[i]!;
			let distance = Math.hypot(tx - x, ty - y);
			while (distance > left && budget-- > 0) {
				x += ((tx - x) * left) / distance;
				y += ((ty - y) * left) / distance;
				distance -= left;
				part.push([x, y]);
				if (index % 2 === 0) this.#points(4, part);
				part = [[x, y]];
				index++;
				left = stroke.dash[index % stroke.dash.length]!;
			}
			left -= distance;
			part.push([tx, ty]);
		}
		if (index % 2 === 0 && part.length > 1) this.#points(4, part);
	}
	/** Ellipse with the given centre and radii. */
	ellipse(x: number, y: number, rx: number, ry: number, fill: string | undefined, stroke?: Stroke): void {
		this.polygon(
			Array.from({ length: 24 }, (_, i): Point => {
				const angle = (i / 12) * Math.PI;
				return [x + Math.cos(angle) * rx, y + Math.sin(angle) * ry];
			}),
			fill,
			stroke,
		);
	}
	/** A part of a bitmap, from its top left corner, drawn at a place and size. */
	image({ header, pixels, height: rows }: Bitmap, part: readonly [x: number, y: number, width: number, height: number], x: number, y: number, width: number, height: number): void {
		const [sx, sy, sw, sh] = part.map(Math.round) as [number, number, number, number];
		if (sw < 1 || sh < 1 || width <= 0 || height <= 0) return;
		const [left, top, right, bottom] = [this.#at(x), this.#at(y), this.#at(x + width), this.#at(y + height)];
		const at = 80 + header.length;
		const w = new ByteWriter();
		this.#bounds(w, [[left, top], [right, bottom]])
			.i32(left)
			.i32(top)
			.i32(sx)
			// Rows count from the bottom of the bitmap.
			.i32(rows - sy - sh)
			.i32(sw)
			.i32(sh)
			.u32(80)
			.u32(header.length)
			.u32(at)
			.u32(pixels.length)
			.u32(0)
			.u32(0x00cc0020)
			.i32(right - left)
			.i32(bottom - top)
			.bytes(header)
			.bytes(pixels);
		while (w.size % 4) w.u8(0);
		this.#add(81, w);
	}
	/** One line of text whose baseline runs through `x`, `y`. */
	text(value: string, x: number, y: number, style: TextStyle): void {
		if (!value) return;
		const { size, bold = false, italic = false, underline = false, strikethrough = false, face: typeface = 'Arial', rgb = '000000', align = 'left', vertical = false } = style;
		const text = value.slice(0, 1000);
		const width = textWidth(text, size, bold);
		const back = align === 'center' ? width / 2 : align === 'right' ? width : 0;
		const at: Point = vertical ? [x, y + back] : [x - back, y];
		this.#select('font', `${size} ${bold} ${vertical} ${italic} ${underline} ${strikethrough} ${typeface}`, (handle) => {
			const w = new ByteWriter()
				.u32(handle)
				.i32(-Math.round(size * UNIT))
				.i32(0)
				.i32(vertical ? 900 : 0)
				.i32(vertical ? 900 : 0)
				.i32(bold ? 700 : 400)
				.u8(italic ? 1 : 0)
				.u8(underline ? 1 : 0)
				.u8(strikethrough ? 1 : 0)
				.u8(0)
				.u32(0x22000000); // default precision and quality, variable pitch, sans serif
			const face = new Uint8Array(64);
			face.set(new ByteWriter().utf16(typeface.slice(0, 31)).toBytes());
			this.#add(82, w.bytes(face));
		});
		if (this.#color !== rgb) {
			this.#add(24, this.#rgb(new ByteWriter(), rgb));
			this.#color = rgb;
		}
		const chars = new ByteWriter().utf16(text).toBytes();
		const padded = new Uint8Array((chars.length + 3) & ~3);
		padded.set(chars);
		const w = new ByteWriter();
		const [px, py] = [this.#at(at[0]), this.#at(at[1])];
		const end = vertical ? [px, py - width * UNIT] : [px + width * UNIT, py];
		this.#bounds(w, [
			[px - size * UNIT, py - size * UNIT],
			[end[0]!, end[1]!],
		])
			.u32(2)
			.f32(1)
			.f32(1)
			.i32(px)
			.i32(py)
			.u32(text.length)
			.u32(76)
			.u32(0)
			.i32(0)
			.i32(0)
			.i32(-1)
			.i32(-1)
			.u32(76 + padded.length)
			.bytes(padded);
		for (let i = 0; i < text.length; i++) w.u32(Math.round(advance(text.charCodeAt(i)) * size * UNIT * (bold ? 1.06 : 1)));
		this.#add(84, w);
	}

	toBytes(): Uint8Array {
		const end = new ByteWriter().u32(14).u32(20).u32(0).u32(16).u32(20).toBytes();
		const size = 108 + this.#records.reduce((sum, record) => sum + record.length, 0) + end.length;
		const [w, h] = [this.#pixels(this.width), this.#pixels(this.height)];
		const header = new ByteWriter()
			.u32(1)
			.u32(108)
			.i32(0)
			.i32(0)
			.i32(w - 1)
			.i32(h - 1)
			.i32(0)
			.i32(0)
			.i32(Math.round(((this.width * this.scale) / 72) * 2540))
			.i32(Math.round(((this.height * this.scale) / 72) * 2540))
			.u32(0x464d4520)
			.u32(0x10000)
			.u32(size)
			.u32(this.#records.length + 2)
			.u16(this.#objects.size + 1)
			.u16(0)
			.u32(0)
			.u32(0)
			.u32(0)
			.u32(DEVICE.width)
			.u32(DEVICE.height)
			.u32(DEVICE.mmWidth)
			.u32(DEVICE.mmHeight)
			.u32(0)
			.u32(0)
			.u32(0)
			.u32(DEVICE.mmWidth * 1000)
			.u32(DEVICE.mmHeight * 1000)
			.toBytes();
		const out = new Uint8Array(size);
		let at = 0;
		for (const part of [header, ...this.#records, end]) {
			out.set(part, at);
			at += part.length;
		}
		return out;
	}
}
