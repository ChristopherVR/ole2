/**
 * Writes outlines, regions, translucent colours and text as records of an
 * enhanced metafile ([MS-EMF]). Coordinates are those of the picture, in
 * pixels of 1/96 inch.
 *
 * @module svg/emf-writer
 */

import { ByteWriter, concat } from '../ppt/writer/byte-writer.js';
import { IDENTITY, type Box, type Matrix, type Outline } from './geometry.js';

export type Rgb = readonly [red: number, green: number, blue: number];
/** A pen; widths are those of the coordinates in force. */
export interface Pen { readonly width: number; readonly cap: 'butt' | 'round' | 'square'; readonly join: 'miter' | 'round' | 'bevel'; readonly miter: number }
export interface Font { readonly face: string; readonly size: number; readonly weight: number; readonly italic: boolean; readonly underline: boolean; readonly strike: boolean }
export type Combine = 'and' | 'or' | 'without' | 'only';
export type Anchor = 'start' | 'middle' | 'end';

const R = {
	header: 1, polyBezierTo: 5, polylineTo: 6, windowExt: 9, windowOrg: 10, viewportExt: 11, viewportOrg: 12, end: 14, mapMode: 17, backMode: 18, fillMode: 19, stretchMode: 21, textAlign: 22, textColor: 24, moveTo: 27,
	saveDc: 33, restoreDc: 34, world: 35, select: 37, brush: 39, deleteObject: 40, lineTo: 54, miterLimit: 58, beginPath: 59, endPath: 60, closeFigure: 61, fillPath: 62, strokePath: 64, clipPath: 67,
	font: 82, text: 84, pen: 95, alphaBlend: 114,
} as const;
const COMBINE: Readonly<Record<Combine, number>> = { and: 1, or: 2, without: 4, only: 5 };
const CAPS = { round: 0, square: 0x100, butt: 0x200 }, JOINS = { round: 0, bevel: 0x1000, miter: 0x2000 };
const ALIGN: Readonly<Record<Anchor, number>> = { start: 0, middle: 6, end: 2 };
const NULL_BRUSH = 0x80000005, NULL_PEN = 0x80000008;
/** Units along the longer side: fine enough to enlarge the picture, small enough for programs that count in 16 bits. */
const EXTENT = 24000;
const DEVICE = { width: 1920, height: 1080, mmWidth: 508, mmHeight: 286 };
const MAX_BYTES = 64 * 1024 * 1024;

export class EmfWriter {
	readonly #records: Uint8Array[] = [];
	#bytes = 0;
	#texts = false;
	readonly #objects = new Map<string, number>();
	#state: Record<string, string> = {};
	readonly #saved: Record<string, string>[] = [];
	readonly unit: number;
	readonly #across: number;
	readonly #down: number;

	constructor(readonly width: number, readonly height: number, private readonly tooLarge: () => never) {
		this.unit = EXTENT / Math.max(width, height);
		this.#across = Math.max(1, Math.round(width));
		this.#down = Math.max(1, Math.round(height));
		this.#number(R.mapMode, 8);
		this.#pair(R.windowOrg, 0, 0);
		this.#pair(R.windowExt, Math.max(1, this.#at(width)), Math.max(1, this.#at(height)));
		this.#pair(R.viewportOrg, 0, 0);
		this.#pair(R.viewportExt, this.#across, this.#down);
		this.#number(R.backMode, 1);
		this.#number(R.stretchMode, 3);
	}
	#add(type: number, body: Uint8Array): void {
		this.#bytes += body.length + 8;
		if (this.#bytes > MAX_BYTES) this.tooLarge();
		this.#records.push(concat([new ByteWriter().u32(type).u32(body.length + 8).toBytes(), body]));
	}
	#number(type: number, value: number): void {
		this.#add(type, new ByteWriter().u32(value).toBytes());
	}
	#pair(type: number, x: number, y: number): void {
		this.#add(type, new ByteWriter().i32(x).i32(y).toBytes());
	}
	#at(value: number): number {
		return Math.max(-0x7ffffff, Math.min(0x7ffffff, Math.round(value * this.unit) || 0));
	}
	/** Write a setting only where it changes. */
	#set(name: string, key: string, write: () => void): void {
		if (this.#state[name] === key) return;
		write();
		this.#state[name] = key;
	}
	#object(kind: string, key: string, create: (handle: number) => void): void {
		this.#set(kind, key, () => {
			let handle = this.#objects.get(kind + key);
			if (handle === undefined) {
				handle = this.#objects.size + 1;
				if (handle > 60000) this.tooLarge();
				this.#objects.set(kind + key, handle);
				create(handle);
			}
			this.#number(R.select, handle);
		});
	}
	#color(w: ByteWriter, [r, g, b]: Rgb): ByteWriter {
		return w.u8(r).u8(g).u8(b).u8(0);
	}
	/** Everywhere: programs only use the bounds of a record to skip it. */
	#bounds(w: ByteWriter): ByteWriter {
		return w.i32(0).i32(0).i32(this.#across).i32(this.#down);
	}

	/** Draw with other clipping or coordinates, and return to the old ones. */
	within(draw: () => void): void {
		this.#saved.push({ ...this.#state });
		this.#add(R.saveDc, new Uint8Array(0));
		draw();
		this.#add(R.restoreDc, new ByteWriter().i32(-1).toBytes());
		this.#state = this.#saved.pop()!;
	}
	/** Coordinates of what follows, on their way to those of the picture. */
	world(m: Matrix = IDENTITY): void {
		const values = [m[0], m[1], m[2], m[3], m[4] * this.unit, m[5] * this.unit];
		this.#set('world', values.join(' '), () => {
			if (m === IDENTITY && this.#state.world === undefined) return;
			const w = new ByteWriter();
			for (const value of values) w.f32(value);
			this.#add(R.world, w.toBytes());
		});
	}
	/**
	 * PowerPoint draws a metafile without text on black first, which shows
	 * through what is translucent. One with a text record, even an empty one, it
	 * draws on the page itself.
	 */
	#blendWithPage(): void {
		if (!this.#texts) this.#characters('', 0, 0);
	}
	#characters(value: string, x: number, y: number, advances?: readonly number[]): void {
		this.#texts = true;
		const chars = new ByteWriter().utf16(value).toBytes(), padded = concat([chars, new Uint8Array(-chars.length & 3)]);
		const w = this.#bounds(new ByteWriter()).u32(2).f32(1).f32(1).i32(this.#at(x)).i32(this.#at(y)).u32(value.length).u32(76).u32(0).i32(0).i32(0).i32(-1).i32(-1).u32(advances ? 76 + padded.length : 0).bytes(padded);
		for (const advance of advances ?? []) w.u32(this.#at(advance));
		this.#add(R.text, w.toBytes());
	}
	#outline(outline: Outline): void {
		const flush = (): void => {
			if (!points.length) return;
			const w = this.#bounds(new ByteWriter()).u32(points.length / 2);
			for (const value of points) w.i32(value);
			this.#add(curved ? R.polyBezierTo : R.polylineTo, w.toBytes());
			points = [];
		};
		let points: number[] = [], curved = false;
		for (const part of outline) {
			if (part[0] === 'M' || part[0] === 'Z' || curved !== (part[0] === 'C')) flush();
			if (part[0] === 'M') this.#pair(R.moveTo, this.#at(part[1]), this.#at(part[2]));
			else if (part[0] === 'Z') this.#add(R.closeFigure, new Uint8Array(0));
			else {
				curved = part[0] === 'C';
				for (let i = 1; i < part.length; i++) points.push(this.#at(part[i] as number));
				if (points.length > 6000) flush();
			}
		}
		flush();
	}
	#path(write: () => void): void {
		this.#add(R.beginPath, new Uint8Array(0));
		write();
		this.#add(R.endPath, new Uint8Array(0));
	}
	#fillMode(evenOdd: boolean): void {
		this.#set('mode', String(evenOdd), () => this.#number(R.fillMode, evenOdd ? 1 : 2));
	}
	#pen(pen: Pen, color: Rgb): void {
		const width = Math.max(1, this.#at(pen.width));
		if (pen.join === 'miter') this.#set('miter', String(pen.miter), () => this.#number(R.miterLimit, Math.max(1, Math.round(pen.miter))));
		this.#object('pen', `${width} ${pen.cap} ${pen.join} ${color.join()}`, (handle) =>
			this.#add(R.pen, this.#color(new ByteWriter().u32(handle).u32(0).u32(0).u32(0).u32(0).u32(0x10000 | CAPS[pen.cap] | JOINS[pen.join]).u32(width).u32(0), color).u32(0).u32(0).toBytes()));
	}

	fill(outline: Outline, evenOdd: boolean, color: Rgb): void {
		this.#fillWith(color, evenOdd);
		this.#path(() => this.#outline(outline));
		this.#add(R.fillPath, this.#bounds(new ByteWriter()).toBytes());
	}
	#fillWith(color: Rgb, evenOdd = false): void {
		this.#fillMode(evenOdd);
		this.#set('pen', 'none', () => this.#number(R.select, NULL_PEN));
		this.#object('brush', color.join(), (handle) => this.#add(R.brush, this.#color(new ByteWriter().u32(handle).u32(0), color).u32(0).toBytes()));
	}
	stroke(outline: Outline, pen: Pen, color: Rgb): void {
		this.#pen(pen, color);
		this.#set('brush', 'none', () => this.#number(R.select, NULL_BRUSH));
		this.#path(() => this.#outline(outline));
		this.#add(R.strokePath, this.#bounds(new ByteWriter()).toBytes());
	}
	/** Text as shapes, for places where a program would draw letters without their transform. */
	fillText(value: string, x: number, y: number, font: Font, anchor: Anchor, color: Rgb, advances?: readonly number[]): void {
		this.#fillWith(color);
		this.#path(() => this.text(value, x, y, font, anchor, color, advances));
		this.#add(R.fillPath, this.#bounds(new ByteWriter()).toBytes());
	}
	strokeText(value: string, x: number, y: number, font: Font, anchor: Anchor, pen: Pen, color: Rgb, advances?: readonly number[]): void {
		this.#pen(pen, color);
		this.#set('brush', 'none', () => this.#number(R.select, NULL_BRUSH));
		this.#path(() => this.text(value, x, y, font, anchor, [0, 0, 0], advances));
		this.#add(R.strokePath, this.#bounds(new ByteWriter()).toBytes());
	}
	/** Limit what follows to an outline. */
	clip(outline: Outline, evenOdd: boolean, combine: Combine): void {
		this.#fillMode(evenOdd);
		this.#path(() => this.#outline(outline));
		this.#number(R.clipPath, COMBINE[combine]);
	}
	clipText(value: string, x: number, y: number, font: Font, anchor: Anchor, combine: Combine, advances?: readonly number[]): void {
		this.#fillMode(false);
		this.#path(() => this.text(value, x, y, font, anchor, [0, 0, 0], advances));
		this.#number(R.clipPath, COMBINE[combine]);
	}
	/** A bitmap of straight RGBA pixels, rows from the top, stretched over an area. */
	image(width: number, height: number, rgba: Uint8Array, area: Box, opacity = 1): void {
		const pixels = new Uint8Array(width * height * 4);
		let clear = false;
		for (let y = 0; y < height; y++)
			for (let x = 0; x < width; x++) {
				const from = (y * width + x) * 4, to = ((height - 1 - y) * width + x) * 4, alpha = Math.round(rgba[from + 3]! * opacity);
				clear ||= alpha < 255;
				for (let c = 0; c < 3; c++) pixels[to + c] = Math.round((rgba[from + 2 - c]! * alpha) / 255);
				pixels[to + 3] = alpha;
			}
		if (clear) this.#blendWithPage();
		const left = this.#at(area.left), top = this.#at(area.top);
		const w = this.#bounds(new ByteWriter()).i32(left).i32(top).i32(this.#at(area.right) - left).i32(this.#at(area.bottom) - top);
		// Opacity is kept in the pixels, so that one kind of blending is enough.
		w.u8(0).u8(0).u8(255).u8(clear ? 1 : 0).i32(0).i32(0);
		for (const value of IDENTITY) w.f32(value);
		w.u32(0xffffff).u32(0).u32(108).u32(40).u32(148).u32(pixels.length).i32(width).i32(height);
		w.u32(40).i32(width).i32(height).u16(1).u16(32).u32(0).u32(pixels.length).u32(0).u32(0).u32(0).u32(0).bytes(pixels);
		this.#add(R.alphaBlend, w.toBytes());
	}
	/** One colour over an area that the clipping limits. */
	tint(area: Box, color: Rgb, opacity: number): void {
		this.image(1, 1, Uint8Array.of(...color, 255), area, opacity);
	}
	/** `flow`: the texts of a row follow each other as wide as the reader's font makes them. */
	text(value: string, x: number, y: number, font: Font, anchor: Anchor, color: Rgb, advances?: readonly number[], flow?: 'first' | 'next'): void {
		this.#set('align', anchor + !flow, () => this.#number(R.textAlign, 24 | ALIGN[anchor] | (flow ? 1 : 0)));
		if (flow === 'first') this.#pair(R.moveTo, this.#at(x), this.#at(y));
		this.#set('text', color.join(), () => this.#add(R.textColor, this.#color(new ByteWriter(), color).toBytes()));
		this.#object('font', JSON.stringify(font), (handle) => {
			const face = new Uint8Array(64);
			face.set(new ByteWriter().utf16(font.face.slice(0, 31)).toBytes());
			const w = new ByteWriter().u32(handle).i32(-Math.max(1, this.#at(font.size))).i32(0).i32(0).i32(0).i32(font.weight);
			w.u8(font.italic ? 1 : 0).u8(font.underline ? 1 : 0).u8(font.strike ? 1 : 0).u8(1).u32(0x00040000 | 7).bytes(face);
			// An extended font: its names and its design are not known.
			this.#add(R.font, w.bytes(new Uint8Array(320 - 92 - 8 + 8)).toBytes());
		});
		this.#characters(value, x, y, advances);
	}

	toBytes(): Uint8Array {
		const end = new ByteWriter().u32(R.end).u32(20).u32(0).u32(16).u32(20).toBytes(), size = 108 + this.#bytes + end.length;
		const header = new ByteWriter().u32(R.header).u32(108).i32(0).i32(0).i32(this.#across - 1).i32(this.#down - 1).i32(0).i32(0);
		header.i32(Math.max(1, Math.round((this.width / 96) * 2540))).i32(Math.max(1, Math.round((this.height / 96) * 2540)));
		header.u32(0x464d4520).u32(0x10000).u32(size).u32(this.#records.length + 2).u16(this.#objects.size + 1).u16(0).u32(0).u32(0).u32(0);
		header.u32(DEVICE.width).u32(DEVICE.height).u32(DEVICE.mmWidth).u32(DEVICE.mmHeight).u32(0).u32(0).u32(0).u32(DEVICE.mmWidth * 1000).u32(DEVICE.mmHeight * 1000);
		return concat([header.toBytes(), ...this.#records, end]);
	}
}
