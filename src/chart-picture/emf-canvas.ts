/**
 * Draws lines, areas and text into an enhanced metafile ([MS-EMF]).
 * Coordinates are points; the file stores twentieths of a point.
 *
 * @module chart-picture/emf-canvas
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { ByteWriter } from '../ppt/writer/byte-writer.js';
import { bitmapFrom, pixelsOfBitmap, type Pixels } from './bitmap.js';
import { knownAdvance } from './font-widths.js';
import { boundsOf, colorsOf, isGradient, isPattern, isPicture, isStyled, plain, recolored, shades, type Fill, type Frame, type Pattern, type PlainFill, type StyledFill } from './paint.js';
import { bytesOf } from './metafile-budget.js';
import { clears, flatLook, reliefOf, surfaceOf, type Rgb } from './lighting.js';
import { blur, coverLine, coverSharpLine, coverPolygon, eachInside, emptyMask, lineWork, pixelsOf, type Mask } from './raster.js';
import type { XlsChartEffects, XlsChartTextEffects } from '../legacy-excel-chart-effects.js';

export type { Fill, Frame } from './paint.js';

export type Point = readonly [x: number, y: number];
export interface Stroke {
	rgb: string;
	/** Points. */
	width: number;
	/** Lengths of dashes and gaps in points. */
	dash?: readonly number[];
	/** 0 (cannot be seen) to 1. */
	opacity?: number;
	/** Corners are pointed and ends flat instead of round. */
	sharp?: boolean;
	effects?: XlsChartEffects;
}
/** A geometric pen with flat ends and mitred corners. */
const SHARP_PEN = 0x10000 | 0x200 | 0x2000;
/** Characters with the axes of their em square, in points for one em. */
export interface Letter {
	text: string;
	/** Start of the baseline. */
	x: number;
	y: number;
	across: Point;
	/** From the baseline downwards. */
	down: Point;
	face: string;
	bold?: boolean;
	italic?: boolean;
}
const LETTER = 1000;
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
	/** Turned by degrees, counter-clockwise. */
	angle?: number;
	effects?: XlsChartTextEffects;
	/** Squeezes or stretches the text to a width, in points. */
	width?: number;
}

const UNIT = 20;
/** Pixels that all shadows and the like of a picture may take together. */
const MAX_RASTER = 1e6;
/** Pixels and edges that see-through lines and fills of many colours may look at together. */
const MAX_EFFORT = 2e8;
/** Dashes of all lines together; what comes later is drawn without gaps. */
const MAX_DASHES = 300_000;
/** Bytes that repeating pictures may add. */
const MAX_REPEATED = 1 << 26;
/** Pixels times edges for one bevel. */
const MAX_WORK = 1.2e7;
/** Places in a pixel, in pixels from its middle, at which the tilt of a bevel is taken. */
const PARTS = [-0.417, -0.25, -0.083, 0.083, 0.25, 0.417];
const rgbParts = (rgb: string): Rgb => [0, 2, 4].map((at) => (Number.parseInt(rgb.slice(at, at + 2), 16) || 0) / 255) as unknown as Rgb;
const mixed = (rgb: string, ground: string, share: number): string =>
	rgbParts(rgb).map((part, i) => Math.round((part + (rgbParts(ground)[i]! - part) * share) * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
const grown = ({ x, y, w, h }: Frame, by: number): Frame => ({ x: x - by, y: y - by, w: w + by * 2, h: h + by * 2 });
/** Reference screen: 96 dots per inch. */
const DEVICE = { width: 1920, height: 1080, mmWidth: 508, mmHeight: 286 };
/** Advance widths of the printable ASCII characters of the substitute sans-serif face, in thousandths. */
const WIDTHS =
	'278 278 355 556 556 889 667 191 333 333 389 584 278 333 278 278 556 556 556 556 556 556 556 556 556 556 278 278 584 584 584 556 1015 667 667 722 722 667 611 778 722 278 500 667 556 833 722 778 667 778 722 667 611 722 667 944 667 667 611 278 278 278 469 556 333 556 556 500 556 556 278 556 556 222 222 500 222 833 556 556 556 556 333 500 278 556 500 722 500 500 500 334 260 334 584'
		.split(' ')
		.map(Number);
const advance = (code: number): number => (WIDTHS[code - 32] ?? (code >= 0x2e80 ? 1000 : 556)) / 1000;
/** Average width of other faces in relation to the substitute face. */
const FACES: Readonly<Record<string, number>> = { calibri: 0.9, aptos: 0.955, 'aptos display': 0.904, 'aptos narrow': 0.88, 'times new roman': 0.9, cambria: 0.97, garamond: 0.84, verdana: 1.15, georgia: 1.03, 'segoe ui': 1.01 };
/** Distance between lines of text in relation to the size of the font. */
const LINES: Readonly<Record<string, number>> = { calibri: 1.22, 'aptos narrow': 1.22, aptos: 1.22, cambria: 1.17, verdana: 1.215, tahoma: 1.207, georgia: 1.136, 'segoe ui': 1.33, 'courier new': 1.133, garamond: 1.125 };
export const lineHeight = (face = 'Arial'): number => LINES[face.toLowerCase()] ?? 1.15;
const FIXED_WIDTH = /^(courier|consolas|lucida console|fixedsys|terminal)/i;
/** Width of a character of a face, as a fraction of its size. */
const faceAdvance = (face: string): ((code: number) => number) => {
	if (FIXED_WIDTH.test(face)) return (code) => (code >= 0x2e80 ? 1.2 : 0.6);
	const factor = FACES[face.toLowerCase()] ?? 1;
	return (code) => advance(code) * factor;
};
export function textWidth(text: string, size: number, bold = false, face = 'Arial'): number {
	const own = faceAdvance(face);
	const name = face.toLowerCase();
	const heavy = bold && !FIXED_WIDTH.test(face) ? 1.06 : 1;
	let width = 0;
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		width += knownAdvance(name, bold, code) ?? own(code) * heavy;
	}
	return width * size;
}

/** Outlines as one: going back to the first point between them adds no area. */
export function joined(parts: readonly (readonly Point[])[]): Point[] {
	const first = parts[0]![0]!;
	return parts.flatMap((points, i) => (i ? [...points, points[0]!, first] : [...points, first]));
}
/** The parts of a line that its dashes show, up to a number of them. Returns how many there are. */
export function dashes(points: readonly Point[], dash: readonly number[], draw: (part: readonly Point[]) => void, most = 20000): number {
	let index = 0;
	let left = dash[0]!;
	let part: Point[] = [points[0]!];
	let budget = most;
	for (let i = 1; i < points.length; i++) {
		let [x, y] = points[i - 1]!;
		const [tx, ty] = points[i]!;
		let distance = Math.hypot(tx - x, ty - y);
		while (distance > left && budget-- > 0) {
			x += ((tx - x) * left) / distance;
			y += ((ty - y) * left) / distance;
			distance -= left;
			part.push([x, y]);
			if (index % 2 === 0) draw(part);
			part = [[x, y]];
			index++;
			left = dash[index % dash.length]!;
		}
		left -= distance;
		part.push([tx, ty]);
	}
	if (index % 2 === 0 && part.length > 1) draw(part);
	return index;
}

export class EmfCanvas {
	readonly #records: Uint8Array[] = [];
	readonly #objects = new Map<string, number>();
	#selected: Record<string, string> = {};
	#color = '';
	#origin: Point = [0, 0];
	/** Colour behind texts one can see through. */
	ground = 'FFFFFF';
	/** Excel draws bevels and materials in charts only where the file has both a light and a shape in space. */
	needsLight = false;
	/** Shadows and glow lie behind all shapes of a group, so that these are drawn in two rounds. */
	#round: 'all' | 'behind' | 'front' = 'all';
	#raster = 0;
	#effort = 0;
	#dashed = 0;
	#repeated = 0;
	/** What a picture does to the colours of its metafile. */
	#wound = false;
	#tint: ((rgb: string) => string) | undefined;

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
		const rgb = this.#shown(stroke.rgb);
		if (stroke.sharp && width > UNIT / 4) {
			this.#select('pen', `${rgb} ${width} sharp`, (handle) => this.#add(95, this.#rgb(new ByteWriter().u32(handle).u32(0).u32(0).u32(0).u32(0).u32(SHARP_PEN).u32(width).u32(0), rgb).u32(0).u32(0)));
			return;
		}
		this.#select('pen', `${rgb} ${width}`, (handle) =>
			this.#add(38, this.#rgb(new ByteWriter().u32(handle).u32(0).i32(width).i32(0), rgb)),
		);
	}
	#shown(rgb: string): string {
		return this.#tint ? this.#tint(rgb) : rgb;
	}
	#brush(color: string | undefined): void {
		if (color === undefined) {
			this.#stock('brush', 5);
			return;
		}
		const rgb = this.#shown(color);
		this.#select('brush', rgb, (handle) =>
			this.#add(39, this.#rgb(new ByteWriter().u32(handle).u32(0), rgb).u32(0)),
		);
	}
	/** An 8 by 8 pattern of two colours. */
	#patternBrush({ rows, ...colors }: Pattern): void {
		const [rgb, back] = [this.#shown(colors.rgb), this.#shown(colors.back)];
		this.#select('brush', `${rows.join()} ${rgb} ${back}`, (handle) => {
			const w = new ByteWriter().u32(handle).u32(0).u32(32).u32(48).u32(80).u32(32);
			w.u32(40).i32(8).i32(8).u16(1).u16(1).u32(0).u32(32).i32(0).i32(0).u32(2).u32(2);
			for (const color of [back, rgb]) {
				const value = Number.parseInt(color, 16) || 0;
				w.u8(value).u8(value >> 8).u8(value >> 16).u8(0);
			}
			// Rows of a bitmap start at the bottom and take four bytes each.
			for (const row of [...rows].reverse()) w.u8(row).u8(0).u16(0);
			this.#add(94, w);
		});
	}
	/** Draw with a clip or another origin, and return to the old state. */
	#within(prepare: () => void, draw: () => void): void {
		const [selected, color, origin] = [{ ...this.#selected }, this.#color, this.#origin];
		this.#add(33, new ByteWriter());
		prepare();
		draw();
		this.#add(34, new ByteWriter().i32(-1));
		[this.#selected, this.#color, this.#origin] = [selected, color, origin];
	}
	/** Draw only what lies in a rectangle. */
	clipped(x: number, y: number, width: number, height: number, draw: () => void): void {
		this.#within(() => {
			const [left, top] = [this.#x(x), this.#y(y)];
			this.#add(30, new ByteWriter().i32(left).i32(top).i32(this.#x(x + width)).i32(this.#y(y + height)));
		}, draw);
	}
	/** Draw so that areas an outline runs around twice are filled too. */
	winding(draw: () => void): void {
		const old = this.#wound;
		if (old) return draw();
		this.#wound = true;
		this.#within(() => this.#add(19, new ByteWriter().u32(2)), draw);
		this.#wound = old;
	}
	/** Lay pixels over the picture; the fourth byte of each says how much of it can be seen. Returns false when they take too much room. */
	laid({ width, height, rgba }: Pixels, frame: Frame): boolean {
		if (this.#round === 'behind') return true;
		this.#raster += width * height;
		if (this.#raster > MAX_RASTER) return false;
		const change = this.#tint;
		const cover = new Float32Array(width * height);
		for (let at = 0; at < cover.length; at++) cover[at] = rgba[at * 4 + 3]! / 255;
		const color = (at: number): Rgb => {
			const own = [rgba[at * 4]!, rgba[at * 4 + 1]!, rgba[at * 4 + 2]!] as const;
			return change ? rgbParts(change(own.map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase())) : [own[0] / 255, own[1] / 255, own[2] / 255];
		};
		this.#blend(pixelsOf({ frame, scale: 1, width, height, cover }, color), width, height, frame);
		return true;
	}
	/** Draw with every colour changed. */
	recolored(change: ((rgb: string) => string) | undefined, draw: () => void): void {
		const old = this.#tint;
		this.#tint = change ?? old;
		draw();
		this.#tint = old;
	}
	/** Draw with the zero point somewhere else. */
	moved(x: number, y: number, draw: () => void): void {
		const old = this.#origin;
		this.#origin = [old[0] + x, old[1] + y];
		draw();
		this.#origin = old;
	}
	/** Draw shapes whose shadows and glow lie behind all of them, and within `limits` if there are any. */
	layered(draw: () => void, limits?: Frame): void {
		const old = this.#round;
		if (old !== 'all') return draw();
		for (const round of ['behind', 'front'] as const) {
			this.#round = round;
			if (limits && round === 'behind') this.clipped(limits.x, limits.y, limits.w, limits.h, draw);
			else draw();
		}
		this.#round = old;
	}
	/** Whether only shadows and glow are drawn now. */
	get behind(): boolean {
		return this.#round === 'behind';
	}
	/** Draw shapes without shadows and glow, as samples in a legend are. */
	unshaded(draw: () => void): void {
		const old = this.#round;
		if (old !== 'behind') this.#round = 'front';
		draw();
		this.#round = old;
	}
	/** Draw only what lies in a polygon. */
	within(points: readonly Point[], draw: () => void, winding = false): void {
		this.#inside(points, draw, winding);
	}
	#inside(points: readonly Point[], draw: () => void, winding = this.#wound): void {
		this.#within(() => {
			if (winding !== this.#wound) this.#add(19, new ByteWriter().u32(winding ? 2 : 1));
			this.#add(59, new ByteWriter());
			this.#points(3, points);
			this.#add(60, new ByteWriter());
			this.#add(67, new ByteWriter().u32(1));
			if (winding !== this.#wound) this.#add(19, new ByteWriter().u32(this.#wound ? 2 : 1));
		}, draw);
	}
	#x(value: number): number {
		return this.#at(value + this.#origin[0]);
	}
	#y(value: number): number {
		return this.#at(value + this.#origin[1]);
	}
	#points(type: number, points: readonly Point[]): void {
		const list = points.map(([x, y]) => [this.#x(x), this.#y(y)] as const);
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

	// --- transparency -----------------------------------------------------------

	#mask(frame: Frame, most?: number): Mask | undefined {
		if (!(frame.w > 0 && frame.h > 0)) return undefined;
		if (this.#raster > MAX_RASTER) return undefined;
		const mask = emptyMask(frame, most);
		this.#raster += mask.width * mask.height;
		return this.#raster > MAX_RASTER ? undefined : mask;
	}
	/** Lay a bitmap over the picture whose colours are multiplied by their opacity. */
	#blend(pixels: Uint8Array, width: number, height: number, { x, y, w, h }: Frame): void {
		const [left, top, right, bottom] = [this.#x(x), this.#y(y), this.#x(x + w), this.#y(y + h)];
		if (right <= left || bottom <= top) return;
		const body = new ByteWriter();
		this.#bounds(body, [[left, top], [right, bottom]])
			.i32(left)
			.i32(top)
			.i32(right - left)
			.i32(bottom - top)
			.u32(0x01ff0000) // source over, all of its own opacity
			.i32(0)
			.i32(0);
		for (const value of [1, 0, 0, 1, 0, 0]) body.f32(value);
		body.u32(0).u32(0).u32(108).u32(40).u32(148).u32(pixels.length).i32(width).i32(height);
		body.u32(40).i32(width).i32(height).u16(1).u16(32).u32(0).u32(pixels.length).i32(0).i32(0).u32(0).u32(0).bytes(pixels);
		this.#add(114, body);
	}
	#lay(mask: Mask, rgb: string, opacity: number): void {
		const color = rgbParts(this.#shown(rgb));
		this.#blend(pixelsOf(mask, () => color, opacity), mask.width, mask.height, mask.frame);
	}
	/** Fill a mask and lay a colour over the picture through it. */
	cover(frame: Frame, fill: (mask: Mask) => void, rgb: string, opacity: number, most?: number): void {
		const mask = this.#round === 'behind' ? undefined : this.#mask(frame, most);
		if (!mask) return;
		fill(mask);
		this.#lay(mask, rgb, opacity);
	}
	/** Fill a polygon with a colour of its own at every place. Returns false when that would take too much room. */
	pixels(points: readonly Point[], color: (at: Point) => Rgb, opacity = 1): boolean {
		if (this.#round === 'behind') return true;
		const mask = this.#mask(boundsOf(points));
		if (!mask) return false;
		coverPolygon(mask, points, this.#wound);
		this.#blend(pixelsOf(mask, (at) => color([mask.frame.x + ((at % mask.width) + 0.5) / mask.scale, mask.frame.y + (Math.floor(at / mask.width) + 0.5) / mask.scale]), opacity), mask.width, mask.height, mask.frame);
		return true;
	}
	/**
	 * Fill a polygon with colours one can see through in part. `color` gets a place and the size of a
	 * pixel there, and `each` says how much work it is. Returns false when that would take too much room or time.
	 */
	sampled(points: readonly Point[], color: (x: number, y: number, step: number) => readonly [red: number, green: number, blue: number, opacity: number], most: number, each = 1): boolean {
		if (this.#round === 'behind') return true;
		const mask = this.#mask(boundsOf(points), most);
		if (!mask || !this.#affords(points.length * mask.height + each * mask.width * mask.height)) return false;
		coverPolygon(mask, points, this.#wound);
		const { frame, scale, width, height, cover } = mask;
		const colors: Rgb[] = [];
		for (let at = 0; at < width * height; at++) {
			if (cover[at]! <= 0) continue;
			const [r, g, b, opacity] = color(frame.x + ((at % width) + 0.5) / scale, frame.y + (Math.floor(at / width) + 0.5) / scale, 1 / scale);
			cover[at]! *= opacity;
			colors[at] = [r, g, b];
		}
		this.#blend(pixelsOf(mask, (at) => colors[at]!), width, height, frame);
		return true;
	}
	/** Paint the faces of one body. Those one can see through are laid over the picture together, without seams. */
	faces(parts: readonly { points: readonly Point[]; fill: Fill | undefined }[]): void {
		const seen = parts.flatMap(({ points, fill }) => (fill ? [{ points, fill }] : []));
		const mask = seen.length > 1 && seen.every(({ fill }) => isStyled(fill)) && this.#round !== 'behind' ? this.#mask(boundsOf(seen.flatMap(({ points }) => points)), 20000) : undefined;
		if (!mask || !this.#affords(seen.length * mask.width * mask.height)) {
			for (const { points, fill } of seen) this.polygon(points, fill, isStyled(fill) ? undefined : { rgb: plain(fill), width: 0.25 });
			return;
		}
		const { frame, scale, width, cover } = mask;
		const colors = new Float32Array(cover.length * 3);
		const covered = new Float32Array(cover.length);
		for (const { points, fill } of seen) {
			const { base, opacity } = fill as StyledFill;
			const color = colorsOf(base, boundsOf(points));
			const part = { ...mask, cover: new Float32Array(cover.length) };
			coverPolygon(part, points, true);
			for (let at = 0; at < cover.length; at++) {
				const share = part.cover[at]!;
				if (share <= 0) continue;
				const [red, green, blue, own] = color([frame.x + ((at % width) + 0.5) / scale, frame.y + (Math.floor(at / width) + 0.5) / scale]);
				covered[at]! += share;
				cover[at]! += share * own * opacity;
				colors[at * 3]! += red * share;
				colors[at * 3 + 1]! += green * share;
				colors[at * 3 + 2]! += blue * share;
			}
		}
		for (let at = 0; at < cover.length; at++) if (covered[at]! > 1) cover[at]! /= covered[at]!;
		this.#blend(pixelsOf(mask, (at) => [0, 1, 2].map((i) => colors[at * 3 + i]! / covered[at]!) as unknown as Rgb), width, mask.height, frame);
	}
	/** Count work; false when there is too much of it. */
	#affords(work: number): boolean {
		if (this.#effort + work > MAX_EFFORT) return false;
		this.#effort += work;
		return true;
	}
	/** Shadow and glow of a shape, which `cover` draws into a mask from its outline. */
	#outer({ shadow, glow }: XlsChartEffects, opacity: number, bounds: Frame, cover: (mask: Mask, dx: number, dy: number, wider: number) => void): void {
		if (shadow && !shadow.inner) {
			const turn = (shadow.direction * Math.PI) / 180;
			const [dx, dy] = [Math.cos(turn) * shadow.distance, Math.sin(turn) * shadow.distance];
			const mask = this.#mask(grown({ ...bounds, x: bounds.x + dx, y: bounds.y + dy }, shadow.blur + 1));
			if (mask) {
				cover(mask, dx, dy, 0);
				blur(mask, shadow.blur / 3);
				this.#lay(mask, shadow.rgb, (1 - shadow.transparency) * opacity);
			}
		}
		if (glow) {
			const mask = this.#mask(grown(bounds, glow.radius + 1));
			if (mask) {
				cover(mask, 0, 0, glow.radius / 2);
				blur(mask, glow.radius / 6);
				this.#lay(mask, glow.rgb, (1 - glow.transparency) * opacity);
			}
		}
	}
	#styled(points: readonly Point[], fill: StyledFill, stroke: Stroke | undefined, frame: Frame): void {
		const { light, material, bevel: _, ...plainEffects } = fill.effects ?? {};
		const effects: XlsChartEffects = !this.needsLight || (light !== undefined && material !== undefined) ? (fill.effects ?? {}) : plainEffects;
		if (effects.material === 'legacyWireframe') return this.polygon(points, undefined, stroke ?? { rgb: '000000', width: 0.75 });
		const look = !effects.bevel && (effects.material !== undefined || effects.light !== undefined) ? flatLook(effects, fill.opacity) : undefined;
		const base = look ? recolored(fill.base, look.color) : fill.base;
		const opacity = look?.opacity ?? fill.opacity;
		const bounds = boundsOf(points);
		if (this.#round !== 'front')
			this.#outer(effects, opacity, stroke ? grown(bounds, stroke.width / 2) : bounds, (mask, dx, dy, wider) => {
				const moved = points.map(([x, y]): Point => [x + dx, y + dy]);
				coverPolygon(mask, moved);
				if (stroke || wider) coverLine(mask, [...moved, moved[0]!], (stroke?.width ?? 0) + wider * 2);
			});
		if (this.#round === 'behind') return;
		const { softEdge = 0, shadow, bevel } = effects;
		const colors = colorsOf(base, frame);
		const spot = (mask: Mask, at: number): Point => [mask.frame.x + ((at % mask.width) + 0.5) / mask.scale, mask.frame.y + (Math.floor(at / mask.width) + 0.5) / mask.scale];
		const faded = isGradient(base) && base.stops.some(({ transparency = 0 }) => transparency > 0);
		if (softEdge) {
			const mask = this.#mask(grown(bounds, 1));
			if (!mask) return this.polygon(points, base, stroke, frame);
			coverPolygon(mask, points, this.#wound);
			// The edge moves inwards before it is blurred.
			eachInside(mask, points, softEdge * 0.875, (at) => (mask.cover[at] = 0));
			blur(mask, softEdge / 3);
			for (let i = 0; i < mask.cover.length; i++) mask.cover[i]! *= colors(spot(mask, i))[3];
			this.#blend(pixelsOf(mask, (at) => colors(spot(mask, at)) as unknown as Rgb, opacity), mask.width, mask.height, mask.frame);
			return;
		}
		// The bevel paints the whole surface, which must not be seen through it a second time.
		const lightened = bevel !== undefined && (faded || opacity < 1 || clears(effects.material)) && this.#bevel(points, bounds, colors, effects, opacity);
		if (lightened) {
			// Nothing is left to paint.
		} else if (faded || opacity < 1) {
			const mask = faded ? this.#mask(bounds, 20000) : undefined;
			if (mask) {
				coverPolygon(mask, points, this.#wound);
				for (let i = 0; i < mask.cover.length; i++) mask.cover[i]! *= colors(spot(mask, i))[3];
				this.#blend(pixelsOf(mask, (at) => colors(spot(mask, at)) as unknown as Rgb, opacity), mask.width, mask.height, mask.frame);
			} else {
				const one = { scale: 1, width: 1, height: 1, frame: bounds, cover: new Float32Array([1]) };
				this.#inside(points, () => this.#lay(one, plain(base), opacity));
			}
		} else this.polygon(points, base, undefined, frame);
		if (bevel && !lightened) this.#bevel(points, bounds, colors, effects, opacity);
		if (shadow?.inner) {
			const mask = this.#mask(grown(bounds, shadow.blur + shadow.distance + 1));
			if (mask) {
				const turn = (shadow.direction * Math.PI) / 180;
				coverPolygon(mask, points.map(([x, y]): Point => [x + Math.cos(turn) * -shadow.distance, y + Math.sin(turn) * -shadow.distance]));
				for (let i = 0; i < mask.cover.length; i++) mask.cover[i] = 1 - mask.cover[i]!;
				blur(mask, shadow.blur / 3);
				this.#inside(points, () => this.#lay(mask, shadow.rgb, 1 - shadow.transparency));
			}
		}
		if (stroke) this.polygon(points, undefined, stroke);
	}
	/** Repaint a surface as light falls on its bevel. */
	#bevel(points: readonly Point[], bounds: Frame, colors: ReturnType<typeof colorsOf>, effects: XlsChartEffects, opacity: number): boolean {
		const mask = this.#mask(bounds, Math.min(40000, MAX_WORK / points.length));
		if (!mask) return false;
		coverPolygon(mask, points, this.#wound);
		const light = surfaceOf(effects);
		const relief = reliefOf(effects.bevel!);
		const lit: Rgb[] = [];
		eachInside(mask, points, Infinity, (at, distance, right, down) => {
			// Bevels have parts that are narrower than a pixel, which shows a mixture of them.
			const found = PARTS.map((part) => relief(distance + part / mask.scale));
			const middle = relief(distance);
			const mixed = found.some((slope) => Math.abs(slope - middle) > 0.06 * (1 + middle * middle)) ? found : [middle];
			const [col, row] = [at % mask.width, Math.floor(at / mask.width)];
			const color = colors([mask.frame.x + (col + 0.5) / mask.scale, mask.frame.y + (row + 0.5) / mask.scale]);
			const sum = [0, 0, 0, 0];
			for (const slope of mixed) {
				const length = Math.hypot(slope, 1);
				const [red, green, blue, share] = light(color as unknown as Rgb, (right * slope) / length, (-down * slope) / length, 1 / length, opacity * color[3]);
				sum[0]! += red * share;
				sum[1]! += green * share;
				sum[2]! += blue * share;
				sum[3]! += share;
			}
			const all = sum[3]! || 1;
			lit[at] = [sum[0]! / all, sum[1]! / all, sum[2]! / all];
			mask.cover[at]! *= sum[3]! / mixed.length;
		});
		this.#blend(pixelsOf(mask, (at) => lit[at] ?? [0, 0, 0], 1), mask.width, mask.height, mask.frame);
		return true;
	}
	/** `frame` is the area a gradient or picture covers; that of the polygon when left out. */
	polygon(points: readonly Point[], fill: Fill | undefined, stroke?: Stroke, frame?: Frame): void {
		if (points.length < 2 || (fill === undefined && !stroke)) return;
		if (fill !== undefined && isStyled(fill)) return this.#styled(points, fill, stroke, frame ?? boundsOf(points));
		if (fill === undefined && stroke && (stroke.opacity !== undefined || stroke.effects)) return this.polyline([...points, points[0]!, ...(stroke.dash ? [] : [points[1]!])], stroke);
		if (stroke && (stroke.opacity !== undefined || stroke.effects)) {
			this.polygon(points, fill, undefined, frame);
			return this.polyline([...points, points[0]!, ...(stroke.dash ? [] : [points[1]!])], stroke);
		}
		if (this.#round === 'behind') return;
		if (typeof fill === 'object') {
			this.#paint(points, fill, frame ?? boundsOf(points));
			this.polygon(points, undefined, stroke);
			return;
		}
		this.#brush(fill);
		this.#pen(stroke?.dash ? undefined : stroke);
		if (fill !== undefined || !stroke?.dash) this.#points(3, points);
		if (stroke?.dash) this.polyline([...points, points[0]!], stroke);
	}
	/** Draw everything mirrored and then turned clockwise about a point. */
	turned(degrees: number, x: number, y: number, draw: () => void, flipH = false, flipV = false): void {
		if (!(degrees % 360) && !flipH && !flipV) return draw();
		const [cos, sin] = [Math.cos((degrees * Math.PI) / 180), Math.sin((degrees * Math.PI) / 180)];
		const [cx, cy] = [(x + this.#origin[0]) * UNIT, (y + this.#origin[1]) * UNIT];
		this.#within(() => {
			this.#add(98, new ByteWriter().u32(2));
			const [h, v] = [flipH ? -1 : 1, flipV ? -1 : 1];
			const [a, b, c, d] = [cos * h, sin * h, -sin * v, cos * v];
			this.#add(35, new ByteWriter().f32(a).f32(b).f32(c).f32(d).f32(cx - cx * a - cy * c).f32(cy - cx * b - cy * d));
		}, draw);
	}
	/** Fill several outlines as one area, with holes where they overlap. */
	area(parts: readonly (readonly Point[])[], fill: Fill, frame?: Frame): void {
		const known = parts.filter((part) => part.length > 2);
		if (known.length) this.polygon(joined(known), fill, undefined, frame);
	}
	/** Draw letters that are turned, stretched and slanted one by one, filled and outlined as one shape. */
	lettering(letters: readonly Letter[], fill: Fill | undefined, stroke: Stroke | undefined, frame: Frame): void {
		if (this.#round === 'behind' || !letters.length) return;
		const path = (): void => {
			this.#add(59, new ByteWriter());
			for (const letter of letters) this.#letter(letter);
			this.#add(35, new ByteWriter().f32(1).f32(0).f32(0).f32(1).f32(0).f32(0));
			this.#add(60, new ByteWriter());
		};
		const whole = (type: number): void => this.#add(type, new ByteWriter().i32(0).i32(0).i32(-1).i32(-1));
		const box: Point[] = [[frame.x, frame.y], [frame.x + frame.w, frame.y], [frame.x + frame.w, frame.y + frame.h], [frame.x, frame.y + frame.h]];
		const plainFill = fill === undefined || typeof fill === 'string';
		const line = stroke && !stroke.effects && !((stroke.opacity ?? 1) < 0.5) ? { rgb: stroke.rgb, width: stroke.width } : undefined;
		this.#within(() => {
			this.#add(98, new ByteWriter().u32(2));
			this.#add(19, new ByteWriter().u32(2)); // letters whose strokes overlap have no holes
		}, () => {
			if (plainFill && !line) {
				// Without an outline these are texts for every program.
				if (typeof fill === 'string') for (const letter of letters) this.#letter(letter, fill);
				this.#add(35, new ByteWriter().f32(1).f32(0).f32(0).f32(1).f32(0).f32(0));
				return;
			}
			if (!plainFill) this.#within(() => {
				path();
				this.#add(67, new ByteWriter().u32(1));
			}, () => this.polygon(box, fill, undefined, frame));
			path();
			this.#pen(line);
			this.#brush(typeof fill === 'string' ? fill : undefined);
			if (line) whole(typeof fill === 'string' ? 63 : 64);
		});
	}
	#letter({ text, x, y, across, down, face, bold = false, italic = false }: Letter, rgb = '000000'): void {
		// The letter is set at a size of 1000 units and placed by a matrix.
		const size = LETTER / UNIT;
		this.#add(35, new ByteWriter().f32((across[0] * UNIT) / LETTER).f32((across[1] * UNIT) / LETTER).f32((down[0] * UNIT) / LETTER).f32((down[1] * UNIT) / LETTER).f32((x + this.#origin[0]) * UNIT).f32((y + this.#origin[1]) * UNIT));
		const old = this.#origin;
		this.#origin = [0, 0];
		this.text(text, 0, 0, { size, bold, italic, face, rgb });
		this.#origin = old;
	}
	#paint(points: readonly Point[], fill: Exclude<PlainFill, string>, frame: Frame): void {
		this.#pen(undefined);
		if (isPattern(fill)) {
			this.#patternBrush(fill);
			this.#points(3, points);
		} else if (isPicture(fill)) {
			const { image, tile, drawing } = fill;
			if (drawing) {
				const [w, h] = tile ? [drawing.width, drawing.height] : [frame.w, frame.h];
				if (!(w * h * 400 > frame.w * frame.h) || !this.#repeats(Math.ceil(frame.w / w) * Math.ceil(frame.h / h), bytesOf(drawing.cost))) return this.polygon(points, fill.rgb);
				return this.#inside(points, () => {
					for (let y = 0; y < frame.h - 0.01; y += h) for (let x = 0; x < frame.w - 0.01; x += w) drawing.draw(this, { x: frame.x + x, y: frame.y + y, w, h });
				});
			}
			if (!image) return this.polygon(points, fill.rgb);
			// 96 pixels to the inch, as Excel tiles textures.
			const [w, h] = tile ? [image.width * 0.75, image.height * 0.75] : [frame.w, frame.h];
			if (w * h * 2500 < frame.w * frame.h || !this.#repeats(Math.ceil(frame.w / w) * Math.ceil(frame.h / h), image.pixels.length)) return this.polygon(points, fill.rgb);
			this.#inside(points, () => {
				for (let y = 0; y < frame.h - 0.01; y += h) for (let x = 0; x < frame.w - 0.01; x += w) this.image(image, [0, 0, image.width, image.height], frame.x + x, frame.y + y, w, h);
			});
		} else
			for (const [part, rgb] of shades(points, fill, frame)) {
				this.#brush(rgb);
				this.#points(3, part);
			}
	}
	rect(x: number, y: number, width: number, height: number, fill: Fill | undefined, stroke?: Stroke): void {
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
	/** A line one can see through. */
	#veil(points: readonly Point[], stroke: Stroke, opacity: number): boolean {
		const mask = this.#mask(grown(boundsOf(points), stroke.width / 2 + 0.5));
		if (!mask || !this.#affords(lineWork(mask, points, stroke.width))) return false;
		const cover = stroke.sharp ? coverSharpLine : coverLine;
		if (stroke.dash) this.#dashes(points, stroke.dash, (part) => cover(mask, part, stroke.width));
		else cover(mask, points, stroke.width);
		this.#lay(mask, stroke.rgb, opacity);
		return true;
	}
	/** Dashes are drawn as separate lines, because pens scale them differently from one program to the next. */
	polyline(points: readonly Point[], stroke: Stroke): void {
		if (points.length < 2) return;
		const { opacity = 1, effects } = stroke;
		if (effects && this.#round !== 'front')
			this.#outer(effects, opacity, grown(boundsOf(points), stroke.width / 2), (mask, dx, dy, wider) => coverLine(mask, points.map(([x, y]): Point => [x + dx, y + dy]), stroke.width + wider * 2));
		if (this.#round === 'behind') return;
		if (opacity < 1 && this.#veil(points, stroke, opacity)) return;
		this.#pen(stroke);
		if (!stroke.dash) {
			this.#points(4, points);
			return;
		}
		this.#dashes(points, stroke.dash, (part) => this.#points(4, part));
	}
	#dashes(points: readonly Point[], dash: readonly number[], draw: (part: readonly Point[]) => void): void {
		this.#dashed += dashes(points, dash, draw, Math.min(20000, MAX_DASHES - this.#dashed));
	}
	/** Whether a picture may be repeated so many times. */
	#repeats(times: number, bytes: number): boolean {
		const more = Math.max(0, times - 1) * bytes;
		if (this.#repeated + more > MAX_REPEATED) return false;
		this.#repeated += more;
		return true;
	}
	/** Ellipse with the given centre and radii. */
	ellipse(x: number, y: number, rx: number, ry: number, fill: Fill | undefined, stroke?: Stroke): void {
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
	image(bitmap: Bitmap, part: readonly [x: number, y: number, width: number, height: number], x: number, y: number, width: number, height: number): void {
		if (this.#round === 'behind') return;
		const shown = this.#tint ? this.#recoloredBitmap(bitmap, this.#tint) : bitmap;
		const { header, pixels, height: rows } = shown;
		// Recoloured pictures can come back smaller.
		const [sx, sy, sw, sh] = part.map((value, i) => Math.round((value * (i % 2 ? rows / bitmap.height : shown.width / bitmap.width)))) as [number, number, number, number];
		if (sw < 1 || sh < 1 || width <= 0 || height <= 0) return;
		const [left, top, right, bottom] = [this.#x(x), this.#y(y), this.#x(x + width), this.#y(y + height)];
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
	#recoloredBitmap(bitmap: Bitmap, change: (rgb: string) => string): Bitmap {
		const found = pixelsOfBitmap(bitmap);
		if (!found) return bitmap;
		const known = new Map<number, number>();
		const rgba = found.rgba.slice();
		for (let at = 0; at < rgba.length; at += 4) {
			const old = (rgba[at]! << 16) | (rgba[at + 1]! << 8) | rgba[at + 2]!;
			let next = known.get(old);
			if (next === undefined) {
				next = Number.parseInt(change(old.toString(16).padStart(6, '0').toUpperCase()), 16);
				if (known.size < 1 << 16) known.set(old, next);
			}
			[rgba[at], rgba[at + 1], rgba[at + 2]] = [next >> 16, (next >> 8) & 0xff, next & 0xff];
		}
		return bitmapFrom({ ...found, rgba });
	}
	/** One line of text whose baseline runs through `x`, `y`. */
	text(value: string, x: number, y: number, style: TextStyle): void {
		if (!value || this.#round === 'behind') return;
		if (style.effects) {
			const { shadow, glow, transparency = 0 } = style.effects;
			const plainStyle = { ...style, effects: undefined };
			const over = (rgb: string, clear: number, ground = this.ground): string => mixed(rgb, ground, clear);
			let below = this.ground;
			// Letters have no outline here: a blurred shadow is a paler one, and glow a rim of copies.
			if (glow)
				for (let i = 0; i < 8; i++) {
					const [dx, dy] = [Math.cos((i * Math.PI) / 4), Math.sin((i * Math.PI) / 4)].map((part) => part * Math.min(1.5, glow.radius / 4)) as [number, number];
					this.text(value, x + dx, y + dy, { ...plainStyle, rgb: over(glow.rgb, 1 - (1 - glow.transparency) / 2) });
				}
			if (shadow && !shadow.inner) {
				const turn = (shadow.direction * Math.PI) / 180;
				const faint = 1 - (1 - shadow.transparency) / (1 + shadow.blur / Math.max(1, style.size * 0.15));
				below = over(shadow.rgb, faint);
				this.text(value, x + Math.cos(turn) * shadow.distance, y + Math.sin(turn) * shadow.distance, { ...plainStyle, rgb: below });
			}
			return this.text(value, x, y, { ...plainStyle, rgb: over(style.rgb ?? '000000', transparency, below) });
		}
		const { size, bold = false, italic = false, underline = false, strikethrough = false, face: typeface = 'Arial', rgb = '000000', align = 'left', vertical = false, angle = vertical ? 90 : 0 } = style;
		const text = value.slice(0, 1000);
		const natural = textWidth(text, size, bold, typeface);
		const width = style.width ?? natural;
		const back = align === 'center' ? width / 2 : align === 'right' ? width : 0;
		const [cos, sin] = [Math.cos((angle * Math.PI) / 180), Math.sin((angle * Math.PI) / 180)];
		const at: Point = [x - back * cos, y + back * sin];
		const tenths = Math.round(angle * 10);
		this.#select('font', `${size} ${bold} ${tenths} ${italic} ${underline} ${strikethrough} ${typeface}`, (handle) => {
			const w = new ByteWriter()
				.u32(handle)
				.i32(-Math.round(size * UNIT))
				.i32(0)
				.i32(tenths)
				.i32(tenths)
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
		const shown = this.#shown(rgb);
		if (this.#color !== shown) {
			this.#add(24, this.#rgb(new ByteWriter(), shown));
			this.#color = shown;
		}
		const chars = new ByteWriter().utf16(text).toBytes();
		const padded = new Uint8Array((chars.length + 3) & ~3);
		padded.set(chars);
		const w = new ByteWriter();
		const [px, py] = [this.#x(at[0]), this.#y(at[1])];
		const end = [px + width * cos * UNIT, py - width * sin * UNIT];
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
		const factor = natural ? width / natural : 1;
		for (let i = 0; i < text.length; i++) w.u32(Math.round(textWidth(text[i]!, size, bold, typeface) * UNIT * factor));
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
