/**
 * Raster operations of metafiles: those that depend on what was drawn before.
 * The pictures here are lists of shapes, so what lies below such an operation is
 * drawn into pixels first.
 *
 * Excel draws a metafile on black and on white and takes the difference for
 * transparency, in one byte that can overflow; what operations give where nothing
 * was drawn follows from that. In files that GDI+ plays, operations of pens and
 * brushes show the result on white there, half see-through.
 *
 * @module chart-picture/metafile-ground
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';
import { pixelsOfBitmap, type Pixels } from './bitmap.js';
import { dashes, type Point, type Stroke } from './emf-canvas.js';
import type { Clip } from './metafile-clip.js';
import { boundsOf, isGradient, isPattern, isPicture, isStyled, plain, type Fill, type Frame } from './paint.js';
import { coverLine, coverPolygon, coverSharpLine, lineWork, type Mask } from './raster.js';

/** `table` holds a bit for each combination of brush (4), source (2) and ground (1). */
export interface Operation {
	readonly table: number;
	/** Where it applies: an area, or lines. */
	readonly area?: readonly Point[];
	readonly winding?: boolean;
	/** Lines around the area, which it leaves out. */
	readonly rim?: { readonly parts: readonly (readonly Point[])[]; readonly stroke: Stroke };
	readonly lines?: { readonly parts: readonly (readonly Point[])[]; readonly stroke: Stroke };
	readonly brush: Fill;
	readonly source?: (x: number, y: number, step: number) => readonly [red: number, green: number, blue: number, opacity: number];
}
/** Pixels to lay over the picture; `frame` is in points. */
export interface Laid extends Pixels {
	readonly frame: Frame;
}
export const COPY = 0xcc;
/** Whether the result depends on the brush, the source or the ground. */
export const usesGround = (table: number): boolean => ((table >> 1) & 0x55) !== (table & 0x55);
export const usesSource = (table: number): boolean => ((table >> 2) & 0x33) !== (table & 0x33);
export const usesBrush = (table: number): boolean => ((table >> 4) & 0x0f) !== (table & 0x0f);
/** An operation of a pen or brush (`R2_…`, from 1) as one of three operands. */
export const tableOfPen = (operation: number): number => {
	const own = operation - 1;
	return Array.from({ length: 8 }, (_, i) => ((own >> ((i >> 2) * 2 + (i & 1))) & 1) << i).reduce((sum, bit) => sum | bit, 0);
};
function ternary(table: number, brush: number, source: number, ground: number): number {
	let out = 0;
	if (table & 0x01) out |= ~brush & ~source & ~ground;
	if (table & 0x02) out |= ~brush & ~source & ground;
	if (table & 0x04) out |= ~brush & source & ~ground;
	if (table & 0x08) out |= ~brush & source & ground;
	if (table & 0x10) out |= brush & ~source & ~ground;
	if (table & 0x20) out |= brush & ~source & ground;
	if (table & 0x40) out |= brush & source & ~ground;
	if (table & 0x80) out |= brush & source & ground;
	return out & 0xff;
}
/** A colour changed by an operation that needs nothing else. */
export const operated = (table: number, rgb: string): string => (rgb.match(/../g) ?? []).map((part) => ternary(table, Number.parseInt(part, 16), Number.parseInt(part, 16), 0).toString(16).padStart(2, '0')).join('').toUpperCase();

const MAX_PIXELS = 250_000;
/** The pixels of bitmaps, read once for each. */
const PIXELS = new WeakMap<Bitmap, { pixels: Pixels | undefined }>();
function pixelsIn(bitmap: Bitmap): Pixels | undefined {
	let found = PIXELS.get(bitmap);
	if (!found) PIXELS.set(bitmap, (found = { pixels: pixelsOfBitmap(bitmap) }));
	return found.pixels;
}
/** Pixels of the patterns of brushes to the point. */
const PATTERN_DOTS = 96 / 72;
type Rgb = readonly [red: number, green: number, blue: number];
const partsOf = (rgb: string): Rgb => [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) || 0) as unknown as Rgb;
const wrap = (value: number, size: number): number => ((Math.floor(value) % size) + size) % size;

function colorsOfFill(fill: Fill): (x: number, y: number) => Rgb {
	if (isStyled(fill)) return colorsOfFill(fill.base);
	if (typeof fill !== 'string' && isPattern(fill)) {
		const [front, back] = [partsOf(fill.rgb), partsOf(fill.back)];
		return (x, y) => ((fill.rows[wrap(y * PATTERN_DOTS, 8)]! >> (7 - wrap(x * PATTERN_DOTS, 8))) & 1 ? front : back);
	}
	const image = typeof fill !== 'string' && !isGradient(fill) && isPicture(fill) && fill.image ? pixelsIn(fill.image) : undefined;
	if (image)
		return (x, y) => {
			const at = (wrap(y * PATTERN_DOTS, image.height) * image.width + wrap(x * PATTERN_DOTS, image.width)) * 4;
			return [image.rgba[at]!, image.rgba[at + 1]!, image.rgba[at + 2]!];
		};
	const color = partsOf(plain(fill));
	return () => color;
}

/** What a metafile has drawn so far, on white and on black. */
export class Ground {
	readonly #scale: number;
	readonly #width: number;
	readonly #height: number;
	readonly #light: Uint8ClampedArray;
	readonly #dark: Uint8ClampedArray;
	readonly #clips = new Map<Clip, Uint8Array>();
	#clip: Uint8Array | undefined;
	/** Pixels that operations changed since the last time they were given out. */
	#touched: Uint8Array | undefined;
	#lettered = false;
	#winding = false;
	readonly #work: { left: number };

	/** `work` is how many pixels may be looked at. */
	constructor(width: number, height: number, work: { left: number }) {
		this.#work = work;
		this.#scale = Math.min(2, Math.sqrt(MAX_PIXELS / Math.max(1, width * height)));
		[this.#width, this.#height] = [Math.max(1, Math.ceil(width * this.#scale)), Math.max(1, Math.ceil(height * this.#scale))];
		work.left -= this.#width * this.#height;
		this.#light = new Uint8ClampedArray(this.#width * this.#height * 3).fill(255);
		this.#dark = new Uint8ClampedArray(this.#width * this.#height * 3);
	}
	/** Too much was asked for: what follows is not known. */
	get lost(): boolean {
		return this.#work.left < 0;
	}
	/** Show only what lies in a region, whose outlines are placed with `to`. */
	within(clip: Clip, to: (point: Point) => Point): void {
		if (!clip) this.#clip = undefined;
		else {
			let found = this.#clips.get(clip);
			if (!found) {
				found = new Uint8Array(this.#width * this.#height);
				for (const choice of clip) {
					const inside = new Uint8Array(found.length).fill(1);
					for (const { points, winding } of choice) {
						const mask = this.#mask({ x: 0, y: 0, w: this.#width / this.#scale, h: this.#height / this.#scale });
						if (!mask || this.#spent(points.length * this.#height)) return;
						coverPolygon(mask, points.map(to), winding);
						for (let at = 0; at < inside.length; at++) if (mask.cover[at]! < 0.5) inside[at] = 0;
					}
					for (let at = 0; at < inside.length; at++) if (inside[at]) found[at] = 1;
				}
				this.#clips.set(clip, found);
			}
			this.#clip = found;
		}
	}
	winding(draw: () => void): void {
		this.#winding = true;
		draw();
		this.#winding = false;
	}
	polygon(points: readonly Point[], fill: Fill | undefined, stroke?: Stroke): void {
		if (fill !== undefined && points.length > 2) {
			const color = colorsOfFill(fill);
			const opacity = isStyled(fill) ? fill.opacity : 1;
			this.#cover(points, (mask) => coverPolygon(mask, points, this.#winding), (at, x, y, share) => this.#lay(at, color(x, y), share * opacity));
		}
		if (stroke) this.polyline([...points, points[0]!], stroke);
	}
	polyline(points: readonly Point[], stroke: Stroke): void {
		const color = partsOf(stroke.rgb);
		this.#cover(points, (mask) => this.#line(mask, points, stroke), (at, _x, _y, share) => this.#lay(at, color, share * (stroke.opacity ?? 1)), stroke.width);
	}
	image(bitmap: Bitmap, [px, py, pw, ph]: readonly [number, number, number, number], x: number, y: number, width: number, height: number): void {
		const pixels = pixelsIn(bitmap);
		if (!pixels) return;
		const box: Point[] = [[x, y], [x + width, y], [x + width, y + height], [x, y + height]];
		this.sampled(box, (ax, ay) => {
			const at = (Math.max(0, Math.min(pixels.height - 1, Math.floor(py + ((ay - y) / height) * ph))) * pixels.width + Math.max(0, Math.min(pixels.width - 1, Math.floor(px + ((ax - x) / width) * pw)))) * 4;
			return [pixels.rgba[at]! / 255, pixels.rgba[at + 1]! / 255, pixels.rgba[at + 2]! / 255, 1];
		});
	}
	sampled(points: readonly Point[], color: (x: number, y: number, step: number) => readonly [number, number, number, number], _most?: number, each = 1): boolean {
		this.#cover(points, (mask) => coverPolygon(mask, points, this.#winding), (at, x, y, share) => {
			if (each > 16 && this.#spent(each >> 4)) return;
			const [r, g, b, opacity] = color(x, y, 1 / this.#scale);
			this.#lay(at, [r * 255, g * 255, b * 255], share * opacity);
		});
		return true;
	}
	/** Letters have no outlines here; what was changed so far must be laid below them. */
	text(): void {
		this.#lettered = true;
	}
	get lettered(): boolean {
		return this.#lettered;
	}

	/** Carry out an operation. */
	operate({ table, area, winding, rim, lines, brush, source }: Operation): void {
		const points = area ?? lines!.parts.flat();
		const color = colorsOfFill(brush);
		const [light, dark] = [this.#light, this.#dark];
		const touched = (this.#touched ??= new Uint8Array(this.#width * this.#height));
		this.#cover(points, (mask) => {
			if (area) {
				coverPolygon(mask, area, winding);
				if (!rim) return;
				const edge = { ...mask, cover: new Float32Array(mask.cover.length) };
				for (const part of rim.parts) this.#line(edge, part, rim.stroke);
				for (let at = 0; at < edge.cover.length; at++) if (edge.cover[at]! >= 0.5) mask.cover[at] = 0;
			} else for (const part of lines!.parts) this.#line(mask, part, lines!.stroke);
		}, (at, x, y, share) => {
			if (share < 0.5) return;
			const own = color(x, y);
			const from = source?.(x, y, 1 / this.#scale);
			if (from && from[3] < 0.5) return;
			for (let i = 0; i < 3; i++) {
				const s = from ? Math.round(from[i]! * 255) : 0;
				const place = at * 3 + i;
				const bright = ternary(table, own[i]!, s, light[place]!);
				const dim = ternary(table, own[i]!, s, dark[place]!);
				if (bright === light[place] && dim === dark[place]) continue;
				light[place] = bright;
				dark[place] = dim;
				touched[at] = 1;
			}
		}, lines?.stroke.width);
	}
	/** What operations have changed since the last call, as it looks now. */
	changed(exact = true): Laid | undefined {
		const touched = this.#touched;
		[this.#touched, this.#lettered] = [undefined, false];
		if (!touched) return undefined;
		let [left, top, right, bottom] = [Infinity, Infinity, 0, 0];
		for (let at = 0; at < touched.length; at++) {
			if (!touched[at]) continue;
			const col = at % this.#width;
			const row = (at - col) / this.#width;
			if (col < left) left = col;
			if (row < top) top = row;
			if (col >= right) right = col + 1;
			if (row >= bottom) bottom = row + 1;
		}
		if (!right) return undefined;
		const [width, height] = [right - left, bottom - top];
		const rgba = new Uint8Array(width * height * 4);
		for (let y = 0; y < height; y++)
			for (let x = 0; x < width; x++) {
				const at = (top + y) * this.#width + left + x;
				if (!touched[at]) continue;
				const to = (y * width + x) * 4;
				let clear = 0;
				for (let i = 0; i < 3; i++) {
					const light = this.#light[at * 3 + i]!;
					const dark = this.#dark[at * 3 + i]!;
					clear += (light - dark) / 3;
					rgba[to + i] = (light + dark) / 2;
				}
				rgba[to + 3] = (255 - Math.round(clear)) & 255;
				if (exact) continue;
				const [light, dark] = [this.#light, this.#dark].map((ground) => ground.subarray(at * 3, at * 3 + 3)) as [Uint8ClampedArray, Uint8ClampedArray];
				if (light.every((part) => part === 255) && dark.every((part) => part === 0)) rgba[to + 3] = 0;
				else if (light.some((part, i) => part !== dark[i])) rgba.set([...light, 127], to);
			}
		return { width, height, rgba, frame: { x: left / this.#scale, y: top / this.#scale, w: width / this.#scale, h: height / this.#scale } };
	}

	/** Count work; true when there is too much of it. */
	#spent(work: number): boolean {
		this.#work.left -= work;
		return this.lost;
	}
	#mask(frame: Frame): (Mask & { left: number; top: number }) | undefined {
		const scale = this.#scale;
		const [left, top] = [Math.max(0, Math.floor(frame.x * scale)), Math.max(0, Math.floor(frame.y * scale))];
		const [width, height] = [Math.min(this.#width, Math.ceil((frame.x + frame.w) * scale) + 1) - left, Math.min(this.#height, Math.ceil((frame.y + frame.h) * scale) + 1) - top];
		if (!(width > 0) || !(height > 0)) return undefined;
		if (this.#spent(width * height)) return undefined;
		return { frame: { x: left / scale, y: top / scale, w: width / scale, h: height / scale }, scale, width, height, cover: new Float32Array(width * height), left, top };
	}
	#line(mask: Mask, points: readonly Point[], stroke: Stroke): void {
		const cover = stroke.sharp ? coverSharpLine : coverLine;
		const draw = (part: readonly Point[]): void => {
			if (!this.#spent(lineWork(mask, part, stroke.width))) cover(mask, part, stroke.width);
		};
		if (stroke.dash) dashes(points, stroke.dash, draw);
		else draw(points);
	}
	#cover(points: readonly Point[], fill: (mask: Mask) => void, use: (at: number, x: number, y: number, share: number) => void, wider = 0): void {
		const { x, y, w, h } = boundsOf(points);
		const mask = this.#mask({ x: x - wider, y: y - wider, w: w + wider * 2, h: h + wider * 2 });
		if (!mask) return;
		// A path of many points costs more than its pixels.
		if (this.#spent(points.length * mask.height)) return;
		fill(mask);
		if (this.lost) return;
		const { cover, width, height, left, top, scale } = mask;
		for (let row = 0; row < height; row++)
			for (let col = 0; col < width; col++) {
				const share = cover[row * width + col]!;
				const at = (top + row) * this.#width + left + col;
				if (share > 0 && (!this.#clip || this.#clip[at])) use(at, (left + col + 0.5) / scale, (top + row + 0.5) / scale, share);
			}
	}
	#lay(at: number, color: Rgb, share: number): void {
		const [light, dark] = [this.#light, this.#dark];
		for (let i = 0; i < 3; i++) {
			const place = at * 3 + i;
			light[place] = light[place]! + (color[i]! - light[place]!) * share;
			dark[place] = dark[place]! + (color[i]! - dark[place]!) * share;
		}
	}
}
