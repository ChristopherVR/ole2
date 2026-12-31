/**
 * Draws pictures with what Excel lets one change of them: brightness, contrast,
 * grey or black and white, a transparent colour and transparency. The formulas
 * were found by comparing the pixels of pictures that Excel 16 printed.
 *
 * @module object-picture/picture-paint
 */

import { averageColor, bitmapFrom, pixelsFile, type Pixels } from '../chart-picture/bitmap.js';
import { joined, type EmfCanvas, type Point } from '../chart-picture/emf-canvas.js';
import { readMetafile, type Drawing } from '../chart-picture/metafile.js';
import { mix, type Frame } from '../chart-picture/paint.js';
import type { Bitmap } from '../ppt/edit/control-picture.js';

/** Changes of a picture, as `XlsPicture` states them. */
export interface PictureChange {
	readonly brightness?: number;
	readonly contrast?: number;
	readonly colorMode?: 'grayscale' | 'blackAndWhite';
	readonly transparentColor?: string;
	/** 0 (cannot be seen) to 1. */
	readonly opacity?: number;
}
type Rgb = readonly [red: number, green: number, blue: number];
/** Mirrored and then turned clockwise about the middle of a box, as shapes are. */
export interface Turn {
	readonly degrees: number;
	readonly flipH: boolean;
	readonly flipV: boolean;
	readonly width: number;
	readonly height: number;
}

/** The largest factor a contrast of 1 stands for. */
const MAX_GAIN = 32768;
/** Pixels of a picture one can see through in part. */
const MAX_SAMPLED = 160_000;
const MAX_TILES = 2500;
const MAX_PIXELS = 1 << 22;
const brightnessOf = ([r, g, b]: Rgb): number => 0.2126 * r + 0.7152 * g + 0.0722 * b;

/** What brightness, contrast and colour mode do to a colour, in parts of 255; undefined when they do nothing. */
export function colorChange({ brightness = 0, contrast = 0, colorMode }: PictureChange): ((color: Rgb) => Rgb) | undefined {
	if (!brightness && !contrast && !colorMode) return undefined;
	const gain = contrast <= 0 ? 1 + Math.max(-1, contrast) : Math.min(MAX_GAIN, 1 / Math.max(1 / MAX_GAIN, 1 - contrast));
	// Half of the brightness is added before the contrast changes, the other half after.
	const levels = Uint8Array.from({ length: 256 }, (_, value) => Math.round(Math.max(0, Math.min(1, (value / 255 + brightness / 2 - 0.5) * gain + 0.5 + brightness / 2)) * 255));
	const level = (value: number): number => levels[Math.round(value)]!;
	const grey = (value: number): Rgb => [value, value, value];
	if (colorMode === 'blackAndWhite') return (color) => grey(level(brightnessOf(color) < 127.5 ? 0 : 255));
	const lit = ([r, g, b]: Rgb): Rgb => [level(r), level(g), level(b)];
	return colorMode ? (color) => grey(Math.round(brightnessOf(lit(color)))) : lit;
}
const rgbOf = (value: string): Rgb => [0, 2, 4].map((at) => Number.parseInt(value.slice(at, at + 2), 16) || 0) as unknown as Rgb;
const hexOf = (color: Rgb): string => color.map((part) => Math.round(part).toString(16).padStart(2, '0')).join('').toUpperCase();

/** A picture that is ready to be drawn. */
export interface PaintedPicture {
	/** Natural size in points. */
	readonly width: number;
	readonly height: number;
	readonly pixels?: Pixels;
	readonly bitmap?: Bitmap;
	readonly drawing?: Drawing;
	readonly tint?: (rgb: string) => string;
	/** Parts of it can be seen through. */
	readonly clear: boolean;
	readonly opacity: number;
	readonly rgb: string;
}

/** Dots to the inch that a file states: PNG and JPEG hold them in different places. */
function resolutionOf(file: Uint8Array): number {
	const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
	let dots = 0;
	if (file[0] === 0x89) {
		for (let at = 8; at + 21 <= file.length; ) {
			const type = view.getUint32(at + 4);
			if (type === 0x70485973 && file[at + 16] === 1) dots = view.getUint32(at + 8) * 0.0254;
			if (type === 0x49444154) break;
			at += 12 + view.getUint32(at);
		}
	} else if (file[0] === 0xff && file.length > 18 && file[2] === 0xff && file[3] === 0xe0) dots = file[13] === 1 ? view.getUint16(14) : file[13] === 2 ? view.getUint16(14) * 2.54 : 0;
	else if (file[0] === 0x42 && file.length > 42) dots = view.getInt32(38, true) * 0.0254;
	return dots >= 1 && dots <= 10_000 ? dots : 96;
}

/** Size of a metafile in points: an EMF file states it in hundredths of a millimetre. */
function sizeOf(file: Uint8Array, { width, height }: Drawing): { width: number; height: number } {
	if (file[0] !== 1 || file[1] || file.length < 88) return { width, height };
	const view = new DataView(file.buffer, file.byteOffset, file.byteLength);
	const side = (from: number, to: number): number => ((view.getInt32(to, true) - view.getInt32(from, true)) / 2540) * 72;
	return { width: side(24, 32), height: side(28, 36) };
}
/** Read a picture file and change its colours; undefined when it cannot be drawn. */
export function openPicture(file: Uint8Array, change: PictureChange = {}): PaintedPicture | undefined {
	const recolor = colorChange(change);
	const opacity = Math.max(0, Math.min(1, change.opacity ?? 1));
	const found = pixelsFile(file);
	if (!found) {
		const drawing = readMetafile(file);
		if (!drawing) return undefined;
		// A metafile has no records for this, so its colours are mixed with those of an empty sheet.
		const tint = recolor || opacity < 1 ? (rgb: string): string => mix('FFFFFF', recolor ? hexOf(recolor(rgbOf(rgb))) : rgb, opacity) : undefined;
		return { ...sizeOf(file, drawing), drawing, ...(tint ? { tint } : {}), clear: false, opacity: 1, rgb: tint ? tint(drawing.rgb) : drawing.rgb };
	}
	const { width, height } = found;
	let { rgba } = found;
	const hole = change.transparentColor === undefined ? undefined : rgbOf(change.transparentColor);
	if (recolor || hole) {
		rgba = rgba.slice();
		for (let at = 0; at < rgba.length; at += 4) {
			const color: Rgb = [rgba[at]!, rgba[at + 1]!, rgba[at + 2]!];
			if (hole?.every((part, i) => part === color[i])) rgba[at + 3] = 0;
			else if (recolor) rgba.set(recolor(color), at);
		}
	}
	let clear = opacity < 1;
	for (let at = 3; at < rgba.length && !clear; at += 4) clear = rgba[at] !== 255;
	const pixels = { width, height, rgba };
	const bitmap = bitmapFrom(pixels);
	const scale = 72 / resolutionOf(file);
	return { width: width * scale, height: height * scale, pixels, bitmap, clear, opacity, rgb: averageColor(bitmap) };
}

/** Where a point of the drawing lies before the shape was mirrored and turned. */
export function unturned({ degrees, flipH, flipV, width, height }: Turn): (x: number, y: number) => Point {
	const [cos, sin] = [Math.cos((degrees * Math.PI) / 180), Math.sin((degrees * Math.PI) / 180)];
	return (x, y) => {
		const [dx, dy] = [x - width / 2, y - height / 2];
		const [ox, oy] = [dx * cos + dy * sin, dy * cos - dx * sin];
		return [width / 2 + (flipH ? -ox : ox), height / 2 + (flipV ? -oy : oy)];
	};
}
/**
 * The colour of a picture at a place of a shape, with the share of it that can be seen.
 * `frame` is where the picture lies in the shape; it repeats in both directions with `tile`.
 */
export function sampler({ pixels, opacity }: PaintedPicture, frame: Frame, tile: boolean, turn: Turn): ((x: number, y: number, step: number) => readonly [number, number, number, number]) | undefined {
	if (!pixels) return undefined;
	const { width, height, rgba } = pixels;
	const back = unturned(turn);
	const wrap = (value: number, size: number): number => ((value % size) + size) % size;
	return (x, y, step) => {
		// The average of what a pixel covers.
		const count = Math.max(1, Math.min(6, Math.ceil(Math.max((step * width) / frame.w, (step * height) / frame.h) - 0.25)));
		const sums = [0, 0, 0, 0];
		for (let i = 0; i < count * count; i++) {
			let [px, py] = back(x + (((i % count) + 0.5) / count - 0.5) * step, y + ((Math.floor(i / count) + 0.5) / count - 0.5) * step);
			[px, py] = [((px - frame.x) / frame.w) * width, ((py - frame.y) / frame.h) * height];
			if (tile) [px, py] = [wrap(px, width), wrap(py, height)];
			if (!(px >= 0 && px < width && py >= 0 && py < height)) continue;
			const at = (Math.floor(py) * width + Math.floor(px)) * 4;
			const share = rgba[at + 3]! / 255;
			for (let k = 0; k < 3; k++) sums[k]! += rgba[at + k]! * share;
			sums[3]! += share;
		}
		const share = sums[3]!;
		return share ? [sums[0]! / share / 255, sums[1]! / share / 255, sums[2]! / share / 255, (share / (count * count)) * opacity] : [0, 0, 0, 0];
	};
}

/**
 * Draw a picture inside outlines, whose points are those of the shape before `turn`.
 * `frame` is the place of the picture, or of one of its copies with `tile`.
 */
export function paintPicture(canvas: EmfCanvas, picture: PaintedPicture, outlines: readonly (readonly Point[])[], frame: Frame, tile: boolean, turn: Turn): void {
	const known = outlines.filter(({ length }) => length > 2);
	if (!known.length || !(frame.w > 0 && frame.h > 0)) return;
	const area = joined(known);
	const { degrees, flipH, flipV, width, height } = turn;
	const [xs, ys] = [area.map(([x]) => x), area.map(([, y]) => y)];
	const box: Frame = { x: Math.min(...xs), y: Math.min(...ys), w: 0, h: 0 };
	const [right, bottom] = [Math.max(...xs), Math.max(...ys)];
	const [columns, rows] = tile ? [Math.floor((box.x - frame.x) / frame.w), Math.floor((box.y - frame.y) / frame.h)] : [0, 0];
	const [across, down] = tile ? [Math.ceil((right - frame.x) / frame.w) - columns, Math.ceil((bottom - frame.y) / frame.h) - rows] : [1, 1];
	const turned = (draw: () => void): void => canvas.turned(degrees, width / 2, height / 2, draw, flipH, flipV);
	const { bitmap, drawing, clear, rgb, tint } = picture;
	if (across * down > MAX_TILES) return turned(() => canvas.polygon(area, rgb));
	if (clear) {
		const color = sampler(picture, frame, tile, turn)!;
		const forth = unturned({ degrees: -degrees, flipH: false, flipV: false, width, height });
		const mirrored = ([x, y]: Point): Point => forth(flipH ? width - x : x, flipV ? height - y : y);
		if (canvas.sampled(area.map(mirrored), color, MAX_SAMPLED)) return;
	}
	turned(() =>
		canvas.within(area, () =>
			canvas.recolored(tint, () => {
				for (let row = 0; row < down; row++)
					for (let column = 0; column < across; column++) {
						const place = { ...frame, x: frame.x + (columns + column) * frame.w, y: frame.y + (rows + row) * frame.h };
						if (drawing) drawing.draw(canvas, place);
						else if (bitmap) canvas.image(bitmap, [0, 0, bitmap.width, bitmap.height], place.x, place.y, place.w, place.h);
					}
			}),
		),
	);
}
