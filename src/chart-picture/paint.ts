/**
 * Fills of areas: plain colours, patterns, gradients and pictures.
 *
 * @module chart-picture/paint
 */

import type { Bitmap } from '../ppt/edit/control-picture.js';

type Point = readonly [x: number, y: number];
export interface Frame {
	x: number;
	y: number;
	w: number;
	h: number;
}
export interface Pattern {
	/** 8 rows of 8 bits; set bits show `rgb`, the others `back`. */
	rows: readonly number[];
	rgb: string;
	back: string;
}
export interface Gradient {
	/** Clockwise degrees, 0 from left to right; missing for a gradient that spreads from `center`. */
	angle?: number;
	/** Where the gradient starts, as fractions of the area. */
	center?: { x: number; y: number };
	stops: readonly { position: number; rgb: string }[];
}
export interface PictureFill {
	image: Bitmap;
	tile: boolean;
	/** Average colour, where the picture would be too small to draw. */
	rgb: string;
}
export type Fill = string | Pattern | Gradient | PictureFill;

export const isPattern = (fill: Fill): fill is Pattern => typeof fill === 'object' && 'rows' in fill;
export const isPicture = (fill: Fill): fill is PictureFill => typeof fill === 'object' && 'image' in fill;
const isGradient = (fill: Fill): fill is Gradient => typeof fill === 'object' && 'stops' in fill;

const parts = (rgb: string): number[] => [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) || 0);
const joined = (values: readonly number[]): string =>
	values
		.map((value) => Math.round(Math.max(0, Math.min(255, value))).toString(16).padStart(2, '0'))
		.join('')
		.toUpperCase();
/** A colour made darker or brighter, from 0 (black) over 1 (as it is). */
export const shaded = (rgb: string, by: number): string => joined(parts(rgb).map((value) => value * Math.max(0, by)));
export function darker(fill: Fill, by: number): Fill {
	if (typeof fill === 'string') return shaded(fill, by);
	if (isPattern(fill)) return { ...fill, rgb: shaded(fill.rgb, by), back: shaded(fill.back, by) };
	if (isGradient(fill)) return { ...fill, stops: fill.stops.map(({ position, rgb }) => ({ position, rgb: shaded(rgb, by) })) };
	return fill;
}
/** One colour that stands for a fill where only one can be used. */
export function plain(fill: Fill): string {
	if (typeof fill === 'string') return fill;
	if (isPicture(fill)) return fill.rgb;
	if (isPattern(fill)) {
		const share = fill.rows.reduce((sum, row) => sum + row.toString(2).replaceAll('0', '').length, 0) / 64;
		return mix(fill.back, fill.rgb, share);
	}
	return colorAt(fill, 0.5);
}
export const mix = (from: string, to: string, share: number): string => {
	const [a, b] = [parts(from), parts(to)];
	return joined(a.map((value, i) => value + (b[i]! - value) * share));
};
function colorAt({ stops }: Gradient, at: number): string {
	const next = stops.findIndex(({ position }) => position >= at);
	if (next < 0) return stops.at(-1)?.rgb ?? 'FFFFFF';
	const [a, b] = [stops[next - 1], stops[next]!];
	return a && b.position > a.position ? mix(a.rgb, b.rgb, (at - a.position) / (b.position - a.position)) : b.rgb;
}
export function boundsOf(points: readonly Point[]): Frame {
	let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
	for (const [x, y] of points) {
		left = Math.min(left, x);
		top = Math.min(top, y);
		right = Math.max(right, x);
		bottom = Math.max(bottom, y);
	}
	return { x: left, y: top, w: right - left, h: bottom - top };
}

/** The part of a polygon on one side of a line: where `side` is not negative. */
function cut(points: readonly Point[], side: (point: Point) => number): Point[] {
	return points.flatMap((a, i): Point[] => {
		const b = points[(i + 1) % points.length]!;
		const [u, v] = [side(a), side(b)];
		const own = u >= 0 ? [a] : [];
		if (u >= 0 === v >= 0 || u === 0 || v === 0) return own;
		const t = u / (u - v);
		return [...own, [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t]];
	});
}
const MAX_BANDS = 48;
/**
 * A gradient as polygons of one colour each. They are cut to shape here,
 * because programs differ in what they make of clipping and shading records.
 */
export function* shades(points: readonly Point[], gradient: Gradient, frame: Frame): Generator<readonly [Point[], string]> {
	const { stops, angle } = gradient;
	const spread = Math.max(...stops.map(({ rgb }, i) => (i ? Math.max(...parts(rgb).map((value, n) => Math.abs(value - parts(stops[i - 1]!.rgb)[n]!))) : 0))) * Math.max(1, stops.length - 1);
	const bands = Math.max(1, Math.min(MAX_BANDS, Math.ceil(spread / 4)));
	if (angle === undefined) {
		const { x: cx, y: cy } = gradient.center ?? { x: 0.5, y: 0.5 };
		// Smaller and smaller rectangles on top of each other, the last one at the centre.
		for (let i = 0; i < bands; i++) {
			const size = 1 - i / bands;
			const color = colorAt(gradient, 1 - (i + 0.5) / bands);
			const [left, top] = [frame.x + frame.w * cx * (1 - size), frame.y + frame.h * cy * (1 - size)];
			const [right, bottom] = [left + frame.w * size, top + frame.h * size];
			let part = [...points];
			if (i) for (const side of [(p: Point) => p[0] - left, (p: Point) => right - p[0], (p: Point) => p[1] - top, (p: Point) => bottom - p[1]]) part = cut(part, side);
			if (part.length > 2) yield [part, color];
		}
		return;
	}
	const turn = (angle * Math.PI) / 180;
	const [dx, dy] = [Math.cos(turn), Math.sin(turn)];
	const length = Math.abs(dx) * frame.w + Math.abs(dy) * frame.h || 1;
	const [cx, cy] = [frame.x + frame.w / 2, frame.y + frame.h / 2];
	const along = ([x, y]: Point): number => ((x - cx) * dx + (y - cy) * dy) / length + 0.5;
	const slack = 0.1 / length;
	for (let i = 0; i < bands; i++) {
		let part: Point[] = [...points];
		// Bands overlap a little, so that no gap shows between them.
		if (i) part = cut(part, (point) => along(point) - i / bands);
		if (i < bands - 1) part = cut(part, (point) => (i + 1) / bands + slack - along(point));
		if (part.length > 2) yield [part, colorAt(gradient, (i + 0.5) / bands)];
	}
}
