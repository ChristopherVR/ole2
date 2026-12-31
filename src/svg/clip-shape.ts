/**
 * The basic shapes of CSS that `clip-path` can have in place of a reference
 * (CSS Shapes, level 1): `circle()`, `ellipse()`, `inset()`, `polygon()` and `path()`.
 *
 * @module svg/clip-shape
 */

import { polygonOf, type Outline, type Point, type Segment } from './geometry.js';
import { shapeOf } from './shapes.js';
import { arc, length, pathData } from './values.js';

type Refuse = (what: string) => never;
export interface ClipShape {
	/** Box that the shape lies in: around the areas, or around the lines too. */
	readonly box: 'fill' | 'stroke';
	readonly evenOdd: boolean;
	/** Outline inside a box of this size, whose corner is the origin; the whole box where it is left out. */
	readonly outline?: (width: number, height: number) => Outline;
}

const BOXES: Readonly<Record<string, ClipShape['box']>> = { 'fill-box': 'fill', 'content-box': 'fill', 'padding-box': 'fill', 'stroke-box': 'stroke', 'border-box': 'stroke', 'margin-box': 'stroke' };
const SIDES: Readonly<Record<string, readonly [axis: 'x' | 'y' | 'any', share: string]>> = { left: ['x', '0%'], right: ['x', '100%'], top: ['y', '0%'], bottom: ['y', '100%'], center: ['any', '50%'] };

/** The value of `clip-path`; undefined for one that says nothing. `font` is the size that `em` refers to. */
export function clipShape(value: string, font: number, refuse: Refuse): ClipShape | undefined {
	const match = /^\s*(?:([a-z-]+)\s+)?(?:([a-z-]+)\((.*)\))?(?:\s*([a-z-]+))?\s*$/is.exec(value);
	if (!match) return undefined;
	const [, before, call, inside = '', after] = match;
	const name = before ?? after;
	if (before && after) return undefined;
	if (name && !(name in BOXES)) return name === 'view-box' ? refuse('a clip path that depends on the view box') : undefined;
	const box = BOXES[name ?? 'border-box']!;
	if (!call) return name ? { box, evenOdd: false } : undefined;
	const size = (text: string | undefined, percent: number): number => length(text, { font, percent }) ?? refuse(`the length "${text}" in a clip path`);
	const words = inside.trim().split(/\s+/).filter(Boolean);
	switch (call.toLowerCase()) {
		case 'circle':
		case 'ellipse': {
			const at = words.indexOf('at');
			const [radii, place] = at < 0 ? [words, []] : [words.slice(0, at), words.slice(at + 1)];
			if (radii.length > (call.toLowerCase() === 'circle' ? 1 : 2)) return undefined;
			return {
				box,
				evenOdd: false,
				outline: (width, height) => {
					const [cx, cy] = position(place, width, height, size, refuse);
					const sides = [[Math.abs(cx), Math.abs(width - cx)], [Math.abs(cy), Math.abs(height - cy)]] as const;
					const radius = (text: string | undefined, axis: 0 | 1 | 2): number => {
						const near = axis === 2 ? sides.flat() : sides[axis]!;
						if (text === undefined || text === 'closest-side') return Math.min(...near);
						if (text === 'farthest-side') return Math.max(...near);
						return Math.max(0, size(text, axis === 2 ? Math.hypot(width, height) / Math.SQRT2 : axis ? height : width));
					};
					const [rx, ry] = call.toLowerCase() === 'circle' ? [radius(radii[0], 2), radius(radii[0], 2)] : [radius(radii[0], 0), radius(radii[1], 1)];
					return shapeOf('ellipse', () => undefined, (key) => ({ cx, cy, rx, ry })[key]) ?? [];
				},
			};
		}
		case 'inset': {
			const at = words.indexOf('round');
			const [insets, corners] = at < 0 ? [words, []] : [words.slice(0, at), words.slice(at + 1)];
			if (!insets.length || insets.length > 4) return undefined;
			const [top, right = top, bottom = top, left = right] = insets;
			return {
				box,
				evenOdd: false,
				outline: (width, height) => {
					let [x0, y0, x1, y1] = [size(left, width), size(top, height), width - size(right, width), height - size(bottom, height)];
					// Sides that cross meet where their shares say.
					if (x0 > x1) x0 = x1 = (width * x0) / (x0 + width - x1);
					if (y0 > y1) y0 = y1 = (height * y0) / (y0 + height - y1);
					return rounded([x0, y0, x1, y1], corners.length ? radiiOf(corners, width, height, size, refuse) : undefined);
				},
			};
		}
		case 'polygon': {
			const parts = inside.split(',').map((part) => part.trim());
			const rule = /^(nonzero|evenodd)$/.exec(parts[0]!)?.[1];
			const corners = (rule ? parts.slice(1) : parts).map((part) => part.split(/\s+/));
			if (!corners.length || corners.some((corner) => corner.length !== 2)) return undefined;
			return { box, evenOdd: rule === 'evenodd', outline: (width, height) => polygonOf(corners.map(([x, y]): Point => [size(x, width), size(y, height)])) };
		}
		case 'path': {
			const parts = /^\s*(?:(nonzero|evenodd)\s*,)?\s*(["'])(.*)\2\s*$/s.exec(inside);
			if (!parts) return undefined;
			const outline = pathData(parts[3]!);
			return { box, evenOdd: parts[1] === 'evenodd', outline: () => outline };
		}
		default:
			return refuse(`the clip path ${call}()`);
	}
}
function position(words: readonly string[], width: number, height: number, size: (text: string | undefined, percent: number) => number, refuse: Refuse): Point {
	let list = words.length ? [...words] : ['center'];
	const wrong = (): never => refuse(`the place "${words.join(' ')}" in a clip path`);
	if (list.length > 2) {
		// Pairs of a side and a distance from it.
		const found: { x?: number; y?: number } = {};
		if (list.length !== 4) wrong();
		for (const [side, away] of [[list[0]!, list[1]!], [list[2]!, list[3]!]] as const) {
			const axis = SIDES[side]?.[0];
			if (axis !== 'x' && axis !== 'y') return wrong();
			const whole = axis === 'x' ? width : height;
			found[axis] = side === 'left' || side === 'top' ? size(away, whole) : whole - size(away, whole);
		}
		return found.x === undefined || found.y === undefined ? wrong() : [found.x, found.y];
	}
	const axis = (word: string | undefined): 'x' | 'y' | 'any' => SIDES[word ?? '']?.[0] ?? 'any';
	if (list.length === 1) list = axis(list[0]) === 'y' ? ['center', list[0]!] : [list[0]!, 'center'];
	else if (axis(list[0]) === 'y' || axis(list[1]) === 'x') {
		if (!SIDES[list[0]!] || !SIDES[list[1]!]) wrong();
		list.reverse();
	}
	if (axis(list[0]) === 'y' || axis(list[1]) === 'x') wrong();
	return [size(SIDES[list[0]!]?.[1] ?? list[0], width), size(SIDES[list[1]!]?.[1] ?? list[1], height)];
}
type Radii = readonly (readonly [x: number, y: number])[];
function radiiOf(words: readonly string[], width: number, height: number, size: (text: string | undefined, percent: number) => number, refuse: Refuse): Radii {
	const [across, down = across, more] = words.join(' ').split('/').map((part) => part.trim().split(/\s+/));
	if (more || across!.length > 4 || down!.length > 4) return refuse(`the corners "${words.join(' ')}" of a clip path`);
	const four = (list: readonly string[]): readonly (string | undefined)[] => [list[0], list[1] ?? list[0], list[2] ?? list[0], list[3] ?? list[1] ?? list[0]];
	const [xs, ys] = [four(across!), four(down!)];
	return xs.map((text, i) => [Math.max(0, size(text, width)), Math.max(0, size(ys[i], height))] as const);
}
/** A rectangle whose corners, from the one at the top left on clockwise, are quarters of ellipses. */
function rounded([x0, y0, x1, y1]: readonly [number, number, number, number], radii: Radii | undefined): Outline {
	if (!radii) return polygonOf([[x0, y0], [x1, y0], [x1, y1], [x0, y1]]);
	const [a, b, c, d] = radii as readonly [Radii[number], Radii[number], Radii[number], Radii[number]];
	const [w, h] = [x1 - x0, y1 - y0];
	// Corners that are too large for a side become smaller together.
	const fit = Math.min(1, ...([[w, a[0] + b[0]], [w, c[0] + d[0]], [h, a[1] + d[1]], [h, b[1] + c[1]]] as const).map(([side, sum]) => (sum > side ? side / sum : 1)));
	const corner = (from: Point, [rx, ry]: Radii[number], to: Point): Segment[] => [['L', ...from], ...(rx && ry ? arc(from[0], from[1], rx * fit, ry * fit, 0, false, true, to[0], to[1]) : ([['L', ...to]] as Segment[]))];
	const [, ...rest] = [
		...corner([x0, y0 + a[1] * fit], a, [x0 + a[0] * fit, y0]),
		...corner([x1 - b[0] * fit, y0], b, [x1, y0 + b[1] * fit]),
		...corner([x1, y1 - c[1] * fit], c, [x1 - c[0] * fit, y1]),
		...corner([x0 + d[0] * fit, y1], d, [x0, y1 - d[1] * fit]),
	];
	return [['M', x0, y0 + a[1] * fit], ...rest, ['Z']];
}
