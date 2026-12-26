/**
 * Lighter and darker faces of preset shapes, such as the sides of a cube and
 * the signs on action buttons, as Excel 2007 and later draw them.
 *
 * @module object-picture/preset-shades
 */

import type { Point } from '../chart-picture/emf-canvas.js';
import type { Fill } from '../chart-picture/paint.js';
import { isGradient, isStyled } from '../chart-picture/paint.js';
import type { Contour } from './preset-path.js';

export interface Face {
	parts: Point[][];
	/** Above 0 a part of white, below 0 a part of black. */
	shade: number;
}
const LIGHT = 0.4;
const LIGHTER = 0.2;
const DARK = -0.4;
const DARKER = -0.2;

/** The way along a closed outline from one of its points to another. */
function along(outline: readonly Point[], from: Point, to: Point): Point[] {
	const nearest = ([x, y]: Point): number => {
		let [best, least] = [0, Infinity];
		outline.forEach(([a, b], i) => {
			const distance = (a - x) ** 2 + (b - y) ** 2;
			if (distance < least - 1e-9) [best, least] = [i, distance];
		});
		return best;
	};
	const [start, end] = [nearest(from), nearest(to)];
	return start <= end ? outline.slice(start, end + 1) : [...outline.slice(start), ...outline.slice(0, end + 1)];
}
/** The area between an inner line and the outline from its end back to its start. */
const behind = (outline: readonly Point[], line: readonly Point[]): Point[] => [...line, ...along(outline, line.at(-1)!, line[0]!)];

/** Faces of a shape type that differ from its colour; `contours` are those of its outline in order. */
export function facesOf(type: number, contours: readonly Contour[]): Face[] {
	const lines = contours.map(({ points }) => points);
	const [first, second, third] = lines;
	if (!first || !second) return [];
	const pick = (shade: number, ...indices: number[]): Face => ({ shade, parts: indices.flatMap((i) => (lines[i] ? [lines[i]!] : [])) });
	switch (type) {
		case 16:
			return third ? [{ shade: LIGHTER, parts: [behind(first, second)] }, { shade: DARKER, parts: [[third[0]!, ...along(first, third[1]!, second.at(-1)!)]] }] : [];
		case 22:
			return [{ shade: LIGHT, parts: [behind(first, second)] }];
		case 84: {
			const side = (a: number, b: number): Point[] => [first[a]!, first[b]!, second[b]!, second[a]!];
			if (first.length < 4 || second.length < 4) return [];
			return [{ shade: LIGHT, parts: [side(0, 1)] }, { shade: DARKER, parts: [side(1, 2)] }, { shade: DARK, parts: [side(2, 3)] }, { shade: LIGHTER, parts: [side(3, 0)] }];
		}
		case 53:
		case 54:
		case 107:
		case 108:
			return [pick(DARKER, 1, 2)];
		case 65:
			return [pick(DARKER, 1)];
		case 96:
			return [pick(DARKER, 1, 2)];
		case 97:
		case 98:
			return [pick(DARKER, 1, 4)];
		case 102:
		case 103:
		case 104:
		case 105:
			return [{ shade: DARKER, parts: [behind(first, second)] }];
		case 190:
			return third && lines[3] && lines[4] ? [{ shade: DARKER, parts: [behind(second, third), lines[3]] }, pick(DARK, 1), pick(DARK, 4)] : [];
		case 192:
			return [pick(DARK, 1), pick(LIGHT, 2), pick(LIGHT, 3)];
		case 198:
			return [pick(DARKER, 1), pick(DARK, 2)];
		default:
			return type > 190 && type <= 200 ? [pick(DARK, ...lines.map((_, i) => i).filter((i) => i && contours[i]!.closed))] : [];
	}
}
const mix = (rgb: string, shade: number): string =>
	(rgb.match(/../g) ?? [])
		.map((part) => {
			const value = Number.parseInt(part, 16);
			return Math.round(shade < 0 ? value * (1 + shade) : value + (255 - value) * shade).toString(16).padStart(2, '0');
		})
		.join('')
		.toUpperCase();
/** A fill made lighter or darker; patterns and pictures stay as they are. */
export function shadedFill(fill: Fill, shade: number): Fill {
	if (typeof fill === 'string') return mix(fill, shade);
	if (isStyled(fill)) return { ...fill, base: shadedFill(fill.base, shade) as typeof fill.base };
	return isGradient(fill) ? { ...fill, stops: fill.stops.map((stop) => ({ ...stop, rgb: mix(stop.rgb, shade) })) } : fill;
}
