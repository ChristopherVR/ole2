/**
 * Computes the outline of a preset shape at the size and with the adjustments
 * of a drawing.
 *
 * @module object-picture/preset-path
 */

import type { Point } from '../chart-picture/emf-canvas.js';
import { calculate } from '../ppt/edit/path-arcs.js';
import { PRESETS } from './preset-table.js';

/** Lines that belong together. */
export interface Contour {
	points: Point[];
	closed: boolean;
}
/** Contours that are filled as one area, where they overlap with holes. */
export interface OutlinePart {
	contours: Contour[];
	fill: boolean;
	stroke: boolean;
}
export interface PresetOutline {
	parts: OutlinePart[];
	/** Where the text goes: left, top, right and bottom. */
	text: readonly [number, number, number, number] | undefined;
}

const UNITS = 21600;
const DEGREE = Math.PI / 180;
/** The formulas by their names in VML, as numbers of the binary format. */
const FORMULAS: Readonly<Record<string, number>> = { sum: 0, prod: 1, mid: 2, abs: 3, min: 4, max: 5, if: 6, mod: 7, atan2: 8, sin: 9, cos: 10, cosatan2: 11, sinatan2: 12, sqrt: 13, sumangle: 14, ellipse: 15, tan: 16 };
const CURVE_STEPS = 20;

/** Numbers of a path command; a missing one is zero. */
function numbersOf(text: string, value: (token: string, i: number) => number): number[] {
	const out: number[] = [];
	let open = true;
	for (const token of text.match(/,|[@#]\d+|-?\d+(?:\.\d+)?/g) ?? []) {
		if (token !== ',') {
			out.push(value(token, out.length));
			open = false;
		} else {
			if (open) out.push(0);
			open = true;
		}
	}
	if (open && out.length) out.push(0);
	else if (open && text.includes(',')) out.push(0, 0);
	return out;
}
function sweepPoints(cx: number, cy: number, rx: number, ry: number, from: number, sweep: number): Point[] {
	const steps = Math.max(1, Math.min(96, Math.ceil(Math.abs(sweep) / 0.12)));
	return Array.from({ length: steps + 1 }, (_, i): Point => {
		const angle = from + (sweep * i) / steps;
		return [cx + rx * Math.cos(angle), cy + ry * Math.sin(angle)];
	});
}

/** The outline of a shape type at a size in points; undefined for a type without one here. */
export function presetOutline(type: number, width: number, height: number, adjustments: readonly (number | null | undefined)[] = []): PresetOutline | undefined {
	const entry = PRESETS[type];
	if (entry === undefined || !(width > 0) || !(height > 0)) return undefined;
	const [adj, box, keeps, formulas, path] = entry.split('|') as [string, string, string, string, string];
	const first = adj.split(',').map(Number);
	const adjusted = (i: number): number => {
		const own = adjustments[i];
		if (typeof own !== 'number' || !Number.isFinite(own)) return first[i] ?? 0;
		// Curved arrows have no shape beyond their frame.
		return type >= 102 && type <= 105 ? Math.max(0, Math.min(UNITS, own)) : own;
	};
	// Shapes that keep their corners grow in the middle: the units follow the short side.
	const short = Math.min(width, height);
	const size = keeps ? { width: (UNITS * width) / short, height: (UNITS * height) / short } : { width: UNITS, height: UNITS };
	const guides: number[] = [];
	const value = (token: string): number => {
		if (token[0] === '@') return guides[Number(token.slice(1))] ?? 0;
		if (token[0] === '#') return adjusted(Number(token.slice(1)));
		if (token === 'width' || token === 'height') return size[token];
		return Number(token) || 0;
	};
	for (const formula of formulas ? formulas.split(';') : []) {
		const [name, ...rest] = formula.split(' ') as [string, ...string[]];
		const [a = 0, b = 0, c = 0] = rest.map(value);
		const result = name === 'val' ? a : (calculate(FORMULAS[name] ?? -1, a, b, c) ?? 0);
		guides.push(Number.isFinite(result) ? result : 0);
	}
	const [kx, ky] = [width / size.width, height / size.height];
	const [moreX, moreY] = [size.width - UNITS, size.height - UNITS];
	const place = ([x, y]: Point): Point => [x * kx, y * ky];
	/** Values of a path; written-out places beyond the middle keep their distance from the far edge. */
	const inPath = (token: string, i: number): number => {
		const plain = value(token);
		return keeps && !/^[@#]/.test(token) && plain > UNITS / 2 ? plain + (i % 2 ? moreY : moreX) : plain;
	};

	const parts: OutlinePart[] = [];
	let part: OutlinePart = { contours: [], fill: true, stroke: true };
	let at: Point = [0, 0];
	const current = (): Contour => {
		const last = part.contours.at(-1);
		if (last && !last.closed) return last;
		const next: Contour = { points: [at], closed: false };
		part.contours.push(next);
		return next;
	};
	const move = (point: Point): void => {
		at = point;
		part.contours.push({ points: [point], closed: false });
	};
	const line = (points: readonly Point[]): void => {
		if (!points.length) return;
		current().points.push(...points);
		at = points.at(-1)!;
	};
	const curve = (b: Point, c: Point, d: Point): void => {
		const a = at;
		line(
			Array.from({ length: CURVE_STEPS }, (_, i): Point => {
				const [t, u] = [(i + 1) / CURVE_STEPS, 1 - (i + 1) / CURVE_STEPS];
				const on = (k: 0 | 1): number => u ** 3 * a[k] + 3 * u * u * t * b[k] + 3 * u * t * t * c[k] + t ** 3 * d[k];
				return [on(0), on(1)];
			}),
		);
	};
	for (const [, name, text] of path.matchAll(/(nf|ns|ae|al|at|ar|wa|wr|qx|qy|[mlcxetrv])([^a-z]*)/g) as Iterable<[string, string, string]>) {
		const n = numbersOf(text, name === 'al' || name === 'ae' || name === 'v' || name === 't' ? value : inPath);
		const pairs = (relative = false): Point[] => Array.from({ length: Math.floor(n.length / 2) }, (_, i): Point => (relative ? [n[i * 2]! + at[0], n[i * 2 + 1]! + at[1]] : [n[i * 2]!, n[i * 2 + 1]!]));
		switch (name) {
			case 'm':
				move(pairs()[0] ?? [0, 0]);
				break;
			case 't':
				move(pairs(true)[0] ?? at);
				break;
			case 'l':
				line(pairs());
				break;
			case 'r':
				for (let i = 0; i + 1 < n.length; i += 2) line([[at[0] + n[i]!, at[1] + n[i + 1]!]]);
				break;
			case 'c':
			case 'v':
				for (let i = 0; i + 5 < n.length; i += 6) {
					const from = name === 'v' ? at : [0, 0];
					const [b, c, d] = [0, 2, 4].map((k): Point => [n[i + k]! + from[0]!, n[i + k + 1]! + from[1]!]) as [Point, Point, Point];
					curve(b, c, d);
				}
				break;
			case 'x': {
				const last = part.contours.at(-1);
				if (last) [last.closed, at] = [true, last.points[0]!];
				break;
			}
			case 'e':
				if (part.contours.length) parts.push(part);
				part = { contours: [], fill: true, stroke: true };
				break;
			case 'nf':
				part.fill = false;
				break;
			case 'ns':
				part.stroke = false;
				break;
			case 'ae':
			case 'al':
				for (let i = 0; i + 5 < n.length; i += 6) {
					// Angles are fixed point numbers and grow against the clock.
					const [from, sweep] = [(-n[i + 4]! / 65536) * DEGREE, Math.max(-7, Math.min(7, (-n[i + 5]! / 65536) * DEGREE))];
					const points = sweepPoints(n[i]!, n[i + 1]!, n[i + 2]!, n[i + 3]!, from, sweep);
					// Each arc of a WordArt form is a curve of its own.
					if (name === 'al' && ((!i && !part.contours.length) || type >= 136)) move(points[0]!);
					line(points);
				}
				break;
			case 'at':
			case 'ar':
			case 'wa':
			case 'wr':
				for (let i = 0; i + 7 < n.length; i += 8) {
					const [a, b, c, d, sx, sy, ex, ey] = n.slice(i, i + 8) as [number, number, number, number, number, number, number, number];
					const [cx, cy, rx, ry] = [(a + c) / 2, (b + d) / 2, Math.abs(c - a) / 2, Math.abs(d - b) / 2];
					const angle = (x: number, y: number): number => Math.atan2((y - cy) * rx, (x - cx) * ry);
					const from = angle(sx, sy);
					let sweep = angle(ex, ey) - from;
					if (name[0] === 'w') while (sweep <= 1e-9) sweep += Math.PI * 2;
					else while (sweep >= -1e-9) sweep -= Math.PI * 2;
					const points = sweepPoints(cx, cy, rx, ry, from, sweep);
					if (!i && (name === 'ar' || name === 'wr')) move(points[0]!);
					line(points);
				}
				break;
			default: {
				// Quarters of ellipses that leave along the horizontal or the vertical axis in turn.
				pairs().forEach((to, i) => {
					const alongX = (name === 'qx') === (i % 2 === 0);
					const [x, y] = at;
					const [cx, cy, rx, ry] = alongX ? [x, to[1], to[0] - x, y - to[1]] : [to[0], y, x - to[0], to[1] - y];
					line(
						Array.from({ length: CURVE_STEPS }, (_, k): Point => {
							const angle = (Math.PI / 2) * ((k + 1) / CURVE_STEPS);
							return alongX ? [cx + rx * Math.sin(angle), cy + ry * Math.cos(angle)] : [cx + rx * Math.cos(angle), cy + ry * Math.sin(angle)];
						}),
					);
				});
			}
		}
	}
	if (part.contours.length) parts.push(part);
	for (const { contours } of parts) for (const contour of contours) contour.points = contour.points.map(place);
	// Three boxes are those of the least, the middle and the greatest adjustment.
	const boxes = box.split(' ')[0]!.split(';').map((item) => (item ? numbersOf(item, inPath) : []));
	const way = boxes.length < 3 ? 0 : Math.max(0, Math.min(2, (adjusted(0) * 2) / (type >= 8 && type <= 11 ? UNITS / 2 : UNITS)));
	const [low, high] = [boxes[Math.floor(way)]!, boxes[Math.ceil(way)] ?? []];
	const edges = low.map((from, i) => from + ((high[i] ?? from) - from) * (way % 1));
	// The text of a cross goes along its longer bar.
	if (type === 11 && width >= height) [edges[0], edges[2]] = [0, size.width];
	else if (type === 11) [edges[1], edges[3]] = [0, size.height];
	const [a, b] = edges.length === 4 ? [place([edges[0]!, edges[1]!]), place([edges[2]!, edges[3]!])] : [];
	return { parts, text: a && b && b[0] > a[0] && b[1] > a[1] ? [a[0], a[1], b[0], b[1]] : undefined };
}
/** First adjustments of a shape type. */
export const firstAdjustments = (type: number): number[] => (PRESETS[type]?.split('|')[0] || '').split(',').filter(Boolean).map(Number);
