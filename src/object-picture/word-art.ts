/**
 * Bends the letters of WordArt into its form. Excel bends the outlines of the
 * letters; here every letter is placed, turned, stretched and slanted as a
 * whole, so that the fonts themselves are not needed.
 *
 * @module object-picture/word-art
 */

import { textWidth, type Letter, type Point } from '../chart-picture/emf-canvas.js';
import type { XlsWordArtText } from '../legacy-excel-shape-read.js';
import { presetOutline } from './preset-path.js';

const MAX_LETTERS = 1000;
/** Text that follows one curve at its own proportions, rather than filling the room between two. */
const CURVES = new Set([144, 145, 146, 147]);
const LINE = 1.15;
const SIDE = 0.05;
/** Heights of capitals, small letters, letters with a stem and the depth of a tail, in parts of the size. */
const HEIGHTS: Readonly<Record<string, readonly [number, number, number, number]>> = {
	arial: [0.716, 0.519, 0.72, 0.21],
	'times new roman': [0.662, 0.448, 0.68, 0.215],
	calibri: [0.635, 0.467, 0.68, 0.18],
	cambria: [0.667, 0.467, 0.7, 0.21],
	georgia: [0.693, 0.482, 0.75, 0.217],
	verdana: [0.727, 0.545, 0.76, 0.205],
	tahoma: [0.727, 0.545, 0.76, 0.205],
	'trebuchet ms': [0.715, 0.523, 0.735, 0.205],
	'segoe ui': [0.701, 0.5, 0.74, 0.23],
	impact: [0.791, 0.648, 0.791, 0.11],
	'arial black': [0.716, 0.519, 0.716, 0.2],
	'comic sans ms': [0.76, 0.54, 0.775, 0.28],
	'courier new': [0.571, 0.423, 0.613, 0.188],
};

/** How far a line of text reaches above and below its baseline. */
function reach(text: string, face: string): [number, number] {
	const [capital, small, stem, tail] = HEIGHTS[face.toLowerCase()] ?? HEIGHTS['arial']!;
	let [top, bottom] = [0, 0];
	for (const letter of text) {
		if (/\s/.test(letter)) continue;
		const known = letter < '\u0250';
		top = Math.max(top, !known ? 0.85 : /[acemnopqrsuvwxyz,.;:+=~*-]/.test(letter) ? small : /[bdfhijklt()[\]{}|/\\]/.test(letter) ? stem : /[\u00c0-\u00dd]/.test(letter) ? capital + 0.19 : capital);
		bottom = Math.max(bottom, !known ? 0.12 : /[gjpqy()[\]{}|\u00e7\u00fd\u00ff]/.test(letter) ? tail : /[,;Q]/.test(letter) ? tail * 0.6 : 0.01);
	}
	return [top || capital, bottom];
}
/** Places on a line by the part of its length that lies before them, also beyond its ends. */
function walker(points: readonly Point[]): { length: number; at: (part: number) => Point } {
	const ways = [0];
	for (let i = 1; i < points.length; i++) ways.push(ways.at(-1)! + Math.hypot(points[i]![0] - points[i - 1]![0], points[i]![1] - points[i - 1]![1]));
	const length = ways.at(-1)!;
	return {
		length,
		at(part) {
			const way = part * length;
			let i = 1;
			while (i < points.length - 1 && ways[i]! < way) i++;
			const [a, b] = [points[i - 1]!, points[i] ?? points[i - 1]!];
			const span = ways[i]! - ways[i - 1]! || 1;
			const t = (way - ways[i - 1]!) / span;
			return [a[0] + (b[0] - a[0]) * t, a[1] + (b[1] - a[1]) * t];
		},
	};
}

/** The letters of WordArt of a type in its frame. */
export function wordArtLetters(type: number, { text, font = 'Arial', bold, italic }: XlsWordArtText, width: number, height: number, adjustments?: readonly (number | null | undefined)[]): Letter[] {
	const outline = presetOutline(type, width, height, adjustments);
	const curves = (outline?.parts ?? []).flatMap(({ contours }) => contours).filter(({ points }) => points.length > 1).map(({ points }) => walker(points));
	// Excel stores the end of the last paragraph too.
	const lines = text.replace(/\n$/, '').split('\n').map((line) => line.trimEnd());
	if (!curves.length || !lines.some(Boolean)) return [];
	const measure = (part: string): number => textWidth(part, 1, bold, font);
	const widths = lines.map((line) => Math.max(0.1, measure(line) - SIDE * 2));
	const widest = Math.max(...widths);
	const single = CURVES.has(type);
	const bands = single ? curves.length : Math.max(1, Math.floor(curves.length / 2));
	const bandOf = (i: number): number => (lines.length <= bands ? i : Math.floor((i * bands) / lines.length));
	const out: Letter[] = [];
	for (let band = 0; band < bands; band++) {
		const own = lines.map((_, i) => i).filter((i) => bandOf(i) === band);
		if (!own.length) continue;
		const reaches = own.map((i) => reach(lines[i]!, font));
		const [above, below] = [reaches[0]![0], reaches.at(-1)![1]];
		const deep = above + (own.length - 1) * LINE + below;
		const [top, bottom] = single ? [curves[band]!, undefined] : [curves[band * 2]!, curves[band * 2 + 1] ?? curves[band * 2]!];
		// Points for one em along a single curve.
		const scale = curves[0]!.length / widest;
		/** `down` counts in ems from the first baseline. */
		const at = (across: number, down: number): Point => {
			const a = top.at(across);
			if (bottom) {
				const b = bottom.at(across);
				const part = (down + above) / deep;
				return [a[0] + (b[0] - a[0]) * part, a[1] + (b[1] - a[1]) * part];
			}
			const [p, q] = [top.at(across - 0.01), top.at(across + 0.01)];
			const size = Math.hypot(q[0] - p[0], q[1] - p[1]) || 1;
			return [a[0] - ((q[1] - p[1]) / size) * down * scale, a[1] + ((q[0] - p[0]) / size) * down * scale];
		};
		own.forEach((index, k) => {
			const down = k * LINE;
			let pen = (widest - widths[index]!) / 2 - SIDE;
			for (const letter of lines[index]!) {
				const advance = measure(letter);
				if (letter !== ' ' && out.length < MAX_LETTERS) {
					const [from, middle, to] = [pen / widest, (pen + advance / 2) / widest, (pen + advance) / widest];
					const [a, m, b, high] = [at(from, down - 0.3), at(middle, down), at(to, down - 0.3), at(middle, down - 0.5)];
					// Letters are as wide as the form is at their middle.
					const across: Point = [(b[0] - a[0]) / (advance || 1), (b[1] - a[1]) / (advance || 1)];
					out.push({ text: letter, x: m[0] - (across[0] * advance) / 2, y: m[1] - (across[1] * advance) / 2, across, down: [(m[0] - high[0]) * 2, (m[1] - high[1]) * 2], face: font, bold, italic });
				}
				pen += advance;
			}
		});
	}
	return out;
}
