/**
 * Splits the text of an SVG `text` element into runs of one style and place.
 *
 * @module svg/text-layout
 */

import { textWidth } from '../chart-picture/emf-canvas.js';
import { applies, type Refuse, type Style, type Styles, type SvgElement } from './document.js';
import type { Anchor, Font } from './emf-writer.js';
import { length, share } from './values.js';

export interface TextRun {
	readonly text: string;
	readonly style: Style;
	readonly x: number;
	readonly y: number;
	/** Degrees. */
	readonly turn: number;
	readonly font: Font;
	readonly anchor: Anchor;
	/** Expected width; the font of the reader decides. */
	readonly width: number;
	/** Set where the spacing is not that of the font. */
	readonly advances?: readonly number[];
	/** Of the elements inside of the text. */
	readonly opacity: number;
	/** Stretch of the letters. */
	readonly stretch: number;
	/** The runs of a row that have no place of their own. */
	readonly row: number;
}

interface Letter { char: string; readonly style: Style; readonly lift: number; readonly opacity: number; x?: number; y?: number; dx?: number; dy?: number; turn?: number }

/** Faces that Windows and Office have; the first of them in a list is taken. */
const KNOWN = new Set(
	'aptos arial|arial black|arial narrow|bahnschrift|book antiqua|bookman old style|calibri|calibri light|cambria|cambria math|candara|century|century gothic|comic sans ms|consolas|constantia|corbel|courier new|ebrima|franklin gothic medium|gabriola|gadugi|garamond|georgia|impact|lucida console|lucida sans unicode|malgun gothic|marlett|meiryo|microsoft jhenghei|microsoft sans serif|microsoft yahei|ms gothic|ms mincho|ms pgothic|palatino linotype|segoe print|segoe script|segoe ui|segoe ui light|segoe ui semibold|segoe ui symbol|segoe ui emoji|simsun|sylfaen|symbol|tahoma|times new roman|trebuchet ms|verdana|webdings|wingdings|yu gothic|yu mincho'.split('|'),
);
const REPLACED: Readonly<Record<string, string>> = {
	helvetica: 'Arial', 'helvetica neue': 'Arial', 'sans-serif': 'Arial', sans: 'Arial', 'liberation sans': 'Arial', times: 'Times New Roman', serif: 'Times New Roman', 'liberation serif': 'Times New Roman', monospace: 'Courier New', courier: 'Courier New', 'liberation mono': 'Courier New',
	'system-ui': 'Segoe UI', 'ui-sans-serif': 'Segoe UI', '-apple-system': 'Segoe UI', blinkmacsystemfont: 'Segoe UI', cursive: 'Comic Sans MS', fantasy: 'Impact', 'ui-monospace': 'Consolas', 'ui-serif': 'Times New Roman',
};
export function faceOf(list: string | undefined): string {
	const names = (list?.match(/"[^"]*"|'[^']*'|[^,]+/g) ?? []).map((name) => name.trim().replace(/^["']|["']$/g, '').trim()).filter(Boolean);
	for (const name of names) {
		const key = name.toLowerCase();
		if (KNOWN.has(key)) return name;
		if (REPLACED[key]) return REPLACED[key]!;
	}
	return names[0] ?? 'Times New Roman';
}

/** How far a part of a text is above its line; half the height of its letters for the two words. */
function raisedBy(style: Style): number {
	const shift = style['baseline-shift'], size = Number(style['font-size']);
	return shift === 'super' ? 0.56 * size : shift === 'sub' ? -0.56 * size : length(shift, { font: size, percent: size }) ?? 0;
}

export function layoutText(element: SvgElement, style: Style, styles: Styles, view: readonly [number, number], refuse: Refuse): TextRun[] {
	const letters: Letter[] = [];
	const gather = (node: SvgElement, own: Style, keep: boolean, lift: number, opacity: number): void => {
		const space = node.attributes.get('xml:space');
		if (space) keep = space === 'preserve';
		if (/^(pre|break-spaces)/.test(own['white-space'] ?? '')) keep = true;
		const start = letters.length;
		for (const child of node.children) {
			if (typeof child !== 'string') {
				if (child.name === 'textPath') refuse('text along a path');
				if ((child.name !== 'tspan' && child.name !== 'a') || !applies(child)) continue;
				const next = styles.of(child, own);
				if (next.display === 'none') continue;
				for (const name of ['filter', 'mask', 'clip-path']) if (next[name] && next[name] !== 'none') refuse(`a ${name} on a part of a text`);
				gather(child, next, keep, lift - raisedBy(next), opacity * share(next.opacity, 1));
				continue;
			}
			const change = own['text-transform'];
			const text = change === 'uppercase' ? child.toUpperCase() : change === 'lowercase' ? child.toLowerCase() : change === 'capitalize' ? child.replace(/(^|\s)(\S)/g, (_, a: string, b: string) => a + b.toUpperCase()) : child;
			for (const char of text) {
				const plain = /[\t\r\n]/.test(char) ? ' ' : char;
				if (plain === ' ' && !keep && (!letters.length || letters[letters.length - 1]!.char === ' ')) continue;
				// Accents belong to the letter before them.
				if (/\p{M}/u.test(char) && letters.length > start) { letters[letters.length - 1]!.char += char; continue; }
				letters.push({ char: plain, style: own, lift, opacity });
				if (letters.length > 100000) refuse('a text of more than 100,000 letters');
			}
		}
		const font = Number(own['font-size']), list = (name: string, percent: number): (number | undefined)[] => (node.attributes.get(name) ?? '').split(/[\s,]+/).filter(Boolean).map((value) => length(value, { font, percent }));
		// An element inside has already placed its own letters.
		const place = (name: 'x' | 'y' | 'dx' | 'dy', percent: number): void => list(name, percent).forEach((value, i) => { const letter = letters[start + i]; if (letter && value !== undefined) letter[name] ??= value; });
		place('x', view[0]);
		place('y', view[1]);
		place('dx', view[0]);
		place('dy', view[1]);
		const turns = list('rotate', 0);
		if (turns.length) for (let i = start; i < letters.length; i++) letters[i]!.turn ??= turns[Math.min(i - start, turns.length - 1)] ?? 0;
	};
	gather(element, style, false, -raisedBy(style), 1);
	if (!/^(pre|break-spaces)/.test(style['white-space'] ?? '') && element.attributes.get('xml:space') !== 'preserve') while (letters[letters.length - 1]?.char === ' ') letters.pop();
	if (!letters.length) return [];
	if (/^(vertical|tb|sideways)/.test(style['writing-mode'] ?? '')) refuse('vertical text');

	const fonts = new Map<Style, { font: Font; letter: number; word: number; lift: number }>();
	const fontOf = (own: Style): { font: Font; letter: number; word: number; lift: number } => {
		let found = fonts.get(own);
		if (found) return found;
		const size = Number(own['font-size']), weight = own['font-weight'] ?? '', line = `${own['text-decoration'] ?? ''} ${own['text-decoration-line'] ?? ''}`, lengths = { font: size, percent: size };
		if (/overline/.test(line)) refuse('a line above text');
		const base = own['alignment-baseline'] && !/^(auto|baseline)$/.test(own['alignment-baseline']) ? own['alignment-baseline'] : own['dominant-baseline'];
		if (/small-caps/.test(own['font-variant'] ?? '')) refuse('small capitals');
		const lift = base === 'middle' ? -0.26 : base === 'central' ? -0.347 : base === 'hanging' ? -0.724 : /^(text-before-edge|text-top|before-edge|top)$/.test(base ?? '') ? -0.905 : /^(text-after-edge|text-bottom|after-edge|bottom|ideographic)$/.test(base ?? '') ? 0.212 : base === 'mathematical' ? -0.45 : 0;
		found = {
			font: { face: faceOf(own['font-family']), size, weight: weight === 'bold' ? 700 : Math.max(1, Math.min(1000, Number(weight) || 400)), italic: /italic|oblique/.test(own['font-style'] ?? ''), underline: /underline/.test(line), strike: /line-through/.test(line) },
			letter: length(own['letter-spacing'], lengths) ?? 0, word: length(own['word-spacing'], lengths) ?? 0, lift: -lift * size,
		};
		fonts.set(own, found);
		return found;
	};
	const widthOf = ({ char, style: own }: Letter): number => {
		const { font, letter, word } = fontOf(own);
		return textWidth(char[0]!, font.size, font.weight >= 600, font.face) + letter + (char === ' ' || char === '\u00a0' ? word : 0);
	};

	const runs: TextRun[] = [], total = length(element.attributes.get('textLength'), { font: Number(style['font-size']), percent: view[0] });
	const natural = total === undefined ? 0 : letters.reduce((sum, item) => sum + widthOf(item), 0);
	const stretched = total !== undefined && element.attributes.get('lengthAdjust') === 'spacingAndGlyphs' && natural > 0, stretch = stretched ? total! / natural : 1, extra = total !== undefined && !stretched && letters.length > 1 ? (total - natural) / (letters.length - 1) : 0;
	let x = 0, y = 0;
	for (let start = 0, row = 0; start < letters.length; row++) {
		let end = start + 1;
		while (end < letters.length && letters[end]!.x === undefined && letters[end]!.y === undefined) end++;
		const chunk = letters.slice(start, end), first = chunk[0]!;
		x = first.x ?? x;
		y = first.y ?? y;
		const widths = chunk.map((item) => widthOf(item) * stretch + extra), rtl = first.style.direction === 'rtl', given = first.style['text-anchor'];
		const anchor: Anchor = given === 'middle' ? 'middle' : (given === 'end') !== rtl ? 'end' : 'start', sum = (from: number, to: number): number => { let value = 0; for (let i = from; i < to; i++) value += widths[i]! + (i > from || from ? chunk[i]!.dx ?? 0 : 0); return value; };
		const parts: [number, number][] = [];
		for (let from = 0, i = 1; i <= chunk.length; i++) {
			const item = chunk[i], before = chunk[i - 1]!;
			if (item && item.style === before.style && !item.dx && !item.dy && !item.turn && !before.turn) continue;
			parts.push([from, i]);
			from = i;
		}
		const whole = sum(0, chunk.length), single = parts.length === 1;
		let place = x + (first.dx ?? 0) - (single || anchor === 'start' ? 0 : anchor === 'middle' ? whole / 2 : whole);
		for (const [from, to] of parts) {
			const item = chunk[from]!, { font, letter, word, lift } = fontOf(item.style), text = chunk.slice(from, to).map(({ char }) => char).join('');
			if (from) place += item.dx ?? 0;
			y += item.dy ?? 0;
			const width = widths.slice(from, to).reduce((a, b) => a + b, 0), spaced = letter || word || extra;
			runs.push({
				text, style: item.style, x: place, y: y + lift + item.lift, opacity: item.opacity, turn: item.turn ?? 0, font, anchor: single ? anchor : 'start', width, stretch, row: item.dx || item.dy ? -1 - runs.length : row,
				// Every 16-bit unit has an entry.
				...(spaced && { advances: chunk.slice(from, to).flatMap(({ char }, i) => [widths[from + i]!, ...new Array<number>(char.length - 1).fill(0)]) }),
			});
			place += width;
		}
		x = single ? x + (first.dx ?? 0) + (anchor === 'start' ? whole : anchor === 'middle' ? whole / 2 : 0) : place;
		start = end;
	}
	return runs;
}
