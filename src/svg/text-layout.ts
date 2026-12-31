/**
 * Splits the text of an SVG `text` element into runs of one style and place.
 *
 * @module svg/text-layout
 */

import { textWidth } from '../chart-picture/emf-canvas.js';
import { applies, type Refuse, type Style, type Styles, type SvgElement } from './document.js';
import type { Anchor, Font } from './emf-writer.js';
import { letterAdvance } from './italic-widths.js';
import type { TextLine } from './text-path.js';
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

interface Letter { char: string; readonly style: Style; readonly lift: number; readonly opacity: number; x?: number; y?: number; dx?: number; dy?: number; turn?: number; /** The path that it stands on. */ readonly line?: TextLine | undefined; /** Starts a line of its own: on a path, or after one. */ fresh?: boolean; /** What `textLength` adds behind it, and how much it stretches it. */ extra?: number; stretch?: number; /** The part with a length of its own that it is in. */ within?: object }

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

/** Half of what the letters of a face reach above the line more than below it: where the middle of vertical text is. */
const HEIGHTS: Readonly<Record<string, number>> = {
	arial: 0.3465, 'arial black': 0.3955, 'arial narrow': 0.356, bahnschrift: 0.294, 'book antiqua': 0.339, 'bookman old style': 0.3315, calibri: 0.3415, 'calibri light': 0.3415, cambria: 0.364, candara: 0.3415, century: 0.385, 'century gothic': 0.3755, 'comic sans ms': 0.405, consolas: 0.3345, constantia: 0.3415, corbel: 0.3415, 'courier new': 0.2665,
	'franklin gothic medium': 0.35, garamond: 0.2995, georgia: 0.349, impact: 0.399, 'lucida console': 0.289, 'lucida sans unicode': 0.3285, 'microsoft sans serif': 0.356, 'palatino linotype': 0.3755, 'segoe ui': 0.414, 'segoe ui light': 0.414, 'segoe ui semibold': 0.414, sylfaen: 0.3485, tahoma: 0.3965, 'times new roman': 0.3375, 'trebuchet ms': 0.3585, verdana: 0.3975,
};
/** Letters that lie on their side in vertical text; ideographs and some signs stand upright, as their font says. */
const LIES = /^[\u0020-\u00a6\u00a8\u00aa-\u00ad\u00af\u00b0\u00b2-\u00bb\u00bf-\u00d6\u00d8-\u00f6\u00f8-\u02e9\u0370-\u058f\u1e00-\u1fff\u2000-\u2015\u2017-\u201f\u2022-\u202f\u20ac][\u0300-\u036f]*$/;
function standing(letters: readonly Letter[], central: boolean, refuse: Refuse): void {
	for (const { style: own, line, turn, char } of letters) {
		if (line) refuse('vertical text along a path');
		if (turn) refuse('turned letters in vertical text');
		if (!central) continue;
		if (/underline|line-through/.test(`${own['text-decoration'] ?? ''} ${own['text-decoration-line'] ?? ''}`)) refuse('a line along vertical text');
		if (own['text-orientation'] === 'upright' || (own['text-orientation'] !== 'sideways' && !LIES.test(char))) refuse('upright letters in vertical text');
	}
}
/** A letter on a path: its middle stands on the line there, and turns around it. */
function standingAt(line: TextLine, middle: number, half: number, down: number, turn: number): { x: number; y: number; turn: number } | undefined {
	const found = line.path.at(middle);
	if (!found) return undefined;
	const { place: [px, py], way: [dx, dy] } = found, own = Math.atan2(dy, dx) + (turn * Math.PI) / 180, [cos, sin] = [Math.cos(own), Math.sin(own)];
	return { x: px - sin * down - cos * half, y: py + cos * down - sin * half, turn: (own * 180) / Math.PI };
}

export function layoutText(element: SvgElement, style: Style, styles: Styles, view: readonly [number, number], refuse: Refuse, pathOf: (element: SvgElement) => TextLine | undefined): TextRun[] {
	const letters: Letter[] = [];
	/** The path that ended just before. */
	let after: TextLine | undefined;
	const lengths: { from: number; to: number; given: string; own: Style; whole: boolean }[] = [];
	const gather = (node: SvgElement, own: Style, keep: boolean, lift: number, opacity: number, line?: TextLine): void => {
		const space = node.attributes.get('xml:space');
		if (space) keep = space === 'preserve';
		if (/^(pre|break-spaces)/.test(own['white-space'] ?? '')) keep = true;
		const start = letters.length;
		for (const child of node.children) {
			if (typeof child !== 'string') {
				const path = child.name === 'textPath' && !line;
				if ((child.name !== 'tspan' && child.name !== 'a' && !path) || !applies(child)) continue;
				const next = styles.of(child, own);
				if (next.display === 'none') continue;
				for (const name of ['filter', 'mask', 'clip-path']) if (next[name] && next[name] !== 'none') refuse(`a ${name} on a part of a text`);
				const way = path ? pathOf(child) ?? 'none' : line, first = letters.length;
				gather(child, next, keep, lift - raisedBy(next), opacity * share(next.opacity, 1), way === 'none' ? undefined : way);
				if (way === 'none') letters.length = first;
				else if (path) { if (letters[first]) letters[first]!.fresh = true; after = way; }
				continue;
			}
			const change = own['text-transform'];
			const text = change === 'uppercase' ? child.toUpperCase() : change === 'lowercase' ? child.toLowerCase() : change === 'capitalize' ? child.replace(/(^|\s)(\S)/g, (_, a: string, b: string) => a + b.toUpperCase()) : child;
			for (const char of text) {
				const plain = /[\t\r\n]/.test(char) ? ' ' : char;
				if (plain === ' ' && !keep && (!letters.length || letters[letters.length - 1]!.char === ' ')) continue;
				// Accents belong to the letter before them.
				if (/\p{M}/u.test(char) && letters.length > start) { letters[letters.length - 1]!.char += char; continue; }
				letters.push({ char: plain, style: own, lift, opacity, line, ...(after && { fresh: true }) });
				after = undefined;
				if (letters.length > 100000) refuse('a text of more than 100,000 letters');
			}
		}
		const given = node.attributes.get('textLength');
		if (given !== undefined) lengths.push({ from: start, to: letters.length, given, own, whole: node.attributes.get('lengthAdjust') === 'spacingAndGlyphs' });
		// These attributes are none of the element for paths.
		if (node.name === 'textPath') return;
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
	const mode = style['writing-mode'] ?? '', vertical = /^(vertical|tb|sideways)/.test(mode), way = mode === 'sideways-lr' ? -1 : 1, central = vertical && !mode.startsWith('sideways');
	if (letters.some((letter) => (letter.style['writing-mode'] ?? '') !== mode)) refuse('text of several directions');
	if (vertical) standing(letters, central, refuse);

	const fonts = new Map<Style, { font: Font; letter: number; word: number; lift: number }>();
	const fontOf = (own: Style): { font: Font; letter: number; word: number; lift: number } => {
		let found = fonts.get(own);
		if (found) return found;
		const size = Number(own['font-size']), weight = own['font-weight'] ?? '', line = `${own['text-decoration'] ?? ''} ${own['text-decoration-line'] ?? ''}`, lengths = { font: size, percent: size };
		if (/overline/.test(line)) refuse('a line above text');
		const base = own['alignment-baseline'] && !/^(auto|baseline)$/.test(own['alignment-baseline']) ? own['alignment-baseline'] : own['dominant-baseline'];
		if (/small-caps/.test(own['font-variant'] ?? '')) refuse('small capitals');
		const centre = central ? HEIGHTS[faceOf(own['font-family']).toLowerCase()] ?? refuse('vertical text in a font whose height is not known here') : 0.347;
		const lift = (base === undefined || base === 'auto') && central ? -centre : base === 'middle' ? -0.26 : base === 'central' ? -centre : base === 'hanging' ? -0.724 : /^(text-before-edge|text-top|before-edge|top)$/.test(base ?? '') ? -0.905 : /^(text-after-edge|text-bottom|after-edge|bottom|ideographic)$/.test(base ?? '') ? 0.212 : base === 'mathematical' ? -0.45 : 0;
		found = {
			font: { face: faceOf(own['font-family']), size, weight: weight === 'bold' ? 700 : Math.max(1, Math.min(1000, Number(weight) || 400)), italic: /italic|oblique/.test(own['font-style'] ?? ''), underline: /underline/.test(line), strike: /line-through/.test(line) },
			letter: length(own['letter-spacing'], lengths) ?? 0, word: length(own['word-spacing'], lengths) ?? 0, lift: -lift * size,
		};
		fonts.set(own, found);
		return found;
	};
	const widthOf = ({ char, style: own, line }: Letter): number => {
		const { font, letter, word } = fontOf(own);
		const known = letterAdvance(font.face, font.weight >= 600, font.italic, char.charCodeAt(0));
		if (line && known === undefined) refuse('text along a path with letters whose width is not known here');
		return (known === undefined ? textWidth(char[0]!, font.size, font.weight >= 600, font.face) : known * font.size) + letter + (char === ' ' || char === '\u00a0' ? word : 0);
	};

	/** What a letter adds along and across the line. */
	const along = (item: Letter): number => (vertical ? (item.dy ?? 0) * way : item.dx ?? 0), across = (item: Letter): number => (vertical ? item.dx : item.dy) ?? 0;
	// Elements inside come first. For the text around them each is as one letter more.
	for (const { from, to, given, own, whole } of lengths) {
		const range = letters.slice(from, to), total = length(given, { font: Number(own['font-size']), percent: view[vertical ? 1 : 0] }), natural = range.reduce((sum, item) => sum + widthOf(item) * (item.stretch ?? 1) + (item.extra ?? 0), 0);
		if (total === undefined || !range.length) continue;
		const inside = range.some((item) => item.within), open = range.filter((item, i) => !item.within || item.within !== range[i - 1]?.within);
		if (whole) {
			if (inside) refuse('stretched text with a length for a part of it');
			for (const item of natural > 0 ? range : []) item.stretch = Math.max(0, total) / natural;
		} else if (open.length > 1) for (const item of open) item.extra = (item.extra ?? 0) + (total - natural) / (open.length - 1);
		for (const item of range) item.within = range;
	}
	const runs: TextRun[] = [];
	let x = 0, y = 0;
	for (let start = 0, row = 0; start < letters.length; row++) {
		let end = start + 1;
		while (end < letters.length && !letters[end]!.fresh && letters[end]!.x === undefined && letters[end]!.y === undefined) end++;
		const chunk = letters.slice(start, end), first = chunk[0]!;
		const { line } = first, before = letters[start - 1]?.line;
		// Only the place along the path counts there; what follows goes on from the end of the path.
		if (line) [x, y] = [(first.x ?? 0) + (first.fresh ? line.start : 0), 0];
		else {
			if (before) [x, y] = before.path.end;
			x = first.x ?? x;
			y = first.y ?? y;
		}
		const widths = chunk.map((item) => widthOf(item) * (item.stretch ?? 1) + (item.extra ?? 0)), rtl = first.style.direction === 'rtl', given = first.style['text-anchor'];
		const anchor: Anchor = before && !line && first.x === undefined ? 'start' : given === 'middle' ? 'middle' : (given === 'end') !== rtl ? 'end' : 'start', sum = (from: number, to: number): number => { let value = 0; for (let i = from; i < to; i++) value += widths[i]! + (i > from || from ? along(chunk[i]!) : 0); return value; };
		const parts: [number, number][] = [];
		for (let from = 0, i = 1; i <= chunk.length; i++) {
			const item = chunk[i], before = chunk[i - 1]!;
			if (item && !line && item.style === before.style && item.extra === before.extra && item.stretch === before.stretch && !item.dx && !item.dy && !item.turn && !before.turn) continue;
			parts.push([from, i]);
			from = i;
		}
		const whole = sum(0, chunk.length), single = parts.length === 1;
		const from0 = vertical ? y * way : x, whereto = !line && single;
		let place = from0 + along(first) - (whereto || anchor === 'start' ? 0 : anchor === 'middle' ? whole / 2 : whole), side = vertical ? x : y;
		for (const [from, to] of parts) {
			const item = chunk[from]!, { extra = 0, stretch = 1 } = item, { font, letter, word, lift } = fontOf(item.style), text = chunk.slice(from, to).map(({ char }) => char).join('');
			if (from) place += along(item);
			side += across(item);
			const width = widths.slice(from, to).reduce((a, b) => a + b, 0), spaced = letter || word || extra;
			const stood = line && standingAt(line, place + (width - extra) / 2, (width - extra) / 2, side + lift + item.lift, item.turn ?? 0);
			if (line && !stood) { place += width; continue; }
			const spot = stood ?? (vertical ? { x: side - (lift + item.lift) * way, y: place * way, turn: 90 * way } : { x: place, y: side + lift + item.lift, turn: item.turn ?? 0 });
			runs.push({
				text, style: item.style, ...spot, opacity: item.opacity, font, anchor: whereto ? anchor : 'start', width, stretch, row: line || item.dx || item.dy ? -1 - runs.length : row,
				// Every 16-bit unit has an entry.
				...(spaced && { advances: chunk.slice(from, to).flatMap(({ char }, i) => [widths[from + i]!, ...new Array<number>(char.length - 1).fill(0)]) }),
			});
			place += width;
		}
		const ends = whereto ? from0 + along(first) + (anchor === 'start' ? whole : anchor === 'middle' ? whole / 2 : 0) : place;
		[x, y] = vertical ? [side, ends * way] : [ends, side];
		start = end;
	}
	return runs;
}
