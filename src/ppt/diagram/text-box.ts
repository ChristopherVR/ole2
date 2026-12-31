/**
 * Where preset shapes have their text (ECMA-376 part 1, 20.1.9), and how much
 * room texts need there.
 *
 * @module ppt/diagram/text-box
 */

import { lineHeight } from '../../chart-picture/emf-canvas.js';
import { Unlaid } from './definition.js';
import { wordWidth } from './word-width.js';

export interface Frame {
	readonly x: number;
	readonly y: number;
	readonly w: number;
	readonly h: number;
}
type Given = ReadonlyMap<number, number>;

/** Text frame of a shape of a size, in relation to the shape. `given` are its adjustments in parts of one. */
export function textFrame(type: string, w: number, h: number, given: Given): Frame {
	const ss = Math.min(w, h);
	const adjust = (index: number, standard: number, most = Infinity): number => Math.max(0, Math.min(most, given.get(index) ?? standard));
	const inset = (l: number, t: number, r = l, b = t): Frame => ({ x: l, y: t, w: Math.max(0, w - l - r), h: Math.max(0, h - t - b) });
	const ROUND = 0.29289;
	switch (type) {
		case 'rect':
		case 'none':
		case 'conn':
		case 'wedgeRectCallout':
			return inset(0, 0);
		case 'roundRect':
			return inset(ss * adjust(1, 0.16667, 0.5) * ROUND, ss * adjust(1, 0.16667, 0.5) * ROUND);
		case 'round2SameRect': {
			const [top, bottom] = [ss * adjust(1, 0.16667, 0.5) * ROUND, ss * adjust(2, 0, 0.5) * ROUND];
			return inset(Math.max(top, bottom), top, Math.max(top, bottom), bottom);
		}
		case 'round2DiagRect': {
			const side = Math.max(ss * adjust(1, 0.16667, 0.5), ss * adjust(2, 0, 0.5)) * ROUND;
			return inset(side, side);
		}
		case 'round1Rect':
			return inset(0, 0, ss * adjust(1, 0.16667, 0.5) * ROUND, 0);
		case 'ellipse':
		case 'flowChartConnector':
		case 'donut':
			return inset(w * 0.146447, h * 0.146447);
		case 'homePlate':
			return inset(0, 0, (ss * adjust(1, 0.5)) / 2, 0);
		case 'chevron': {
			const side = ss * adjust(1, 0.5, w / ss);
			return inset(side > w / 2 ? 0 : side, 0);
		}
		case 'rightArrow':
		case 'leftArrow': {
			const [body, head] = [adjust(1, 0.5, 1), Math.min(w, ss * adjust(2, 0.5))];
			const [side, end] = [(h * (1 - body)) / 2, head * body];
			return type === 'rightArrow' ? inset(0, side, end, side) : inset(end, side, 0, side);
		}
		case 'downArrow':
		case 'upArrow': {
			const [body, head] = [adjust(1, 0.5, 1), Math.min(h, ss * adjust(2, 0.5))];
			const [side, end] = [(w * (1 - body)) / 2, head * body];
			return type === 'downArrow' ? inset(side, 0, side, end) : inset(side, end, side, 0);
		}
		case 'upArrowCallout':
			return inset(0, h * (1 - adjust(4, 0.64977, 1)), 0, 0);
		case 'downArrowCallout':
			return inset(0, 0, 0, h * (1 - adjust(4, 0.64977, 1)));
		case 'triangle': {
			const top = adjust(1, 0.5, 1);
			return { x: (w * top) / 2, y: h / 2, w: w / 2, h: h / 2 };
		}
		case 'trapezoid': {
			const side = ss * adjust(1, 0.25, w / 2 / ss);
			return inset((((w / 3) * side) / (w / 2)), ((h / 3) * side) / (w / 2), ((w / 3) * side) / (w / 2), 0);
		}
		case 'hexagon': {
			// The presets of ECMA-376 measure this frame in 24ths, by how pointed the sides are.
			const most = w / 2 / ss;
			const share = adjust(1, 0.25, most) / most;
			const by = (share < 0.5 ? 2 + 4 * share : 4 + 3 * (2 * share - 1)) / 24;
			return inset(w * by, h * by);
		}
		case 'flowChartManualOperation':
			return inset(w / 5, 0);
		case 'gear6':
		case 'gear9': {
			if (Math.abs(w - h) > ss * 0.01 || given.size) throw new Unlaid('Texts in gears that are not round are not laid out here');
			return type === 'gear6' ? inset(w * 0.2518, h * 0.2533) : inset(w * 0.2011, h * 0.2342, w * 0.2011, h * 0.2518);
		}
		case 'nonIsoscelesTrapezoid':
			return inset(ss * adjust(1, 0.25), 0, ss * adjust(2, 0.25), 0);
		case 'pieWedge':
			return inset(w * ROUND, h * ROUND, 0, 0);
		case 'diamond':
			return inset(w / 4, h / 4);
		case 'frame':
			return inset(ss * adjust(1, 0.125, 0.5), ss * adjust(1, 0.125, 0.5));
		case 'mathPlus':
		case 'plus':
		case 'mathEqual':
		case 'mathMinus':
			return inset(w * 0.1325, h * 0.38);
		default:
			throw new Unlaid(`Texts in a shape of the kind ${type} are not laid out here`);
	}
}

export interface Paragraph {
	readonly text: string;
	/** 0 for a text of the shape itself, 1 and more for those below it with bullets. */
	readonly level: number;
	/** Size that the text has of its own, in points. */
	readonly size: number | undefined;
	readonly bold: boolean;
	/** Height of its lines in parts of a line, where it is not that of the layout. */
	readonly lines?: number;
}
export interface TextRules {
	readonly face: string;
	readonly lineShare: number;
	readonly childShare: number;
	/** Space after a paragraph, in parts of a line. */
	readonly after: number;
	readonly afterChild: number;
	/** Whether words that are longer than a line are broken; `known` refuses them in lists. */
	readonly breaks?: boolean | 'known';
}
/** Indent of a bullet, in points. */
export const bulletIndent = (size: number): number => (size < 12 ? 4.5 : size < 16 ? 9 : size < 20 ? 13.5 : size < 28 ? 18 : 22.5);

/** Height of a line of Aptos in relation to the font size. */
const APTOS_LINE = 1.220703125;
const DASHED = /(?=[^-–—])(?<=[^-–—][-–—]+)/;
/** Lines of a text in a width, or undefined when a word is too long for it. With `breaks` such a word goes on in the next line. */
export function lineCount(text: string, room: number, size: number, bold: boolean, face: string, breaks = false): number | undefined {
	let lines = 1;
	let used = 0;
	const blank = wordWidth(' ', size, bold, face);
	for (const part of text.split(/[\v\n]/)) {
		if (part !== text && used) {
			lines++;
			used = 0;
		}
		for (const word of part.split(' ')) {
			let gap = blank;
			// A line may end after a hyphen or dash inside a word, and after no other sign.
			for (const piece of word.split(DASHED)) {
				const width = wordWidth(piece, size, bold, face);
				if (width > room) {
					if (!breaks) return undefined;
					if (used) lines++;
					used = 0;
					for (const sign of piece) {
						const wide = wordWidth(sign, size, bold, face);
						if (used && used + wide > room) {
							lines++;
							used = 0;
						}
						used += wide;
					}
					gap = 0;
					continue;
				}
				if (used && used + gap + width > room) {
					lines++;
					used = width;
				} else used += (used ? gap : 0) + width;
				gap = 0;
			}
		}
	}
	return lines;
}
/** Height that paragraphs take in a width, in points; infinite when a word does not fit. */
export function heightOf(paragraphs: readonly Paragraph[], sizes: { readonly first: number; readonly below: number }, room: number, { face, lineShare, childShare, after, afterChild, breaks }: TextRules): number {
	const line = /^aptos$/i.test(face) ? APTOS_LINE : lineHeight(face);
	// Measured: a text in Aptos takes a little more than its lines, one in Calibri does not.
	let height = /^aptos/i.test(face) ? 0.0066 * ((paragraphs[0]?.level ? sizes.below : sizes.first) || 0) : 0;
	paragraphs.forEach(({ text, level, size: own, bold, lines: spacing }, i) => {
		const size = own ?? (level ? sizes.below : sizes.first);
		const wide = room - level * (level ? bulletIndent(size) : 0);
		const count = lineCount(text, wide, size, bold, face, !!breaks);
		// Where PowerPoint breaks a word behind a bullet is not known well enough.
		if (breaks === 'known' && level && lineCount(text, wide, size, bold, face) === undefined) throw new Unlaid('Words in a list are too long for the columns of the graphic');
		height += count === undefined ? Infinity : count * size * line * (spacing ?? (level ? childShare : lineShare));
		if (i < paragraphs.length - 1) height += size * line * (level ? afterChild : after);
	});
	return height;
}
