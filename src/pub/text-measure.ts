/**
 * Height of a text, from widths and line heights that the caller measures, and
 * the size that Publisher gives a text that fits its frame. The rules were found
 * by measuring frames in Publisher 16.
 *
 * @module pub/text-measure
 */
import { flowText, NEAR, plainArea } from './text-flow.js';
import type { PubCharacterFormat, PubParagraphFormat } from './text-format.js';
import type { PubTextFit } from './text-fit.js';

export interface PubTextExtent {
	/** Width in points. */
	readonly width: number;
	/**
	 * Height of a line in points. Publisher takes the typographic ascender less the
	 * descender plus the line gap from the OS/2 table of the font: 1.088 times the
	 * size for Arial.
	 */
	readonly lineHeight: number;
}
/** Measures text without a line break in one format. Called with an empty text for the height of an empty line. */
export type PubTextMeasure = (text: string, format: PubCharacterFormat) => PubTextExtent;

export interface PubMeasureOptions {
	/**
	 * Places in a word where it can be divided, as numbers of characters before
	 * the hyphen. Used only for text with `hyphenation`; without it, words stay whole.
	 */
	readonly hyphenate?: (word: string) => readonly number[];
}
export interface PubTextSize {
	/** Size that changes with the frame, in points; undefined for text that keeps its size. */
	readonly fontSizePoints?: number;
	/** Height of all lines, without the margins of the frame; of the highest column in a frame with columns. */
	readonly heightPoints: number;
	readonly lineCount: number;
	/** The text is higher than its frame, or than the last one of linked frames. A single line never is. */
	readonly overflows: boolean;
	/** The columns of a frame that has more than one. */
	readonly columns?: readonly { readonly heightPoints: number; readonly lineCount: number }[];
	/** The lines in this frame, also those that find no room in the last one. */
	readonly lines: readonly PubTextLine[];
}
export interface PubTextLine {
	/** First character in `text`, and the one behind the last. A line around a shape can lie on both sides of it. */
	readonly start: number;
	readonly end: number;
	/** Counted from 0. */
	readonly column: number;
	/** From the margin at the top of the frame; for vertical text from the one at the right. */
	readonly topPoints: number;
	readonly heightPoints: number;
}

export interface TextSource {
	readonly text: string;
	readonly paragraphs: readonly { readonly start: number; readonly end: number; readonly effective: PubParagraphFormat }[];
	readonly runs: readonly { readonly start: number; readonly end: number; readonly effective: PubCharacterFormat }[];
	/** Format of the mark that ends the text. */
	readonly mark: PubCharacterFormat;
}
type Resize = (size: number) => number;
interface Laid {
	readonly height: number;
	readonly lines: number;
	/** A word is wider than the frame, so that it had to be cut. */
	readonly cut: boolean;
}

/** Height of a text in lines of one width. */
export function layText(source: TextSource, width: number, measure: PubTextMeasure, resize?: Resize, hyphenate?: PubMeasureOptions['hyphenate']): Laid {
	const { lines, heights, cut } = flowText(source, [plainArea(width)], measure, resize, hyphenate);
	return { height: heights[0]!, lines: lines.length, cut };
}

const FULL = 0.95;
const tenth = (value: number): number => Math.round(value * 10 - 1e-6) / 10;
/** Publisher shrinks text to 40 percent of its size, and then lets it overflow. */
const SMALLEST = 0.4;
const LIMITS = [1, 999.9] as const;

/** Shorter texts are expected to keep some of their lines when the size changes. */
const MANY_LETTERS = 30;
/** How far Publisher jumps when it can not tell from the height, before it knows a size that is too large. */
const JUMP = 1.55;
/**
 * The size that fits, by the steps that Publisher takes. It is content when the
 * text fills 95 percent of the frame, so the size is seldom the largest that fits.
 * It expects the height to grow with the square of the size, because larger letters
 * also need more lines. With fewer than 30 letters it expects less than that.
 */
export function fitSize(fit: Exclude<PubTextFit, 'none'>, size: number, room: number, letters: number, lay: (size: number) => Laid): number {
	const least = fit === 'shrink' ? tenth(size * SMALLEST) : LIMITS[0];
	const most = fit === 'shrink' ? size : LIMITS[1];
	const share = Math.min(1, (letters + 1) / MANY_LETTERS);
	let now = size;
	let below = 0, above = Number.POSITIVE_INFINITY;
	for (let i = 0; i < 60; i++) {
		const { height, cut, lines } = lay(now);
		if (!cut && (height <= room + NEAR || lines < 2)) {
			if (height >= room * FULL || now >= most) return now;
			below = Math.max(below, now);
		} else {
			if (now <= least) return least;
			above = Math.min(above, now);
		}
		const filled = height / (room * FULL);
		let next = filled > 0 ? tenth(now * ((1 - share) / filled + share / Math.sqrt(filled))) : 0;
		if (!(next > below && next < above)) next = Math.ceil((above === Number.POSITIVE_INFINITY ? Math.min(JUMP * below, (below + most) / 2) : (below + above) / 2) * 10 - 1e-6) / 10;
		next = Math.min(most, Math.max(least, next));
		if (next === now || next === below || next === above) return below || least;
		now = next;
	}
	return below || least;
}
