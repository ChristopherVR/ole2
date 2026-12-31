/**
 * Height of a text, from widths and line heights that the caller measures, and
 * the size that Publisher gives a text that fits its frame. The rules were found
 * by measuring frames in Publisher 16.
 *
 * @module pub/text-measure
 */
import { flowText, plainArea } from './text-flow.js';
import type { PubCharacterFormat, PubParagraphFormat } from './text-format.js';
import type { PubTextFit } from './text-fit.js';
import type { TextInsert } from './text-inserts.js';

export interface PubTextExtent {
	/** Width in points. */
	readonly width: number;
	/**
	 * Height of a line in points. Publisher takes the typographic ascender less the
	 * descender plus the line gap from the OS/2 table of the font: 1.088 times the
	 * size for Arial.
	 */
	readonly lineHeight: number;
	/**
	 * Part of the line below the letters without a tail, in points: the typographic
	 * descender, .2105 times the size for Arial. Asked for only where shapes or
	 * phonetic guides stand in horizontal text.
	 */
	readonly descent?: number;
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
	/** Shapes, phonetic guides and horizontal text in vertical text, in reading order. */
	readonly inserts?: readonly TextInsert[];
	/** The lines run down the page. */
	readonly vertical?: boolean;
}
type Resize = (size: number) => number;
interface Laid {
	readonly height: number;
	readonly lines: number;
	/** A word is wider than the frame, so that it had to be cut, in one of the first three lines. */
	readonly cut: number | undefined;
}

/** Height of a text, with the shapes in it, in lines of one width. */
export function layText(source: TextSource, width: number, measure: PubTextMeasure, resize?: Resize, hyphenate?: PubMeasureOptions['hyphenate']): Laid {
	const { lines, depths, cut } = flowText(source, [plainArea(width)], measure, resize, hyphenate);
	return { height: depths[0]!, lines: lines.length, cut };
}

const FULL = 0.95;
/** Publisher shrinks text to 40 percent of its size, and then lets it overflow. */
const SMALLEST = 0.4;
const LIMITS = [0.5, 999.9] as const;
/** Rooms are whole EMU; a size that needs less than one more still fits. */
const CLOSE = 0.001;
/** Texts of fewer letters, with the mark at their end, are expected to keep some of their lines when the size changes. */
const MANY_LETTERS = 30;
/** Highest size that Publisher looks at when it does not know one that is too large. */
const HIGHEST = 999.6;

/** From the size after so many on, one that fills too little of the frame ends the search. */
const MOST_STEPS = 12;
/** So often Publisher starts again; it ends earlier in every text that was measured. */
const MOST_ROUNDS = 8;
/** Text with a cut word counts as so many times the height of the frame, however high it is. */
const CUT_HEIGHT = 2;

const { fround } = Math;
/** To a tenth of a point, in the single precision that Publisher counts in; it decides what happens to halves. */
const tenth = (value: number): number => fround(Math.floor(fround(fround(fround(value) + fround(0.05)) * 10)) / 10);
/**
 * The size that fits, by the steps that Publisher takes. It is content when the
 * text fills 95 percent of the frame, so the size is seldom the largest that fits.
 * It expects the height to grow with the square of the size, because larger letters
 * also need more lines. With fewer than 30 letters it expects less than that. A search
 * that takes too long starts again from its last size, and forgets which sizes were
 * too small and too large.
 */
export function fitSize(fit: Exclude<PubTextFit, 'none'>, size: number, room: number, letters: number, lay: (size: number) => Laid): number {
	const least = fit === 'shrink' ? tenth(size * SMALLEST) : LIMITS[0];
	const most = fround(fit === 'shrink' ? size : LIMITS[1]);
	const few = letters < MANY_LETTERS;
	const share = fround(letters + 1);
	const shown = (value: number): number => Math.round(value * 100) / 100;
	/** Text that the smallest size does not fit either: grown text keeps its size, shrunk text the smallest. */
	const none = fit === 'shrink' ? shown(least) : size;
	/** One search; `again` gives the size from which the next one starts. */
	const search = (from: number): { readonly found: number } | { readonly again: number } => {
		let now = from;
		let below: number = least, above = Number.POSITIVE_INFINITY, highest = HIGHEST;
		for (let step = 1; ; step++) {
			const { height: laid, cut } = lay(shown(now));
			const height = cut !== undefined && step > 1 && !few ? room * CUT_HEIGHT : laid;
			// Without a size that is too large, twice the one that the first lines ask for is.
			if (step === 1 && height > 0) highest = Math.min(HIGHEST, tenth((2 * now * room) / height));
			const fits = cut === undefined && height <= room + CLOSE;
			if (fits) {
				if (height >= room * FULL || now >= most) return { found: shown(now) };
				below = Math.max(below, now);
				if (step > MOST_STEPS) return { again: below };
			} else {
				if (now <= least) return { found: none };
				above = Math.min(above, now);
			}
			// The height of a short text says nothing when its first word is cut.
			const filled = height > 0 && !(few && cut === 0) ? (room * FULL) / height : 0;
			const [inLines, inArea] = [tenth(now * filled), tenth(now * Math.sqrt(filled))];
			let next = few ? tenth(inLines + fround(fround(fround(inArea - inLines) * share) / MANY_LETTERS)) : inArea;
			// A short text that is less than a step away stays; any other tries sizes that are too large.
			if (fits && few && next === now && inLines > now) return { found: shown(now) };
			if (!(next > below && next < above)) next = tenth((below + (above === Number.POSITIVE_INFINITY ? highest : above)) / 2);
			next = Math.min(most, Math.max(least, next));
			if (next === now || next === below || next === above) return { found: below > least ? shown(below) : none };
			now = next;
		}
	};
	let from = fround(size);
	for (let round = 0; round < MOST_ROUNDS; round++) {
		const result = search(from);
		if ('found' in result) return result.found;
		from = result.again;
	}
	return shown(from);
}
