/**
 * Height of a text, from widths and line heights that the caller measures, and
 * the size that Publisher gives a text that fits its frame. The rules were found
 * by measuring frames in Publisher 16.
 *
 * @module pub/text-measure
 */
import { refusePub } from './refusal.js';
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
	/** Height of all lines, without the margins of the frame. */
	readonly heightPoints: number;
	readonly lineCount: number;
	/** The text is higher than its frame. A single line never is. */
	readonly overflows: boolean;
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

/** Line breaks, tabs, spaces, and words; a word can end a line behind a hyphen. */
const TOKENS = /\v|\t|[ \u2002\u2003]+|[^ \t\v\u2002\u2003-]*-+|[^ \t\v\u2002\u2003-]+/g;
const DEFAULT_TAB = 36;
const NEAR = 0.01;
const extent = (measure: PubTextMeasure, text: string, format: PubCharacterFormat): PubTextExtent => {
	const found = measure(text, format);
	if (!(found?.width >= 0 && Number.isFinite(found.width) && found.lineHeight >= 0 && Number.isFinite(found.lineHeight))) refusePub('The measured width and line height must be numbers of points');
	return found;
};

/** Lay a text out in lines of some width. */
export function layText(source: TextSource, width: number, measure: PubTextMeasure, resize: Resize = (size) => size, hyphenate?: PubMeasureOptions['hyphenate']): Laid {
	const { text, paragraphs, runs, mark } = source;
	const sized = (format: PubCharacterFormat): PubCharacterFormat => (format.fontSizePoints === undefined ? format : { ...format, fontSizePoints: resize(format.fontSizePoints) });
	const looks = runs.map((run) => ({ ...run, effective: sized(run.effective) }));
	const end = sized(mark);
	let run = 0;
	/** Extent of text that can lie in several runs. Asked for in reading order. */
	const between = (from: number, to: number): PubTextExtent => {
		while (run > 0 && looks[run]!.start > from) run--;
		let across = 0, height = 0;
		for (let at = from; at < to; ) {
			while (run < looks.length - 1 && looks[run]!.end <= at) run++;
			const look = looks[run];
			const stop = look && look.end > at ? Math.min(to, look.end) : to;
			const part = extent(measure, text.slice(at, stop), look?.effective ?? end);
			across += part.width;
			height = Math.max(height, part.lineHeight);
			at = stop;
		}
		return { width: across, lineHeight: height };
	};
	const formatAt = (at: number): PubCharacterFormat => looks.find((look) => look.start <= at && look.end > at)?.effective ?? end;
	let height = 0, lines = 0;
	let cut = false;
	paragraphs.forEach(({ start, end: stop, effective }, index) => {
		const last = index === paragraphs.length - 1;
		const { leftIndentPoints: left = 0, rightIndentPoints: right = 0, firstLineIndentPoints: first = 0, lineSpacing = { lines: 1 }, tabs = [] } = effective;
		const heights: number[] = [];
		let at = left + first, tall = 0, filled = false;
		const room = width - right;
		const close = (): void => {
			heights.push(tall || extent(measure, '', formatAt(start)).lineHeight);
			at = left;
			tall = 0;
			filled = false;
		};
		// Spaces hang over the end of a line.
		for (const match of text.slice(start, stop).matchAll(TOKENS)) {
			const value = match[0];
			let from = start + match.index;
			const to = from + value.length;
			if (value === '\v') {
				close();
				continue;
			}
			if (value === '\t') {
				const stopAt = tabs.map((tab) => tab.positionPoints).sort((a, b) => a - b).find((position) => position > at + NEAR);
				at = stopAt ?? (Math.floor((at + NEAR) / DEFAULT_TAB) + 1) * DEFAULT_TAB;
				tall = Math.max(tall, between(from, from + 1).lineHeight);
				continue;
			}
			let size = between(from, to);
			if (' \u2002\u2003'.includes(value[0]!)) {
				at += size.width;
				tall = Math.max(tall, size.lineHeight);
				continue;
			}
			if (at + size.width > room + NEAR && hyphenate) {
				const word = from;
				const places = hyphenate(value).filter((place) => Number.isInteger(place) && place > 0 && place < value.length);
				while (at + size.width > room + NEAR) {
					const free = room + NEAR - at - extent(measure, '-', formatAt(from)).width;
					const place = Math.max(0, ...places.filter((item) => word + item > from && between(from, word + item).width <= free));
					if (!place && !filled) break;
					if (place) {
						tall = Math.max(tall, between(from, word + place).lineHeight);
						from = word + place;
					}
					close();
					size = between(from, to);
				}
			}
			if (at + size.width > room + NEAR && filled) close();
			if (at + size.width > room + NEAR) {
				// A word that is wider than the line goes on in the next one.
				cut = true;
				for (let i = from; i < to; i++) {
					const letter = between(i, i + 1);
					if (at + letter.width > room + NEAR && filled) close();
					at += letter.width;
					tall = Math.max(tall, letter.lineHeight);
					filled = true;
				}
				continue;
			}
			at += size.width;
			tall = Math.max(tall, size.lineHeight);
			filled = true;
		}
		close();
		height += (effective.spaceBeforePoints ?? 0) + (last ? 0 : (effective.spaceAfterPoints ?? 0));
		heights.forEach((line, i) => {
			// The space between lines is above the next one, so the last line has none.
			const ends = last && i === heights.length - 1;
			height += 'points' in lineSpacing ? lineSpacing.points : line * (ends ? Math.min(1, lineSpacing.lines) : lineSpacing.lines);
		});
		lines += heights.length;
	});
	return { height, lines, cut };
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
