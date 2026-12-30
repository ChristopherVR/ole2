/**
 * Text laid out in lines through one area after another: the columns of a
 * frame and the frames that are linked behind it. An area can leave out parts
 * of a line, for a shape that the text runs around.
 *
 * @module pub/text-flow
 */
import { refusePub } from './refusal.js';
import type { PubMeasureOptions, PubTextExtent, PubTextMeasure, TextSource } from './text-measure.js';
import type { PubCharacterFormat, PubParagraphFormat } from './text-format.js';

/** Part of a line that takes text, from the left side of its area. */
export interface Span {
	readonly left: number;
	readonly right: number;
}
export interface TextArea {
	readonly height: number;
	/** Width of the area, with the parts that are taken. */
	readonly width: number;
	/** Free parts of a line, from left to right. */
	readonly spans: (top: number, height: number) => readonly Span[];
	/** Where a line that finds no room can be tried again; undefined below everything that is in the way. */
	readonly below?: (top: number, height: number) => number | undefined;
}
export interface TextLine {
	readonly area: number;
	readonly top: number;
	readonly height: number;
	readonly start: number;
	readonly end: number;
}
export interface TextFlow {
	readonly lines: readonly TextLine[];
	/** Height of the text in each area. */
	readonly heights: readonly number[];
	/** Number of the first line, counted from 0, with a word that is wider and had to be cut; undefined from the fourth line on. */
	readonly cut: number | undefined;
}
interface Filled {
	readonly end: number;
	readonly tall: number;
	readonly cut: boolean;
	/** Nothing fits; the line stays empty. */
	readonly empty: boolean;
}

/** Line breaks, tabs, spaces, and words; a word can end a line behind a hyphen. */
const TOKENS = /\v|\t|[ \u2002\u2003]+|[^ \t\v\u2002\u2003-]*-+|[^ \t\v\u2002\u2003-]+/g;
const SPACES = ' \u2002\u2003';
const DEFAULT_TAB = 36;
export const NEAR = 0.01;
/** Lines hold text up to their width; this only covers what is lost in sums. */
const WIDE = 0.001;
/** Publisher makes text smaller for a word that is too wide in one of these lines; further down it cuts the word. */
const WHOLE_WORDS = 3;
const MAX_LINES = 100_000;

const extent = (measure: PubTextMeasure, text: string, format: PubCharacterFormat): PubTextExtent => {
	const found = measure(text, format);
	if (!(found?.width >= 0 && Number.isFinite(found.width) && found.lineHeight >= 0 && Number.isFinite(found.lineHeight))) refusePub('The measured width and line height must be numbers of points');
	return found;
};
/** An area without anything in the way. */
export const plainArea = (width: number, height = Number.POSITIVE_INFINITY): TextArea => {
	const whole = [{ left: 0, right: width }];
	return { height, width, spans: () => whole };
};

export function flowText(source: TextSource, areas: readonly TextArea[], measure: PubTextMeasure, resize: (size: number) => number = (size) => size, hyphenate?: PubMeasureOptions['hyphenate']): TextFlow {
	if (/[\ufffc\ufeff]/u.test(source.text)) refusePub('A text with shapes, phonetic guides or horizontal text in vertical text in it is not measured');
	const { text, paragraphs, runs, mark } = source;
	const sized = (format: PubCharacterFormat): PubCharacterFormat => (format.fontSizePoints === undefined ? format : { ...format, fontSizePoints: resize(format.fontSizePoints) });
	const looks = runs.map((run) => ({ ...run, effective: sized(run.effective) }));
	const end = sized(mark);
	let run = 0;
	/** Extent of text that can lie in several runs. Asked for mostly in reading order. */
	const between = (from: number, to: number): PubTextExtent => {
		while (run > 0 && (run >= looks.length || looks[run]!.start > from)) run--;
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
	/** The text of a paragraph is cut in tokens once for each size. */
	const tokensOf = (start: number, stop: number): { from: number; to: number }[] => [...text.slice(start, stop).matchAll(TOKENS)].map((match) => ({ from: start + match.index, to: start + match.index + match[0].length }));

	/** Fill one line from `from`; a token can be begun in the line before. `whole` words are not cut. */
	const fill = (tokens: readonly { from: number; to: number }[], from: number, stop: number, spans: readonly Span[], first: boolean, format: PubParagraphFormat, whole: boolean): Filled => {
		const { leftIndentPoints: left = 0, rightIndentPoints: right = 0, firstLineIndentPoints: indent = 0, tabs = [] } = format;
		let tall = 0, span = 0, filled = false;
		const begin = (index: number): number => (spans[index]?.left ?? 0) + left + (first && !index ? indent : 0);
		const room = (): number => (spans[span]?.right ?? 0) - right;
		let at = begin(0);
		const next = (): boolean => {
			if (span + 1 >= spans.length) return false;
			at = begin(++span);
			filled = false;
			return true;
		};
		let index = tokens.findIndex((token) => token.to > from);
		for (; index >= 0 && index < tokens.length; index++) {
			const { to } = tokens[index]!;
			const start = Math.max(from, tokens[index]!.from);
			const value = text.slice(start, to);
			if (value === '\v') return { end: to, tall: tall || extent(measure, '', formatAt(start)).lineHeight, cut: false, empty: false };
			if (value === '\t') {
				const stopAt = tabs.map((tab) => tab.positionPoints).sort((a, b) => a - b).find((position) => position > at + NEAR);
				at = stopAt ?? (Math.floor((at + NEAR) / DEFAULT_TAB) + 1) * DEFAULT_TAB;
				tall = Math.max(tall, between(start, to).lineHeight);
				continue;
			}
			const size = between(start, to);
			// Spaces hang over the end of a line.
			if (SPACES.includes(value[0]!)) {
				at += size.width;
				tall = Math.max(tall, size.lineHeight);
				continue;
			}
			while (at + size.width > room() + WIDE) {
				if (hyphenate) {
					// The places count from the start of the word, which can be in the line before.
					const word = tokens[index]!.from;
					const free = room() + WIDE - at - extent(measure, '-', formatAt(start)).width;
					const place = Math.max(0, ...hyphenate(text.slice(word, to)).filter((item) => Number.isInteger(item) && item > start - word && word + item < to && between(start, word + item).width <= free));
					if (place) return { end: word + place, tall: Math.max(tall, between(start, word + place).lineHeight), cut: false, empty: false };
				}
				if (next()) continue;
				if (filled || whole) return { end: start, tall, cut: false, empty: start === from };
				// A word that is wider than the line goes on in the next one.
				let letters = start;
				for (; letters < to; letters++) {
					const letter = between(letters, letters + 1);
					if (at + letter.width > room() + WIDE && filled) break;
					at += letter.width;
					tall = Math.max(tall, letter.lineHeight);
					filled = true;
				}
				// One letter that is wider than the line has nothing to cut.
				return { end: letters, tall, cut: letters < to || start > tokens[index]!.from, empty: false };
			}
			at += size.width;
			tall = Math.max(tall, size.lineHeight);
			filled = true;
		}
		return { end: stop, tall: tall || extent(measure, '', formatAt(from)).lineHeight, cut: false, empty: false };
	};

	const lines: TextLine[] = [];
	const heights = areas.map(() => 0);
	let area = 0, top = 0, inArea = 0;
	let cut: number | undefined;
	const nextArea = (): boolean => {
		if (area + 1 >= areas.length) return false;
		area++;
		top = 0;
		inArea = 0;
		return true;
	};
	paragraphs.forEach(({ start, end: stop, effective }, number) => {
		const { lineSpacing = { lines: 1 }, spaceBeforePoints = 0, spaceAfterPoints = 0 } = effective;
		const tokens = tokensOf(start, stop);
		if (effective.startInNextTextBox && inArea) nextArea();
		top += spaceBeforePoints;
		let from = start, first = true;
		for (;;) {
			let tall = between(from, Math.min(from + 1, stop)).lineHeight || extent(measure, '', formatAt(from)).lineHeight;
			let line: Filled;
			for (let tries = 0; ; tries++) {
				line = fill(tokens, from, stop, areas[area]!.spans(top, tall), first, effective, areas[area]!.below !== undefined);
				if (line.empty) {
					const lower = areas[area]!.below?.(top, tall);
					if (lower !== undefined && lower > top && tries < 1000) {
						top = lower;
						continue;
					}
					if (nextArea()) continue;
					// Nothing takes this word, so it is cut in the full width.
					const all = areas[area]!.spans(Number.POSITIVE_INFINITY, tall);
					line = fill(tokens, from, stop, all.slice(0, 1), first, effective, false);
				}
				if (line.tall <= tall + NEAR || tries > 8) break;
				tall = line.tall;
			}
			tall = line.tall;
			// The space between lines is under each of them, but not needed under the last one.
			const need = 'points' in lineSpacing ? lineSpacing.points : tall * Math.min(1, lineSpacing.lines);
			const step = 'points' in lineSpacing ? lineSpacing.points : tall * lineSpacing.lines;
			if (inArea && top + need > areas[area]!.height + NEAR && nextArea()) continue;
			lines.push({ area, top, height: need, start: from, end: line.end });
			if (lines.length > MAX_LINES) refusePub('The text has too many lines');
			heights[area] = top + need;
			if (line.cut && lines.length <= WHOLE_WORDS) cut ??= lines.length - 1;
			top += step;
			inArea++;
			first = false;
			const broke = text[line.end - 1] === '\v' && line.end > from;
			from = line.end;
			if (from >= stop && !broke) break;
		}
		if (number < paragraphs.length - 1) top += spaceAfterPoints;
	});
	return { lines, heights, cut };
}
