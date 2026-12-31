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
import type { ShapeInsert, TextInsert } from './text-inserts.js';
import { SideShapes } from './text-sides.js';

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
	/** Where a line that finds no room can be tried again; undefined below everything that is in the way. `step` leads to the next line. */
	readonly below?: (top: number, height: number, step: number) => number | undefined;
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
	/** The same with the shapes at its sides. */
	readonly depths: readonly number[];
	/** Number of the first line, counted from 0, with a word that is wider and had to be cut; undefined from the fourth line on, and for lines that stand outside the frame. */
	readonly cut: number | undefined;
}
/** Room above and below the foot of the letters, and the highest shape that stands on it. */
interface Tall {
	readonly up: number;
	readonly down: number;
	readonly shape: number;
}
interface Piece extends Tall {
	readonly width: number;
}
interface Token {
	readonly from: number;
	readonly to: number;
	readonly insert?: TextInsert;
}
interface Filled {
	readonly end: number;
	readonly tall: Tall;
	/** Shapes at the side that belong to this line. */
	readonly sides: readonly ShapeInsert[];
	readonly cut: boolean;
	/** Nothing fits; the line stays empty. */
	readonly empty: boolean;
}

/** Line breaks, tabs, spaces, and words; a word can end a line behind a hyphen. */
const TOKENS = /\v|\t|[ \u2002\u2003]+|[^ \t\v\u2002\u2003-]*-+|[^ \t\v\u2002\u2003-]+/g;
const SPACES = ' \u2002\u2003';
const DEFAULT_TAB = 36;
/** So much text may stand over the end of its area, in points. */
export const NEAR = 0.001;
/** Lines hold text up to their width; this only covers what is lost in sums. */
const WIDE = 0.001;
/** Publisher makes text smaller for a word that is too wide in one of these lines; further down it cuts the word. */
const WHOLE_WORDS = 3;
const MAX_LINES = 100_000;
/** Horizontal letters in vertical text take their width and this part of their line height. */
const ACROSS = 0.23;

const FLAT: Tall = { up: 0, down: 0, shape: 0 };
const higher = (a: Tall, b: Tall): Tall => ({ up: Math.max(a.up, b.up), down: Math.max(a.down, b.down), shape: Math.max(a.shape, b.shape) });
const lettersOf = ({ up, down }: Tall): number => up + down;
const heightOf = (tall: Tall): number => (tall.shape && lettersOf(tall) ? Math.max(tall.shape, tall.up) + tall.down : tall.shape || lettersOf(tall));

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
	const { text, paragraphs, runs, mark, vertical = false } = source;
	// Seen along the lines, a shape in vertical text lies on its side.
	const inserts = (source.inserts ?? []).map((insert) => (vertical && insert.kind === 'shape' ? { ...insert, width: insert.height, height: insert.width } : insert));
	const sized = (format: PubCharacterFormat): PubCharacterFormat => (format.fontSizePoints === undefined ? format : { ...format, fontSizePoints: resize(format.fontSizePoints) });
	const looks = runs.map((run) => ({ ...run, effective: sized(run.effective) }));
	const end = sized(mark);
	let run = 0;
	/** Letters above and below their foot; in vertical text their middle is on the line. */
	const letters = ({ lineHeight, descent }: PubTextExtent): Tall => {
		if (!inserts.length) return { up: lineHeight, down: 0, shape: 0 };
		if (!vertical && !((descent ?? -1) >= 0 && Number.isFinite(descent))) refusePub('A text with shapes, phonetic guides or horizontal text in vertical text in it needs the descent of its letters');
		const down = vertical ? lineHeight / 2 : descent!;
		return { up: lineHeight - down, down, shape: 0 };
	};
	const emptyAt = (at: number): Tall => letters(extent(measure, '', formatAt(at)));
	/** Extent of text that can lie in several runs. Asked for mostly in reading order. */
	const between = (from: number, to: number): Piece => {
		while (run > 0 && (run >= looks.length || looks[run]!.start > from)) run--;
		let across = 0, tall = FLAT;
		for (let at = from; at < to; ) {
			while (run < looks.length - 1 && looks[run]!.end <= at) run++;
			const look = looks[run];
			const stop = look && look.end > at ? Math.min(to, look.end) : to;
			const part = extent(measure, text.slice(at, stop), look?.effective ?? end);
			across += part.width;
			tall = higher(tall, letters(part));
			at = stop;
		}
		return { ...tall, width: across };
	};
	const inserted = (insert: TextInsert): Piece => {
		if (insert.kind === 'shape') {
			const { side, width, height, gap } = insert;
			if (side) return { ...FLAT, width: 0 };
			return { ...FLAT, width: width + gap.left + gap.right, shape: height + gap.top + gap.bottom };
		}
		if (insert.kind === 'guide') {
			const [base, guide] = [between(insert.base.start, insert.base.end), between(insert.guide.start, insert.guide.end)];
			// The small letters are stored with twice their size.
			return { ...base, width: Math.max(base.width, guide.width / 2), up: base.up + insert.raise + lettersOf(guide) / 2 };
		}
		const inner = between(insert.inner.start, insert.inner.end);
		if (!vertical) return inner;
		const half = Math.max(lettersOf(inner), inner.width + ACROSS * lettersOf(inner)) / 2;
		return { width: lettersOf(inner), up: half, down: half, shape: 0 };
	};
	const measured = ({ from, to, insert }: Token, start = from): Piece => (insert ? inserted(insert) : between(start, to));
	const isSpace = ({ from }: Token): boolean => SPACES.includes(text[from]!);
	const formatAt = (at: number): PubCharacterFormat => looks.find((look) => look.start <= at && look.end > at)?.effective ?? end;
	/** The text of a paragraph is cut in tokens once for each size. */
	const wordsOf = (start: number, stop: number): Token[] => [...text.slice(start, stop).matchAll(TOKENS)].map((match) => ({ from: start + match.index, to: start + match.index + match[0].length }));
	const tokensOf = (start: number, stop: number): Token[] => {
		const tokens: Token[] = [];
		let at = start;
		for (const insert of inserts) {
			if (insert.start < at || insert.end > stop) continue;
			tokens.push(...wordsOf(at, insert.start), { from: insert.start, to: insert.end, insert });
			at = insert.end;
		}
		return [...tokens, ...wordsOf(at, stop)];
	};

	/** Fill one line from `from`; a token can be begun in the line before. `whole` words are not cut. */
	const fill = (tokens: readonly Token[], from: number, stop: number, spans: readonly Span[], first: boolean, format: PubParagraphFormat, whole: boolean): Filled => {
		const { leftIndentPoints: left = 0, rightIndentPoints: right = 0, firstLineIndentPoints: indent = 0, tabs = [] } = format;
		let tall = FLAT, blank = FLAT, span = 0, filled = false;
		/** Spaces beside nothing but shapes do not count. */
		const total = (more: Tall = FLAT): Tall => {
			const all = higher(tall, more);
			return all.shape && !lettersOf(all) ? all : higher(all, blank);
		};
		const sides: ShapeInsert[] = [];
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
			const token = tokens[index]!;
			const { to, insert } = token;
			const start = Math.max(from, tokens[index]!.from);
			const value = text.slice(start, to);
			if (value === '\v') return { end: to, tall: heightOf(total()) ? total() : emptyAt(start), sides, cut: false, empty: false };
			if (value === '\t') {
				const stopAt = tabs.map((tab) => tab.positionPoints).sort((a, b) => a - b).find((position) => position > at + NEAR);
				at = stopAt ?? (Math.floor((at + NEAR) / DEFAULT_TAB) + 1) * DEFAULT_TAB;
				blank = higher(blank, between(start, to));
				continue;
			}
			const size = measured(token, start);
			// Spaces hang over the end of a line.
			if (isSpace(token)) {
				at += size.width;
				blank = higher(blank, size);
				continue;
			}
			while (at + size.width > room() + WIDE) {
				if (hyphenate && !insert) {
					// The places count from the start of the word, which can be in the line before.
					const word = tokens[index]!.from;
					const free = room() + WIDE - at - extent(measure, '-', formatAt(start)).width;
					const place = Math.max(0, ...hyphenate(text.slice(word, to)).filter((item) => Number.isInteger(item) && item > start - word && word + item < to && between(start, word + item).width <= free));
					if (place) return { end: word + place, tall: total(between(start, word + place)), sides, cut: false, empty: false };
				}
				if (next()) continue;
				if (filled || whole) return { end: start, tall: total(), sides, cut: false, empty: start === from };
				// What cannot be cut stands in a line of its own.
				if (insert) break;
				// A word that is wider than the line goes on in the next one.
				let last = start;
				for (; last < to; last++) {
					const letter = between(last, last + 1);
					if (at + letter.width > room() + WIDE && filled) break;
					at += letter.width;
					tall = higher(tall, letter);
					filled = true;
				}
				// One letter that is wider than the line has nothing to cut.
				return { end: last, tall: total(), sides, cut: last < to || start > token.from, empty: false };
			}
			if (insert?.kind === 'shape' && insert.side) {
				sides.push(insert);
				continue;
			}
			at += size.width;
			tall = higher(tall, size);
			filled = true;
		}
		return { end: stop, tall: heightOf(total()) ? total() : emptyAt(from), sides, cut: false, empty: false };
	};

	const lines: TextLine[] = [];
	const heights = areas.map(() => 0);
	const depths = areas.map(() => 0);
	let area = 0, top = 0, inArea = 0;
	/** The line before was a whole paragraph. */
	let single: boolean | undefined;
	let cut: number | undefined;
	const sides = new SideShapes();
	/** Space before the paragraph, which counts to its first line. */
	let lead = 0;
	const place = (): void => {
		sides.place(top - lead, areas[area]!.width);
		depths[area] = Math.max(depths[area]!, sides.bottom);
	};
	const nextArea = (): boolean => {
		if (area + 1 >= areas.length) return false;
		area++;
		top = 0;
		lead = 0;
		inArea = 0;
		sides.clear();
		place();
		return true;
	};
	paragraphs.forEach(({ start, end: stop, effective }, number) => {
		const { lineSpacing = { lines: 1 }, spaceBeforePoints = 0, spaceAfterPoints = 0 } = effective;
		const tokens = tokensOf(start, stop);
		if (effective.startInNextTextBox && inArea) nextArea();
		top += spaceBeforePoints;
		lead = spaceBeforePoints;
		let from = start, first = true;
		for (;;) {
			const begins = tokens.find((token) => token.to > from);
			let tall = (begins?.insert && heightOf(measured(begins))) || heightOf(between(from, Math.min(from + 1, stop))) || heightOf(emptyAt(from));
			let line: Filled;
			for (let tries = 0; ; tries++) {
				const beside = sides.reaches(top - lead);
				const spans = sides.free(areas[area]!.spans(top, 'points' in lineSpacing ? lineSpacing.points : tall), top - lead);
				line = fill(tokens, from, stop, spans, first, effective, beside || areas[area]!.below !== undefined);
				if (line.empty) {
					const spaced = 'points' in lineSpacing ? lineSpacing.points : lettersOf(emptyAt(from)) * lineSpacing.lines;
					const last = (): boolean => fill(tokens, from, stop, [{ left: 0, right: areas[area]!.width }], first, effective, false).end === stop;
					/** Only one word of the paragraph is left; beside a gap it counts when it stands behind the shape. */
					const word = (): boolean => tokens.filter((token) => token.to > from && !isSpace(token)).length === 1 && (!spans.length || inserts.some((insert) => insert.end === from));
					// Beside a shape of this text Publisher tries again a line lower, and beside one at the left that is
					// wider than the line half a line lower, with the space around the paragraph.
					const lower = beside
						? top + (sides.isWide(top - lead) ? (spaced + lead + (last() ? spaceAfterPoints : 0)) / 2 : spaced + (word() ? spaceAfterPoints : 0))
						: areas[area]!.below?.(top, tall, spaced + ((spans.length ? last() : (single ?? (first && last()))) ? spaceAfterPoints : 0));
					if (lower !== undefined && lower > top && tries < 1000) {
						top = lower;
						place();
						continue;
					}
					if (nextArea()) continue;
					// Nothing takes this word, so it is cut in the full width.
					const all = areas[area]!.spans(Number.POSITIVE_INFINITY, tall);
					line = fill(tokens, from, stop, all.slice(0, 1), first, effective, false);
				}
				if (heightOf(line.tall) <= tall + NEAR || tries > 8) break;
				tall = heightOf(line.tall);
			}
			tall = heightOf(line.tall);
			// The space between lines is under each of them, but not needed under the last one.
			const need = 'points' in lineSpacing ? lineSpacing.points : tall * Math.min(1, lineSpacing.lines);
			const step = 'points' in lineSpacing ? lineSpacing.points : need + lettersOf(line.tall) * Math.max(0, lineSpacing.lines - 1);
			// A shape at the side needs room below its line.
			const under = line.sides.length ? step + (line.end === stop ? spaceAfterPoints : 0) + Math.max(...line.sides.map(SideShapes.height)) : need;
			if (inArea && top + Math.max(need, under) > areas[area]!.height + NEAR && nextArea()) continue;
			// Publisher shows no text from such a line on, but only when it is not the first one.
			if (lines.length && line.sides.some((shape) => shape.width > areas[area]!.width + NEAR)) refusePub('Text with a shape at its side that is wider than the lines is not measured');
			lines.push({ area, top, height: need, start: from, end: line.end });
			if (lines.length > MAX_LINES) refusePub('The text has too many lines');
			heights[area] = Math.max(heights[area]!, top + (inArea && top + under > areas[area]!.height + NEAR ? Math.max(need, under) : need));
			if (line.cut && lines.length <= WHOLE_WORDS && top + need <= areas[area]!.height + NEAR) cut ??= lines.length - 1;
			top += step;
			inArea++;
			lead = 0;
			single = first && line.end === stop;
			sides.add(line.sides);
			first = false;
			const broke = text[line.end - 1] === '\v' && line.end > from;
			if (line.end < stop || broke) place();
			from = line.end;
			if (from >= stop && !broke) break;
		}
		if (number < paragraphs.length - 1) top += spaceAfterPoints;
		place();
	});
	// Shapes that still wait stand below the others.
	for (lead = 0; sides.waits; place()) top = Math.max(top, sides.bottom);
	return { lines, heights, depths: depths.map((depth, i) => Math.max(depth, heights[i]!)), cut };
}
