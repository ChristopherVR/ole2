/**
 * What tables of contents and indexes share: the layout of the caller, the
 * text and look of entries, the arguments of entry fields and the tab stops.
 *
 * @module doc-edit-field-entries
 */
import { append, keepSymbols, NO_FORMAT, richText, visibleCharacters } from './doc-edit-field-content.js';
import type { FieldContent, RichText, VisibleCharacter } from './doc-edit-field-content.js';
import { styleParagraphProps } from './doc-edit-ops.js';
import { concatBytes, filterPrls, prl } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import { fontKerning } from './doc-font-kerning.js';
import { fontWidth } from './doc-font-widths.js';
import { chapterText, listPlaces } from './doc-list-numbers.js';
import { levelNumber } from './doc-number-formats.js';
import type { DocField } from './doc-objects-types.js';
import type { DocSection } from './doc-sections.js';
import { findSprm } from './doc-sprm.js';

/** Font of a text to measure. */
export interface DocMeasuredFont {
	readonly fontName: string | undefined;
	readonly sizePt: number;
	readonly bold: boolean;
	readonly italic: boolean;
	/** Whether pairs of letters are kerned at this size. */
	readonly kerning?: boolean;
}

/**
 * Page numbers from the layout of the caller. Positions are absolute CPs of the document as it is when
 * `updateFields` is called. New results can move text to other pages: lay the document out again and
 * update once more when page numbers matter, as Word does when it prints.
 */
export interface DocFieldLayout {
	/**
	 * The number of the page a character is on, counted as the page shows it: a section can start again from
	 * another number. The format of the section, such as Roman, is added. Give a string to show it as it is,
	 * and `undefined` when the page is not known; the field then keeps its result. An index also asks for the
	 * pages of text in footnotes and endnotes; footnotes and text boxes without one count for the page of
	 * their mark or anchor.
	 */
	pageNumber(cp: number): number | string | undefined;
	/** Number of pages of the document, for NUMPAGES. */
	readonly pageCount?: number;
	/** Number of pages of a section, for SECTIONPAGES. */
	sectionPageCount?(section: number): number | undefined;
	/**
	 * Width of a text in twips. It places the tab stop after a number; the widths of 29 usual fonts are known
	 * without it, and those of others are estimated.
	 */
	measureText?(text: string, font: DocMeasuredFont): number;
}

const FORMAT = 0x300e, CHAPTER = 0x3001, SEPARATOR = 0x3000;
/** Between the number of a chapter and that of a page ([MS-OSHARED] CNS). */
const SEPARATORS = ['-', '.', ':', '\u2014', '\u2013'];

/** Text of the number a page shows, in the format of its section. `at` is the place in the main text it belongs to. */
export function pageText(src: EditSource, layout: DocFieldLayout, cp: number, at: number): { text: string; number?: number } | undefined {
	const page = layout.pageNumber(cp);
	if (page === undefined) return undefined;
	if (typeof page === 'string') return { text: page };
	if (!Number.isSafeInteger(page) || page < 0) return skip('invalid-page-number');
	const section = sectionAt(src, at);
	const value = (op: number) => (section && findSprm(section.sprms, op)?.operand[0]) ?? 0;
	const text = levelNumber(page, value(FORMAT)) ?? skip('unsupported-number-format');
	const chapter = value(CHAPTER) ? chapterNumber(src, value(CHAPTER), at) : undefined;
	return { text: chapter === undefined ? text : `${chapter}${SEPARATORS[value(SEPARATOR)] ?? '-'}${text}`, number: page };
}

/** The page of an entry. Footnotes and boxes stand on the page of their mark or anchor when the layout does not say otherwise. */
export function entryPage(src: EditSource, layout: DocFieldLayout, cp: number, at: number): ReturnType<typeof pageText> {
	const story = src.ctx.storyOf(cp);
	return pageText(src, layout, cp, at) ?? (story === 'footnotes' || story === 'textboxes' ? pageText(src, layout, at, at) : undefined);
}

const chapters = new WeakMap<EditSource, Map<number, { cp: number; text: string }[]>>();

/** Number of the chapter at a place: that of the last heading of a level before it, or else of the first one. */
function chapterNumber(src: EditSource, level: number, at: number): string | undefined {
	let known = chapters.get(src);
	if (!known) chapters.set(src, (known = new Map()));
	let headings = known.get(level);
	if (!headings) {
		const places = listPlaces(src.formatting);
		headings = src.paragraphs.flatMap((p) => {
			if (src.ctx.storyOf(p.cpStart) !== 'main' || src.formatting.styles[p.style]?.sti !== level) return [];
			const place = places.get(p.cpStart);
			if (!place || place.isBullet) return [];
			const text = chapterText(place) ?? skip('unsupported-number-format');
			return text ? [{ cp: p.cpStart, text }] : [];
		});
		known.set(level, headings);
	}
	return (headings.filter((h) => h.cp <= at).at(-1) ?? headings[0])?.text;
}

/** Section of a position in the main text. */
export const sectionAt = (src: EditSource, cp: number): DocSection | undefined =>
	src.structure.sections.find((s) => cp >= s.start && cp < s.end) ?? (cp < src.ctx.extents.main.length ? src.structure.sections.at(-1) : undefined);

/** Main-story position of text: its own, or that of the shape its text box belongs to. Undefined in other stories. */
export function mainPosition(src: EditSource, cp: number): number | undefined {
	const story = src.ctx.storyOf(cp);
	if (story === 'main') return cp;
	if (story !== 'textboxes') return undefined;
	const { start } = src.ctx.extents.textboxes;
	return src.structure.textboxes.find((b) => b.story === 'textboxes' && cp >= start + b.range.start && cp < start + b.range.end)?.anchorCp;
}

/** Place in the main text that any text belongs to: notes and boxes count for their marks, headers for the start of their section. */
export function documentPlace(src: EditSource, cp: number): number | undefined {
	const { ctx, structure } = src, story = ctx.storyOf(cp);
	if (story === 'main' || story === 'textboxes') return mainPosition(src, cp);
	if (story === 'headers') {
		const at = cp - ctx.extents.headers.start;
		const own = structure.headersFooters.find((h) => at >= h.range.start && at < h.range.end);
		return own && structure.sections[own.section]?.start;
	}
	if (story === 'headerTextboxes') {
		const { start } = ctx.extents.headerTextboxes;
		const anchor = structure.textboxes.find((b) => b.story === story && cp >= start + b.range.start && cp < start + b.range.end)?.anchorCp;
		return anchor === undefined ? undefined : documentPlace(src, anchor);
	}
	if (story !== 'footnotes' && story !== 'endnotes' && story !== 'comments') return undefined;
	const at = cp - ctx.extents[story].start;
	return structure[story].find((n) => at >= n.range.start && at < n.range.end)?.refCp;
}

/** Entries come from the main text and its text boxes. */
export const inEntryStory = (src: EditSource, cp: number): boolean => ['main', 'textboxes'].includes(src.ctx.storyOf(cp) ?? '');

/** Width of a column of text at a field. */
export function columnWidth(section: DocSection | undefined, columns?: number): number {
	if (!section) return skip('outside-main-text');
	const width = section.pageWidthTwips - section.marginLeftTwips - section.marginRightTwips - section.gutterTwips;
	const n = columns ?? section.columnCount;
	if (columns === undefined && !section.columnsEvenlySpaced) return section.columns[0]?.widthTwips ?? width;
	return Math.floor((width - (n - 1) * section.columnSpacingTwips) / n);
}

/** Word puts the right tab stop of entries this far from the edge of the text. */
export const EDGE = 10;

export function tabStops(stops: readonly { at: number; kind: 'left' | 'right' | 'leader' }[]): Uint8Array {
	const n = stops.length;
	return Uint8Array.from([0x0d, 0xc6, 2 + n * 3, 0, n, ...stops.flatMap((s) => [s.at & 255, s.at >>> 8]), ...stops.map((s) => ({ leader: 0x0a, right: 2, left: 0 })[s.kind])]);
}

/** Tab stops of a style, which replace those of the entries. */
export const hasTabs = (src: EditSource, istd: number): boolean => Boolean(styleParagraphProps(src, istd).tabs?.length);

/** Formatting that belongs to the place of a text, not to its look: size, language, proofing and tracking marks. */
const PLACE = new Set([0x4a43, 0x4a61, 0x486d, 0x486e, 0x485f, 0x4873, 0x4874, 0x0875, 0x6815, 0x6816, 0x6817, 0x4a30, 0x2a86, 0x083c]);
/** What a link replaces by its own look. */
const LINKED = new Set([0x2a42, 0x6870, 0x2a3e, 0x6877]);

/** Look an entry takes over from the text it is made of. */
export function entryLook(src: EditSource, grpprl: Uint8Array, link: boolean): Uint8Array {
	const style = filterPrls(grpprl, (op) => op === 0x4a30);
	const own: Uint8Array[] = [];
	const seen = new Set<number>();
	for (let istd = style.length ? style.at(-2)! | (style.at(-1)! << 8) : undefined; istd !== undefined && !seen.has(istd); istd = src.formatting.styles[istd]?.basedOn) {
		seen.add(istd);
		own.unshift(...(src.formatting.styles[istd]?.characterSprms ?? []).map((s) => sprmBytes(s.opcode, s.operand)));
	}
	return filterPrls(concatBytes([...own, keepSymbols(grpprl)]), (op) => !PLACE.has(op) && !(link && LINKED.has(op)));
}

function sprmBytes(opcode: number, operand: Uint8Array): Uint8Array {
	const variable = opcode >>> 13 === 6;
	return Uint8Array.from([opcode & 255, opcode >>> 8, ...(variable ? [operand.length] : []), ...operand]);
}

/** Entry text from characters; looks are shared between runs. */
export function entryText(src: EditSource, characters: readonly Pick<VisibleCharacter, 'ch' | 'grpprl'>[], link: boolean, extra: Uint8Array = NO_FORMAT): RichText {
	const looks = new Map<Uint8Array, Uint8Array>();
	const out = richText();
	for (const { ch, grpprl } of characters) {
		let look = looks.get(grpprl);
		if (!look) looks.set(grpprl, (look = concatBytes([extra, entryLook(src, grpprl, link)])));
		append(out, ch, look);
	}
	return out;
}

/** Characters of the first argument of an XE or TC field, without its quotes. Escaped characters keep their backslash. */
export function entryArgument(src: EditSource, f: Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>): VisibleCharacter[] {
	// Word hides these fields, and with them their text.
	const code = visibleCharacters(src, f.cpBegin + 1, f.cpSeparator ?? f.cpEnd, { hidden: true });
	let at = 0;
	const isSpace = () => /\s/u.test(code[at]?.ch ?? '');
	const isQuote = (i: number) => /["\u201c\u201d]/u.test(code[i]?.ch ?? '');
	while (isSpace()) at++;
	while (at < code.length && !isSpace() && !isQuote(at)) at++;
	while (isSpace()) at++;
	const quoted = isQuote(at);
	if (quoted) at++;
	const out: VisibleCharacter[] = [];
	for (; at < code.length; at++) {
		if (code[at]!.ch === '\\' && /[\\":;]/u.test(code[at + 1]?.ch ?? '')) { out.push(code[at]!, code[++at]!); continue; }
		if (quoted ? isQuote(at) : isSpace()) break;
		out.push(code[at]!);
	}
	return out;
}

/** Drop the backslashes of escaped characters. */
export const unescaped = <T extends { ch: string }>(characters: readonly T[]): T[] =>
	characters.filter((c, i) => c.ch !== '\\' || (i > 0 && characters[i - 1]!.ch === '\\'));

/** Width of a text in twips, for the tab stop after a number when the caller does not measure text; rough for a font that is not known. */
export function estimatedWidth(text: string, font: DocMeasuredFont): number {
	const known = font.fontName && fontWidth(text, font.fontName, font.bold, font.italic);
	if (font.fontName && known !== undefined && known !== '') return (known + (font.kerning ? fontKerning(text, font.fontName, font.bold, font.italic) : 0)) * font.sizePt * 20;
	const fixed = /courier|mono|consol/iu.test(font.fontName ?? '');
	let ems = 0;
	for (const c of text) {
		ems += fixed ? 0.6 : /[.,:;!'|()[\]\sijlI1ft/\\-]/u.test(c) && c !== '1' ? 0.28 : /\d/u.test(c) ? 0.5 : /[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7a3\uff00-\uffef]/u.test(c) ? 1 : /[A-Z]/u.test(c) ? 0.68 : /[mw]/u.test(c) ? 0.75 : 0.47;
	}
	return ems * font.sizePt * 20;
}

/** Message in place of a table without entries. */
export const message = (text: string): FieldContent => ({ paragraphs: [], tail: append(richText(), text, concatBytes([prl(0x0835, 1), prl(0x085c, 1), prl(0x0875, 1)])) });
