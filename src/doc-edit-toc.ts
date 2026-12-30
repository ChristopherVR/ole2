/**
 * Entries of a TOC field: headings by style, outline level or name of style,
 * captions of a sequence and TC fields, as Word 16 builds them ([MS-DOC]
 * 2.9.90 flt 13, ECMA-376 part 1, 17.16.5.68).
 *
 * @module doc-edit-toc
 */
import { append, isDeleted, appendField, appendRich, NO_FORMAT, richText, visibleCharacters } from './doc-edit-field-content.js';
import type { FieldContent, RichText, VisibleCharacter } from './doc-edit-field-content.js';
import { columnWidth, documentPlace, EDGE, entryArgument, entryText, estimatedWidth, hasTabs, inEntryStory, mainPosition, message, entryPage, sectionAt, tabStops, unescaped } from './doc-edit-field-entries.js';
import type { DocFieldLayout } from './doc-edit-field-entries.js';
import { styleParagraphProps } from './doc-edit-ops.js';
import { concatBytes, prl, prl16 } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';
import type { ParsedField } from './doc-field-code.js';
import { skip } from './doc-field-format.js';
import { listPlaces } from './doc-list-numbers.js';
import type { DocField } from './doc-objects-types.js';
import { unlistedFields } from './doc-unlisted-fields.js';

const TOC_STYLE = 19, FIGURES_STYLE = 35, HYPERLINK_STYLE = 85;
const TYPES = { PAGEREF: 0x25, HYPERLINK: 0x58, SEQ: 0x0c } as const;
const KNOWN = new Set([...'oufcatlbsdnpwxhz']);

/** Gives styles, bookmarks and results of other fields to the builders. */
export interface EntrySource {
	readonly src: EditSource;
	/** Field instructions with nested fields worked out. */
	parse(f: Pick<DocField, 'cpBegin' | 'cpSeparator' | 'cpEnd'>): ParsedField;
	readonly layout: DocFieldLayout | undefined;
	/** istd of a built-in style; it is added when the document does not have it. */
	style(sti: number): number;
	/** Name of a hidden bookmark over a range. */
	bookmark(start: number, end: number): string;
	/** The number a sequence has reached before `cp`. */
	sequence(name: string, cp: number): number;
	/** Position in the document of the caller. */
	origin(cp: number): number;
}

interface Entry {
	/** Where it stands in the main text, for the order and the page. */
	readonly place: number;
	readonly level: number;
	readonly start: number;
	readonly end: number;
	readonly characters: readonly VisibleCharacter[];
	readonly number?: { readonly text: string; readonly tab: boolean; readonly look: Uint8Array };
	readonly noPage?: boolean;
}

function range(value: string | undefined, fallback: readonly [number, number]): readonly [number, number] {
	if (!value?.trim()) return fallback;
	const m = /^\s*(\d)(?:\s*-\s*(\d))?\s*$/u.exec(value) ?? skip('bad-instruction');
	return [Number(m[1]), Number(m[2] ?? m[1])];
}

const within = (n: number, [a, b]: readonly [number, number]) => n >= a && n <= b;

/** Level of a paragraph in the table by its style or outline level. */
function levels(source: EntrySource, p: ParsedField): (paragraph: EditSource['paragraphs'][number]) => number | undefined {
	const { styles } = source.src.formatting;
	const { switches } = p;
	const none = !['o', 'u', 't', 'f', 'c', 'a'].some((k) => switches.has(k));
	const headings = switches.has('o') || none ? range(switches.get('o'), [1, 9]) : undefined;
	const outline = switches.has('u') ? range(switches.get('o'), [1, 9]) : undefined;
	const named = new Map<number, number>();
	if (switches.has('t')) {
		const parts = (switches.get('t') ?? '').split(/[,;]/u).map((s) => s.trim());
		for (let i = 0; i < parts.length; i += 2) {
			const level = Number(parts[i + 1]);
			if (!parts[i] || !Number.isInteger(level) || level < 1 || level > 9) skip('bad-instruction');
			const style = styles.find((s) => s?.type === 'paragraph' && s.name.split(',').some((n) => n.trim().toLowerCase() === parts[i]!.toLowerCase()));
			if (style) named.set(style.istd, level);
		}
	}
	return (paragraph) => {
		const own = named.get(paragraph.style);
		if (own !== undefined) return own;
		const sti = styles[paragraph.style]?.sti ?? 0;
		if (headings && sti >= 1 && sti <= 9 && within(sti, headings)) return sti;
		const level = (paragraph.props.outlineLevel ?? 9) + 1;
		return outline && level <= 9 && within(level, outline) ? level : undefined;
	};
}

/** Formatting of a number: that of its list level, over the mark of the paragraph. */
function numberLook(level: { character: EditSource['paragraphs'][number]['markProps'] } | undefined): Uint8Array {
	if (!level) return NO_FORMAT;
	const { bold, italic, color, fontIds } = level.character;
	const font = fontIds ?? {};
	return concatBytes([
		...(bold === undefined ? [] : [prl(0x0835, Number(bold))]), ...(italic === undefined ? [] : [prl(0x0836, Number(italic))]),
		...(font.ascii === undefined ? [] : [prl16(0x4a4f, font.ascii)]), ...(font.eastAsia === undefined ? [] : [prl16(0x4a50, font.eastAsia)]), ...(font.hAnsi === undefined ? [] : [prl16(0x4a51, font.hAnsi)]),
		...(color === undefined ? [] : [prl(0x6870, ...[0, 2, 4].map((i) => Number.parseInt(color.slice(i, i + 2), 16)), 0)]),
	]);
}

/** Text as it stands in an entry: a line break is a space, and so are all tabs after the first. */
function flatten(characters: readonly VisibleCharacter[], keepTabs: boolean, keepBreaks: boolean, hasTab: boolean): VisibleCharacter[] {
	let tab = hasTab;
	return characters.map((c) => {
		if (c.ch === '\u000b') return keepBreaks ? c : { ...c, ch: ' ' };
		if (c.ch !== '\t' || keepTabs || !tab) { tab ||= c.ch === '\t'; return c; }
		return { ...c, ch: ' ' };
	});
}

function collect(source: EntrySource, f: DocField, p: ParsedField): Entry[] {
	const { src } = source;
	const { switches } = p;
	const limits = switches.has('b') ? src.bookmarks.find((b) => b.name.toLowerCase() === (switches.get('b') ?? '').toLowerCase()) ?? skip('missing-bookmark') : undefined;
	// Headings inside other tables of contents and indexes do not count either.
	const tables = [f, ...src.fields.filter((x) => /^\s*(?:TOC|INDEX|TOA)\b/iu.test(x.instruction))];
	const wanted = (cp: number) => !tables.some((x) => cp >= x.cpBegin && cp <= x.cpEnd) && (!limits || (cp >= limits.cpStart && cp < limits.cpEnd));
	const out: Entry[] = [];
	const caption = (switches.get('c') ?? switches.get('a'))?.toLowerCase();
	const names = switches.has('c') || switches.has('a');
	if (names && !caption) skip('bad-instruction');
	const entries = [...src.fields, ...unlistedFields(src)].filter((x) => /^\s*(?:TC|SEQ)\b/iu.test(x.instruction)).map((x) => ({ field: x, parsed: source.parse(x) }));
	const captions = entries.filter((x) => names && x.parsed.name === 'SEQ' && x.parsed.args[0]?.text.toLowerCase() === caption);
	const levelOf = levels(source, p);
	const places = listPlaces(src.formatting);
	for (const paragraph of src.paragraphs) {
		if (!inEntryStory(src, paragraph.cpStart) || !wanted(paragraph.cpStart) || paragraph.props.tableRowEnd || paragraph.props.innerTableRowEnd) continue;
		const sequence = captions.find((x) => x.field.cpBegin >= paragraph.cpStart && x.field.cpBegin < paragraph.cpEnd);
		const level = sequence ? 1 : levelOf(paragraph);
		const place = level && mainPosition(src, paragraph.cpStart);
		if (!level || place === undefined) continue;
		const end = paragraph.cpEnd - 1;
		let start = paragraph.cpStart;
		if (sequence && !switches.has('c')) {
			// Without the label and number, and without what separates them from the text.
			start = sequence.field.cpEnd + 1;
			while (start < end && /[\s:.]/u.test(src.ctx.text[start]!)) start++;
		}
		let characters = visibleCharacters(src, start, end);
		// Word leaves spaces at the end out, but keeps one before deleted text.
		if (!isDeleted(src, end - 1)) while (characters.at(-1)?.ch === ' ') characters = characters.slice(0, -1);
		const item = switches.has('a') && !switches.has('c') ? undefined : places.get(paragraph.cpStart);
		if (!characters.some((c) => !/\s/u.test(c.ch)) && !item) continue;
		const text = item && (item.isBullet ? item.levels[item.level]!.text : item.text ?? skip('unsupported-number-format'));
		const own = item?.levels[item.level];
		out.push({
			place, level, start, characters,
			// The bookmark ends with the last character a reader sees.
			end: (characters.filter((c) => c.ch !== ' ').at(-1)?.cp ?? end - 1) + 1,
			...(text && own && { number: { text, tab: own.follow === 'tab', look: numberLook(own) } }),
		});
	}
	if (switches.has('f')) {
		const id = (switches.get('f') || 'C').toUpperCase();
		const kept = range(switches.get('l'), [1, 9]);
		for (const { field, parsed } of entries) {
			if (parsed.name !== 'TC' || !wanted(field.cpBegin) || (parsed.switches.get('f') || 'C').toUpperCase() !== id) continue;
			const level = Number(parsed.switches.get('l') || 1);
			const place = mainPosition(src, field.cpBegin);
			if (place === undefined || !within(level, kept)) continue;
			const argument = entryArgument(src, field);
			if (!argument.length) continue;
			out.push({ place, level, start: argument[0]!.cp, end: argument.at(-1)!.cp + 1, characters: unescaped(argument), noPage: parsed.switches.has('n') });
		}
	}
	return out.map((e, i) => ({ e, i })).sort((a, b) => a.e.place - b.e.place || a.i - b.i).map((x) => x.e);
}

/** Entries with their page numbers, as the result of the field. */
export function tocContent(source: EntrySource, f: DocField, p: ParsedField): FieldContent {
	const { src, layout } = source;
	const { switches } = p;
	for (const key of switches.keys()) if (!KNOWN.has(key)) skip('unsupported-switch');
	const width = columnWidth(sectionAt(src, documentPlace(src, f.cpBegin) ?? skip('outside-main-text')));
	// Headers have the page number at the right too, but no dots before it.
	const last = f.story === 'headers' ? 'right' : 'leader';
	const entries = collect(source, f, p);
	const figures = switches.has('c') || switches.has('a');
	if (!entries.length) return message(figures ? 'No table of figures entries found.' : 'No table of contents entries found.');
	const link = switches.has('h');
	const withoutPages = switches.has('n') ? range(switches.get('n'), [1, 9]) : undefined;
	const separator = switches.has('p') ? switches.get('p')! : '\t';
	const paragraphs = entries.map((e) => {
		const istd = source.style(figures ? FIGURES_STYLE : TOC_STYLE + e.level - 1);
		if (e.characters.some((c) => /[\u0000-\u0008\u000c\u000e-\u001d]/u.test(c.ch))) skip('unsupported-content');
		const plain = concatBytes([prl(0x0875, 1), prl16(0x486d, 0x400), prl16(0x486e, 0x400)]);
		const quiet = switches.has('z') ? concatBytes([plain, prl(0x0811, 1)]) : plain;
		const linked = link ? concatBytes([prl16(0x4a30, source.style(HYPERLINK_STYLE)), plain]) : plain;
		const text = flatten(e.characters, switches.has('w'), switches.has('x'), e.number?.tab === true);
		const shown = richText();
		if (e.number) {
			append(shown, e.number.text, concatBytes([linked, e.number.look]));
			append(shown, e.number.tab ? '\t' : ' ', plain);
		}
		appendRich(shown, entryText(src, text, link, linked));
		const paged = !e.noPage && !(withoutPages && within(e.level, withoutPages));
		if (paged) appendPage(source, shown, e, { quiet, plain, separator: e.number?.tab && !text.length && separator === '\t' ? '' : separator, sequence: switches.get('s'), divider: switches.get('d') ?? '-' });
		const line: RichText = link ? appendField(richText(), TYPES.HYPERLINK, `HYPERLINK \\l "${source.bookmark(e.start, e.end)}"`, shown, linked, 0x0c) : shown;
		append(line, '\r', plain);
		const first = shown.text.indexOf('\t');
		const inner = text.length > 0 && (e.number?.tab || text.some((c) => c.ch === '\t'));
		const stops = hasTabs(src, istd) ? NO_FORMAT : tabStops([
			...(inner && !switches.has('w') ? innerTab(source, istd, shown.text.slice(0, first), width).map((at) => ({ at, kind: 'left' as const })) : []), { at: width - EDGE, kind: last },
		]);
		return { ...line, istd, grpprl: stops };
	});
	return { paragraphs, tail: richText() };

	function appendPage(from: EntrySource, to: RichText, e: Entry, look: { quiet: Uint8Array; plain: Uint8Array; separator: string; sequence: string | undefined; divider: string }): void {
		if (!layout) return skip('no-layout');
		// The page is asked for where the entry stands, and shown in the format of that section.
		const page = entryPage(src, { pageNumber: (cp) => layout.pageNumber(from.origin(cp)) }, e.start, e.place) ?? skip('no-page-number');
		append(to, look.separator, look.quiet);
		const name = from.bookmark(e.start, e.end);
		if (look.sequence !== undefined) {
			const count = String(from.sequence(look.sequence, e.start));
			appendField(to, TYPES.SEQ, `SEQ ${look.sequence} ${name} \\* ARABIC`, append(richText(), count, look.quiet), look.quiet);
			append(to, look.divider, look.quiet);
		}
		appendField(to, TYPES.PAGEREF, `PAGEREF ${name} \\h`, append(richText(), page.text, look.quiet), look.quiet);
	}
}

/** Space Word leaves between a number and the text after it. */
const GAP = 240;

/**
 * Stop for the text after a number: the left indent of the first table of contents style that lies behind the
 * number and a gap, or else that place itself. None when the text goes on at the hanging indent of the style.
 */
function innerTab(source: EntrySource, istd: number, text: string, width: number): number[] {
	const { src, layout } = source;
	const { left, first, ...font } = styleProps(src, istd);
	const long = layout?.measureText?.(text, font) ?? estimatedWidth(text, font);
	if (first < left && 2 * first + long <= left) return [];
	const behind = first + long + GAP;
	const indents = Array.from({ length: 9 }, (_, i) => {
		const own = src.formatting.styles.find((s) => s?.sti === TOC_STYLE + i);
		return own ? styleParagraphProps(src, own.istd).indentLeftTwips ?? 0 : i * GAP;
	});
	return [Math.min(width - EDGE - 1, Math.round(indents.find((x) => x > behind) ?? behind))];
}

function styleProps(src: EditSource, istd: number): { left: number; first: number; sizePt: number; fontName: string | undefined; bold: boolean; italic: boolean; kerning: boolean } {
	let sizePt: number | undefined, kerningPt: number | undefined, fontId: number | undefined, bold: boolean | undefined, italic: boolean | undefined;
	const seen = new Set<number>();
	for (let at: number | undefined = istd; at !== undefined && !seen.has(at); at = src.formatting.styles[at]?.basedOn) {
		seen.add(at);
		const c = src.formatting.styles[at]?.character;
		sizePt ??= c?.sizePt;
		kerningPt ??= c?.kerningPt;
		fontId ??= c?.fontIds?.ascii;
		bold ??= c?.bold;
		italic ??= c?.italic;
	}
	const { indentLeftTwips = 0, firstLineTwips = 0 } = styleParagraphProps(src, istd);
	return { left: indentLeftTwips, first: Math.max(0, indentLeftTwips + firstLineTwips), sizePt: sizePt ?? 10, fontName: fontId === undefined ? src.formatting.defaultFonts.ascii : src.formatting.fonts[fontId]?.name, bold: bold === true, italic: italic === true, kerning: !!kerningPt && kerningPt <= (sizePt ?? 10) };
}
