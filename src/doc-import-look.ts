/**
 * The format switches of a field whose result comes from another document.
 *
 * @module doc-import-look
 */
import { append, needsLine, richText } from './doc-edit-field-content.js';
import type { FieldContent, RichText } from './doc-edit-field-content.js';
import { depth, sliceRuns, tableRole } from './doc-edit-ops.js';
import type { ParagraphTable } from './doc-edit-ops.js';
import { concatBytes, filterPrls, inheritableChpx, isTableProperty, prl, splitPrls } from './doc-edit-prl.js';
import { paragraphAt, readBlock } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import type { FormatImport } from './doc-import-formats.js';
import type { DocField } from './doc-objects-types.js';

/** `MERGEFORMAT` keeps the look of the present result word by word, `CHARFORMAT` gives the look of the field code. */
export type FormatSwitch = 'MERGEFORMAT' | 'CHARFORMAT';

/** Give new content the look that the switch of the field asks for. `before` is the present result, unless it is still there. */
export function dress(src: EditSource, f: DocField, look: FormatSwitch | undefined, content: FieldContent, formats: FormatImport, before?: readonly OldParagraph[]): void {
	if (look === 'CHARFORMAT') likeCode(src, f, content, formats);
	else if (look === 'MERGEFORMAT') likeBefore(before ?? present(src, f), content, formats, paragraphAt(src, f.cpEnd).style, depth(paragraphAt(src, f.cpBegin)));
}

/** All text looks as the first letter of the field code, in the paragraph style that it has once the content is there. */
function likeCode(src: EditSource, f: DocField, content: FieldContent, formats: FormatImport): void {
	const p = paragraphAt(src, f.cpBegin), block = readBlock(src, p.cpStart, p.cpEnd);
	const letter = src.ctx.text.slice(f.cpBegin + 1).search(/\S/u) + f.cpBegin + 1 - p.cpStart;
	const code = inheritableChpx(sliceRuns(block.runs, letter, letter + 1)[0]!.grpprl), last = paragraphAt(src, f.cpEnd).style;
	// The line that a table needs before it is the first paragraph then.
	const style = needsLine(content) ? last : content.paragraphs[0]?.istd ?? p.style;
	const set = (x: RichText, istd: number) => {
		const grpprl = formats.characterLook(style, code, istd);
		restyle(x, sizes(formats, istd), () => grpprl);
	};
	for (const x of content.paragraphs) set(x, x.istd);
	content.line &&= formats.characterLook(style, code, last);
	set(content.tail, content.paragraphs.length ? last : style);
}

const CHARACTER_STYLE = 0x4a30;
/** What a character is, rather than how it looks: marks, symbols, places of pictures. */
const KIND: ReadonlySet<number> = new Set([0x0855, 0x6a03, 0x6a09, 0x680e, 0x080a, 0x0806]);
/** Languages and "no proofing", which text keeps. */
const PROOFING: ReadonlySet<number> = new Set([0x486d, 0x486e, 0x0875]);
const COMMENT = '\u0005', DRAWING = '\u0008';
/** Size of Western and of complex text. */
const SIZES = [0x4a43, 0x4a61];
const sizes = (formats: FormatImport, istd: number) => SIZES.map((op) => formats.property(istd, op) ?? prl(op, 20, 0));

/** The look of one run in place of the one it has; `size` holds those of the paragraph style. */
function dressed(ch: string, own: Uint8Array, look: Uint8Array, size: readonly Uint8Array[]): Uint8Array {
	const has = new Set(splitPrls(look).map((p) => p.opcode));
	const kind = filterPrls(own, (op) => KIND.has(op) || (ch !== DRAWING && ch !== COMMENT && PROOFING.has(op) && !has.has(op)));
	// Where a character style goes, Word takes what both have away: bold on bold is plain. A comment mark keeps its style and takes the look as it is.
	const mine = splitPrls(own), both = new Set(ch !== COMMENT && mine.some((p) => p.opcode === CHARACTER_STYLE) ? mine.map((p) => p.bytes.join()) : []);
	const rest = both.size ? concatBytes(splitPrls(look).filter((p) => !both.has(p.bytes.join())).map((p) => p.bytes)) : look;
	if (ch === COMMENT) return concatBytes([filterPrls(own, (op) => op === CHARACTER_STYLE), ...size.filter((_, i) => !has.has(SIZES[i]!)), filterPrls(rest, (op) => op !== CHARACTER_STYLE), kind]);
	return kind.length ? concatBytes([rest, kind]) : rest;
}

/** Give the characters of a text another look; those that `look` has none for keep theirs. */
function restyle(x: RichText, size: readonly Uint8Array[], look: (offset: number) => Uint8Array | undefined): void {
	const out = richText();
	let at = 0;
	for (const r of x.runs) {
		// Characters with the same look share it, so they are written as one run.
		const made = new Map<Uint8Array, Uint8Array>(), end = at + r.length;
		for (; at < end; at++) {
			const ch = x.text[at]!, wanted = look(at);
			if (!wanted) { append(out, ch, r.grpprl); continue; }
			const grpprl = made.get(wanted) ?? dressed(ch, r.grpprl, wanted, size);
			made.set(wanted, grpprl);
			append(out, ch, grpprl);
		}
	}
	x.runs = out.runs;
}

/** The look of the piece that holds a character; characters are asked for in their order. */
function inTurn(pieces: readonly { readonly end: number; readonly grpprl: Uint8Array | undefined }[]): (offset: number) => Uint8Array | undefined {
	let i = 0;
	return (offset) => {
		while (i < pieces.length && pieces[i]!.end <= offset) i++;
		return pieces[i]?.grpprl;
	};
}

/** Where the columns of a row begin and end. */
const edges = (p: { readonly grpprl: Uint8Array }) => splitPrls(p.grpprl).filter((x) => x.opcode === 0xd608).map((x) => x.bytes.slice(4, 7 + 2 * x.bytes[4]!).join()).at(-1);

type Paragraph = FieldContent['paragraphs'][number];

export interface OldParagraph {
	readonly istd: number;
	readonly grpprl: Uint8Array;
	/** Looks of its words and the characters between them. */
	readonly looks: readonly Uint8Array[];
	/** Set for text of a table within the result. */
	readonly place?: Place | undefined;
}

/** What a paragraph of a table ends, and whether a table inside it holds the paragraph. */
interface Place {
	readonly ends: ParagraphTable;
	readonly inner: boolean;
}
const placeOf = (role: ParagraphTable, level: number): Place | undefined => (level > 0 ? { ends: role, inner: level > 1 } : undefined);
const itap = (grpprl: Uint8Array) => splitPrls(grpprl).filter((x) => x.opcode === 0x6649).at(-1)?.bytes[2] ?? 1;
const flag = (grpprl: Uint8Array, opcode: number) => filterPrls(grpprl, (op) => op === opcode).at(-1) === 1;

/** The paragraphs of the present result, the last one with what it has before the end of the field. */
export function present(src: EditSource, f: DocField): OldParagraph[] {
	const start = f.cpSeparator === undefined ? f.cpEnd : f.cpSeparator + 1;
	if (start >= f.cpEnd) return [];
	const outer = depth(paragraphAt(src, f.cpBegin));
	return src.paragraphs.filter((p) => p.cpEnd > start && p.cpStart <= f.cpEnd).map((p) => {
		const from = Math.max(start, p.cpStart), text = src.ctx.text.slice(from, Math.min(f.cpEnd, p.cpEnd));
		const block = readBlock(src, p.cpStart, p.cpEnd), own = block.paragraphs[0]!, { istd, grpprl } = own.expanded ?? own;
		return { istd, grpprl, place: placeOf(tableRole(p), depth(p) - outer), looks: pieces(text).map(({ at }) => inheritableChpx(sliceRuns(block.runs, from - p.cpStart + at, from - p.cpStart + at + 1)[0]!.grpprl)) };
	});
}

/**
 * Words and the characters between them take the look of those in the same place of the present result, and
 * paragraphs its paragraph formatting. A new paragraph goes on where the one before it stopped. When it is
 * longer than the old paragraph, the rest of it looks as it does in the other document.
 */
function likeBefore(old: readonly OldParagraph[], content: FieldContent, formats: FormatImport, last: number, outer: number): void {
	let at = 0, word = 0, table = false, start = 0, cell = 0, row: number | undefined;
	const next = () => {
		while (at < old.length && word >= old[at]!.looks.length) {
			at++;
			word = 0;
		}
		return old[at];
	};
	const dressText = (x: RichText, istd: number): OldParagraph | undefined => {
		const like = next()?.place ? undefined : old[at], looks: { readonly end: number; readonly grpprl: Uint8Array }[] = [];
		for (const piece of pieces(x.text)) {
			const grpprl = like?.looks[word];
			if (!grpprl) break;
			looks.push({ end: piece.at + piece.length, grpprl });
			word++;
		}
		restyle(x, sizes(formats, like?.istd ?? istd), inTurn(looks));
		return like;
	};
	if (needsLine(content)) {
		// The line before a table counts too.
		const line = append(richText(), '\r', content.line);
		dressText(line, last);
		content.line = line.runs[0]!.grpprl;
	}
	const formatted = (x: Paragraph, like: OldParagraph): Paragraph =>
		({ ...x, istd: like.istd, grpprl: concatBytes([filterPrls(like.grpprl, (op) => !isTableProperty(op)), filterPrls(x.grpprl, isTableProperty)]) });
	/** Text of a table: tables, rows and cells go with those in the same place. */
	const dressCell = (x: Paragraph): Paragraph => {
		if (!table) {
			table = true;
			// What Word does with another style in the first paragraph is not clear.
			const before = next();
			if (before && !before.place && before.istd !== x.istd) skip('unsupported-format');
			// A table goes with the next table. Without one, everything from here on looks as in the other document.
			while (at < old.length && !old[at]!.place) at++;
			word = 0;
			start = at;
			row = undefined;
		}
		if (row === undefined) {
			// More rows than before take part of the text after the old table.
			if (at > start && old[at] && !old[at]!.place) skip('unsupported-format');
			row = at;
			cell = 0;
		}
		const like = old[row]?.place && old[row + cell], end = flag(x.grpprl, 0x2417) || flag(x.grpprl, 0x244c);
		if (!like) {
			if (end) row = undefined;
			return x;
		}
		// Cells with several paragraphs or with tables in them are not measured.
		const whole = end || flag(x.grpprl, 0x244b) || x.text.endsWith('\u0007');
		if (!whole || itap(x.grpprl) > outer + 1 || !like.place || like.place.inner || like.place.ends === 'none') skip('unsupported-format');
		if (end) {
			// Word keeps the widths of the columns, and works out others for more or fewer of them.
			while (old[at]!.place?.ends !== 'row') if (++at >= old.length) skip('unsupported-format');
			if (edges(old[at++]!) !== edges(x)) skip('unsupported-format');
			row = undefined;
			return x;
		}
		if (like.place!.ends === 'row') return skip('unsupported-format');
		cell++;
		const looks = pieces(x.text).map((p, i) => ({ end: p.at + p.length, grpprl: like.looks[i] }));
		restyle(x, sizes(formats, like.istd), inTurn(looks));
		return formatted(x, like);
	};
	content.paragraphs = content.paragraphs.map((x) => {
		if (x.nested) return dressCell(x);
		table = false;
		const before = next();
		if (before?.place && before.istd !== x.istd) skip('unsupported-format');
		const like = dressText(x, x.istd);
		return like ? formatted(x, like) : x;
	});
	dressText(content.tail, last);
}

/** What belongs to a word besides `,`, `.` and `$`, which do so once it holds a digit. */
const LETTER = "\\p{L}\\p{M}'\\u2019+\\u00a0\\u2005\\u200d\\u3000-\\u303f\\u{10000}-\\u{10ffff}\\-";
const PIECE = new RegExp(`(?=[${LETTER}\\p{Nd}])[${LETTER}]*(?:\\p{Nd}[${LETTER}\\p{Nd},.$]*)?|[ \\t]+|[^]`, 'gu');
/** Words, runs of spaces, and every other character by itself. Marks of comments do not count; they go with what follows. */
export function pieces(text: string): { at: number; length: number }[] {
	const places = text.includes(COMMENT) ? [...text.matchAll(/[^\u0005]/g)].map((m) => m.index) : undefined;
	return [...(places ? text.replaceAll(COMMENT, '') : text).matchAll(PIECE)].map((m) => {
		const last = m.index + m[0].length - 1, at = places ? places[m.index]! : m.index;
		return { at, length: (places ? places[last]! : last) + 1 - at };
	});
}
