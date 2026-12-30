/**
 * Text of another document as a field result: paragraphs, tables, pictures,
 * lists, fields, notes, comments, drawings, objects and sections, with the
 * formatting they had. INCLUDETEXT uses it for a document that the caller supplies.
 *
 * @module doc-import-content
 */
import { placeBookmarks, removeBookmarks } from './doc-edit-bookmarks.js';
import { append, contentStart, isTableText, richText, writeContent } from './doc-edit-field-content.js';
import type { FieldContent, RichText } from './doc-edit-field-content.js';
import { depth, sliceRuns } from './doc-edit-ops.js';
import type { EditOutcome, ItemCounts } from './doc-edit-ops.js';
import { inheritableChpx } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { skip } from './doc-field-format.js';
import type { FormatImport } from './doc-import-formats.js';
import { importDrawings } from './doc-import-drawings.js';
import { commentsIn, importComments, importNotes } from './doc-import-notes.js';
import type { Companion } from './doc-import-notes.js';
import { importSections, sectionsIn } from './doc-import-sections.js';
import { TextImport } from './doc-import-text.js';
import type { DocField } from './doc-objects-types.js';

export interface ImportRequest {
	readonly other: EditSource;
	/** Bookmark to take; the whole main text when left out. */
	readonly item: string | undefined;
	/** Formats of the field: `MERGEFORMAT` keeps the look of the result by words, `CHARFORMAT` gives it that of the field code. */
	readonly look: 'MERGEFORMAT' | 'CHARFORMAT' | undefined;
}

interface Imported {
	readonly content: FieldContent;
	readonly formats: FormatImport;
	readonly data: Uint8Array | undefined;
	/** Bookmarks inside, from the beginning of the content. */
	readonly bookmarks: readonly { readonly name: string; readonly start: number; readonly end: number }[];
	/** Notes, comments, drawings and the like. */
	readonly companions: readonly Companion[];
}

/** Names that a bookmark can have here. */
const NAME = /^[\p{L}_][\p{L}\p{M}\p{N}_]{0,39}$/u;

/** What the field takes from the other document. */
export function rangeOf({ other, item }: ImportRequest): { start: number; end: number } {
	const { main } = other.ctx.extents;
	if (item === undefined || item === '') return { start: main.start, end: main.start + main.length };
	const b = other.bookmarks.find((x) => x.name.toLowerCase() === item.toLowerCase());
	if (!b || b.cpStart < main.start || b.cpEnd > main.start + main.length) return skip('missing-bookmark');
	return { start: b.cpStart, end: b.cpEnd };
}

/** Content of the other document in the terms of this one, for a field in the paragraph `at`. */
function convert(src: EditSource, request: ImportRequest, at: EditSource['paragraphs'][number]): Imported {
	const { other } = request, { start, end } = rangeOf(request);
	const from = new TextImport(src, other), story = src.ctx.storyOf(at.cpStart), main = story === 'main';
	const outer = outerDepth(other, start, end);
	// In a table Word gives an error. In other stories it keeps the character without a section.
	if (depth(at) && sectionsIn(other, start, end).count) return skip('section-in-table');
	const inside = (x: { readonly refCp: number }) => x.refCp >= start && x.refCp < end;
	const notes = [...other.structure.footnotes, ...other.structure.endnotes].filter(inside);
	if (notes.length && !main) return skip('note-outside-main-text');
	// Word leaves comments out of headers, notes and text boxes.
	const found = commentsIn(other, start, end), comments = main ? found.comments : [];
	const dropped = main ? found.dropped : new Set(other.structure.comments.filter(inside).map((c) => c.refCp));
	const gone = [...dropped].sort((a, b) => a - b), place = (cp: number) => cp - start - gone.filter((x) => x < cp).length;
	const shapes = other.objects.floatingShapes.filter((x) => x.cp >= start && x.cp < end).map((x) => x.cp);
	if (shapes.length && story !== 'main' && story !== 'headers') return skip('drawing-outside-main-text');
	const { paragraphs, tail, pictures } = from.read(start, end, { known: new Set([...[...notes, ...comments].map((x) => x.refCp), ...shapes]), dropped }, outer, depth(at));
	const companions = [
		importNotes(from, 'footnotes', start, end, place), importNotes(from, 'endnotes', start, end, place), importComments(from, comments, end, place),
		shapes.length ? importDrawings(from, 'main', start, end, place, story as 'main' | 'headers') : undefined,
		main ? importSections(from, start, end, place) : undefined,
		// The texts read so far name the objects.
		from.objects.companion(),
	].filter((x) => x !== undefined);
	const bookmarks = other.bookmarks.filter((b) => b.cpStart >= start && b.cpEnd <= end).map((b) => ({ name: b.name, start: place(b.cpStart), end: place(b.cpEnd) }));
	const { formats } = from;
	return { content: { paragraphs, tail, pictures, placed: true, opening: true, line: formats.plain(at.style) }, formats, data: from.data, bookmarks, companions };
}

/** Tables around the range. Tables that begin or end inside must be whole. */
function outerDepth(src: EditSource, start: number, end: number): number {
	if (start >= end) return 0;
	const { start: shift } = src.ctx.extents.main;
	let outer = 0;
	for (const t of src.structure.tables) {
		if (t.story !== 'main') continue;
		const from = t.start + shift, to = t.end + shift;
		if (from >= end || to <= start || (from >= start && to <= end)) continue;
		// Part of a table is text only when it stands in one cell.
		const cell = t.rows.flatMap((r) => r.cells).some((c) => c.start + shift <= start && c.markCp + shift >= end);
		if (!cell) return skip('part-of-a-table');
		outer = Math.max(outer, t.level);
	}
	return outer;
}

/** The text and look of the result, to tell whether the field shows it already; `plain` when text is all there is. */
export function importedContent(src: EditSource, f: DocField, request: ImportRequest): { content: FieldContent; plain: boolean } {
	const { content, companions } = dressed(src, f, request, convert(src, request, paragraphAt(src, f.cpBegin)));
	return { content, plain: !companions.length };
}

/** Put the text of the other document in place of the result. */
export function writeImported(src: EditSource, f: DocField, request: ImportRequest): EditOutcome {
	const plan = dressed(src, f, request, convert(src, request, paragraphAt(src, f.cpBegin)));
	const { content, formats, data, bookmarks, companions } = plan;
	// A bookmark from the beginning takes in the line before a table too.
	const start = contentStart(f, content), first = (f.cpSeparator ?? f.cpEnd) + 1;
	const items: Partial<Record<keyof ItemCounts, number>> = {};
	for (const c of companions) for (const [key, n] of Object.entries(c.items) as [keyof ItemCounts, number][]) items[key] = (items[key] ?? 0) + n;
	// Objects of the present result go with it.
	items.oleObjects = (items.oleObjects ?? 0) - src.objects.oleObjects.filter((x) => x.cp >= first && x.cp < f.cpEnd).length;
	const names = new Set(bookmarks.map((b) => b.name.toLowerCase()));
	const outcome = chain(src, [
		// Bookmarks of the text that goes away go with it, and those that come again move.
		(s) => removeBookmarks(s, (b) => b.start >= first && b.end <= f.cpEnd && (names.has(b.name.toLowerCase()) || (b.start > first && b.end < f.cpEnd))),
		(s) => formats.write(s) ?? { bytes: s.bytes, text: s.ctx.text, moves: [] },
		...(data ? [(s: EditSource): EditOutcome => ({ bytes: writeEdit(s, { data, hasPictures: true }), text: s.ctx.text, moves: [] })] : []),
		...companions.flatMap((c) => c.before?.(start) ?? []),
		(s) => writeContent(s, f, content, {
			references: new Map(companions.flatMap((c) => [...c.references?.(s, start) ?? []])),
			tables: (at, moved) => new Map(companions.flatMap((c) => [...c.tables?.(s, at, moved) ?? []])),
		}),
		...companions.flatMap((c) => c.after?.(start) ?? []),
		(s) => {
			// A bookmark that the document has elsewhere stays there.
			const added = bookmarks.filter((b) => NAME.test(b.name) && !s.bookmarks.some((x) => x.name.toLowerCase() === b.name.toLowerCase()));
			return added.length ? placeBookmarks(s, added.map((b) => ({ name: b.name, start: b.start ? start + b.start : first, end: start + b.end }))) : { bytes: s.bytes, text: s.ctx.text, moves: [] };
		},
	]);
	const pictures = (outcome.items?.pictures ?? 0) + (items.pictures ?? 0);
	return { ...outcome, items: { ...outcome.items, ...items, pictures } };
}

/** Apply the format switch of the field. */
function dressed(src: EditSource, f: DocField, { look }: ImportRequest, plan: Imported): Imported {
	const { content, formats } = plan;
	const parts = [...content.paragraphs, content.tail];
	if (look === undefined) return plan;
	if (parts.some((x) => /[\u0001\u0002\u0005\u0007\u0008\u000c\u0013]/u.test(x.text)) || content.paragraphs.some((x) => isTableText(x.grpprl))) return skip('unsupported-format');
	const p = paragraphAt(src, f.cpBegin);
	if (look === 'CHARFORMAT') {
		const block = readBlock(src, p.cpStart, p.cpEnd), letter = src.ctx.text.slice(f.cpBegin + 1).search(/\S/u) + f.cpBegin + 1 - p.cpStart;
		const code = inheritableChpx(sliceRuns(block.runs, letter, letter + 1)[0]!.grpprl);
		const set = (x: RichText, istd: number) => {
			const grpprl = formats.characterLook(p.style, code, istd);
			x.runs = x.text ? [{ length: x.text.length, grpprl }] : [];
		};
		for (const x of content.paragraphs) set(x, x.istd);
		set(content.tail, paragraphAt(src, f.cpEnd).style);
		return plan;
	}
	const start = f.cpSeparator === undefined ? f.cpEnd : f.cpSeparator + 1;
	if (start >= f.cpEnd) return plan;
	const old = src.paragraphs.filter((x) => x.cpEnd > start && x.cpStart <= f.cpEnd);
	if (old.some((x) => x.props.inTable) || /[\u0000-\u0008\u000c-\u001f]/u.test(src.ctx.text.slice(start, f.cpEnd).replaceAll('\r', ''))) return skip('unsupported-format');
	// Words and the characters between them keep the look of those in the same place before.
	const block = readBlock(src, old[0]!.cpStart, old.at(-1)!.cpEnd), first = old[0]!.cpStart;
	const looks = pieces(src.ctx.text.slice(start, f.cpEnd)).map(({ at }) => inheritableChpx(sliceRuns(block.runs, start - first + at, start - first + at + 1)[0]!.grpprl));
	let word = 0;
	parts.forEach((x, i) => {
		const runs: RichText = richText();
		let from = 0;
		for (const { at, length } of pieces(x.text)) {
			const own = looks[word++];
			if (own) append(runs, x.text.slice(at, at + length), own);
			else for (const r of sliceRuns(x.runs, at, at + length)) append(runs, x.text.slice(from, from += r.length), r.grpprl);
			from = at + length;
		}
		x.runs = runs.runs;
		const was = old[i];
		if (i === 0 || !was || i >= old.length - 1 || i >= content.paragraphs.length) return;
		const own = readBlock(src, was.cpStart, was.cpEnd).paragraphs[0]!;
		content.paragraphs[i] = { ...content.paragraphs[i]!, istd: own.istd, grpprl: own.grpprl };
	});
	return plan;
}

/** Words, with hyphens and apostrophes inside, and every other character by itself. */
const pieces = (text: string) => [...text.matchAll(/[\p{L}\p{M}\p{N}]+(?:['\u2019-][\p{L}\p{M}\p{N}]+)*|[^]/gu)].map((m) => ({ at: m.index, length: m[0].length }));
