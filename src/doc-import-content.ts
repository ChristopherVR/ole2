/**
 * Text of another document as a field result: paragraphs, tables, pictures,
 * lists, fields, notes, comments, drawings, objects and sections, with the
 * formatting they had. INCLUDETEXT uses it for a document that the caller supplies.
 *
 * @module doc-import-content
 */
import { placeBookmarks, removeBookmarks } from './doc-edit-bookmarks.js';
import { contentStart, writeContent } from './doc-edit-field-content.js';
import type { FieldContent } from './doc-edit-field-content.js';
import { depth } from './doc-edit-ops.js';
import type { EditOutcome, ItemCounts } from './doc-edit-ops.js';
import { paragraphAt, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { skip } from './doc-field-format.js';
import type { FormatImport } from './doc-import-formats.js';
import { dress } from './doc-import-look.js';
import type { FormatSwitch, OldParagraph } from './doc-import-look.js';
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
	readonly look: FormatSwitch | undefined;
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

/** Content of the other document in the terms of this one, for the field `f`. */
function convert(src: EditSource, request: ImportRequest, f: DocField): Imported {
	const at = paragraphAt(src, f.cpBegin);
	const { other } = request, range = rangeOf(request), { start } = range;
	const from = new TextImport(src, other), story = src.ctx.storyOf(at.cpStart), main = story === 'main';
	const end = main ? withComments(other, start, range.end) : range.end;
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
	return { content: { paragraphs, tail, pictures, placed: true, opening: true, line: formats.plain(paragraphAt(src, f.cpEnd).style) }, formats, data: from.data, bookmarks, companions };
}

/** The mark of a comment stands after its text. When that ends with the range, Word takes the comment as well. */
function withComments(other: EditSource, start: number, end: number): number {
	let to = end;
	// The text of an answer goes on to the mark before its own.
	for (let cp = end; other.ctx.text[cp] === '\u0005'; cp++) if (other.structure.comments.some((c) => c.refCp === cp && c.scope && c.scope.cpStart >= start && c.scope.cpEnd <= to)) to = cp + 1;
	return to;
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
	const { content, formats, companions } = convert(src, request, f);
	dress(src, f, request.look, content, formats);
	return { content, plain: !companions.length };
}

/** Put the text of the other document in place of the result. `before` is the result that was there, when parts of it have gone. */
export function writeImported(src: EditSource, f: DocField, request: ImportRequest, before?: readonly OldParagraph[]): EditOutcome {
	const { content, formats, data, bookmarks, companions } = convert(src, request, f);
	dress(src, f, request.look, content, formats, before);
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
