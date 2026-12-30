/**
 * Footnotes and endnotes that come along with text of another document.
 *
 * @module doc-import-notes
 */
import type { ReferenceMark, TableUpdates } from './doc-edit-cp.js';
import { insertStoryItems, LAYOUT, readPlc } from './doc-edit-notes.js';
import type { NoteKind, StoryItem } from './doc-edit-notes.js';
import type { EditOutcome, ItemCounts } from './doc-edit-ops.js';
import type { EditSource } from './doc-edit-source.js';
import type { TextImport } from './doc-import-text.js';

export type Step = (s: EditSource) => EditOutcome;

/** What comes along with a text besides its characters. */
export interface Companion {
	readonly items: ItemCounts;
	/** Steps before the text is put in at `at`. */
	before?(at: number): readonly Step[];
	/** Entries for the marks in the text, from its beginning; asked for when the text is put in at `at`. */
	references?(s: EditSource, at: number): ReadonlyMap<number, readonly ReferenceMark[]>;
	/** Further tables, for text that begins at `at` and moves what follows by `moved`. */
	tables?(s: EditSource, at: number, moved: number): TableUpdates;
	/** Steps once the text begins at `at`. */
	after?(at: number): readonly Step[];
}

/** Where a character of the other document stands in the text that comes along. */
export type Place = (cp: number) => number;

const NONE: ReadonlySet<number> = new Set();

const textOf = (from: TextImport, start: number, end: number): StoryItem & { readonly pictures: number } =>
	from.story(start, end, { known: new Set([...from.other.ctx.text.slice(start, end)].flatMap((c, i) => (c === '\u0002' || (c === '\u0005' && i === 0) ? [start + i] : []))), dropped: NONE });

/** Entries of a reference table by their place in the main text. */
function entries(src: EditSource, kind: NoteKind): Map<number, Uint8Array> {
	const refs = readPlc(src, LAYOUT[kind].refs, LAYOUT[kind].size);
	return new Map(refs.data.map((d, i) => [refs.cps[i]!, d]));
}
const indexAt = (s: EditSource, kind: NoteKind, at: number) => readPlc(s, LAYOUT[kind].refs, LAYOUT[kind].size).cps.slice(0, -1).filter((cp) => cp < at).length;

/** Footnotes or endnotes with a mark in `[start, end)`. */
export function importNotes(from: TextImport, kind: 'footnotes' | 'endnotes', start: number, end: number, place: Place): Companion | undefined {
	const notes = from.other.structure[kind].filter((n) => n.refCp >= start && n.refCp < end);
	if (!notes.length) return undefined;
	const known = entries(from.other, kind), texts = notes.map((n) => textOf(from, n.range.cpStart, n.range.cpEnd));
	return {
		items: { [kind]: notes.length, pictures: texts.reduce((n, x) => n + x.pictures, 0) },
		before: (at) => [(s) => insertStoryItems(s, kind, indexAt(s, kind, at), texts)],
		references: () => new Map([[LAYOUT[kind].refs, notes.map((n) => ({ offset: place(n.refCp), data: known.get(n.refCp)! }))]]),
	};
}
