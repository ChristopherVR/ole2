/**
 * Footnotes, endnotes and comments that come along with text of another
 * document. As in Word, a comment comes only when the text it is about begins
 * in the range; of another one not even the mark comes.
 *
 * @module doc-import-notes
 */
import type { ReferenceMark, TableUpdates } from './doc-edit-cp.js';
import { EXTRA, EXTRA_SIZE, insertStoryItems, LAYOUT, ownerEntry, OWNERS, readExtra, readOwners, readPlc, readTags, relinkParents, writeTags } from './doc-edit-notes.js';
import type { NoteKind, StoryItem } from './doc-edit-notes.js';
import type { EditOutcome, ItemCounts } from './doc-edit-ops.js';
import { concatBytes } from './doc-edit-prl.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { TextImport } from './doc-import-text.js';
import type { DocComment } from './doc-notes.js';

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

const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const u16 = (v: number) => Uint8Array.of(v & 255, v >>> 8);
const NONE: ReadonlySet<number> = new Set();

/** Comments that come along with `[start, end)`, and the marks of those that do not. */
export function commentsIn(other: EditSource, start: number, end: number): { comments: DocComment[]; dropped: Set<number> } {
	const inside = other.structure.comments.filter((c) => c.refCp >= start && c.refCp < end);
	const comments = inside.filter((c) => (c.scope?.cpStart ?? c.refCp) >= start);
	return { comments, dropped: new Set(inside.filter((c) => !comments.includes(c)).map((c) => c.refCp)) };
}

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

/** Comments with their authors, dates, answers and the text they are about. */
export function importComments(from: TextImport, comments: readonly DocComment[], end: number, place: Place): Companion | undefined {
	if (!comments.length) return undefined;
	const { other } = from, layout = LAYOUT.comments;
	const known = entries(other, 'comments'), texts = comments.map((c) => textOf(from, c.range.cpStart, c.range.cpEnd));
	const theirs = readExtra(other, other.structure.comments.length);
	const extra = theirs && comments.map((c, i) => {
		const entry = theirs[c.index]!.slice(), parent = c.parent === undefined ? -1 : comments.findIndex((x) => x.index === c.parent);
		if (parent < 0) entry.fill(0, 6, 14);
		else view(entry).setInt32(10, parent - i, true);
		return entry;
	});
	const added: string[] = [], tags = new Map<DocComment, number>();
	return {
		items: { comments: comments.length, pictures: texts.reduce((n, x) => n + x.pictures, 0) },
		before: (at) => [(s) => insertStoryItems(s, 'comments', indexAt(s, 'comments', at), texts)],
		references(s) {
			const { names } = readOwners(s), old = names.length;
			let tag = readTags(s).items.reduce((n, x) => Math.max(n, x.tag), 0);
			const data = comments.map((c) => {
				const entry = known.get(c.refCp)!.slice(), name = c.author ?? '';
				if (!names.includes(name)) names.push(name);
				entry.set(u16(names.indexOf(name)), 20);
				if (c.scope) tags.set(c, ++tag);
				view(entry).setInt32(26, c.scope ? tag : -1, true);
				return { offset: place(c.refCp), data: entry };
			});
			added.splice(0, added.length, ...names.slice(old));
			return new Map([[layout.refs, data]]);
		},
		after: (at) => [(s) => {
			const tables: TableUpdates = new Map(), index = indexAt(s, 'comments', at), count = s.structure.comments.length - comments.length;
			if (added.length) tables.set(OWNERS, concatBytes([readOwners(s).bytes, ...added.map(ownerEntry)]));
			// Files from before Word 2002 have no dates and answers.
			const own = readExtra(s, count) ?? (extra ? Array.from({ length: count }, () => new Uint8Array(EXTRA_SIZE)) : undefined);
			if (own && (extra || count)) {
				const linked = relinkParents(own, index, comments.length);
				tables.set(EXTRA, concatBytes([...linked.slice(0, index), ...(extra ?? comments.map(() => new Uint8Array(EXTRA_SIZE))), ...linked.slice(index)]));
			}
			const { items, end: last } = readTags(s);
			const scopes = comments.flatMap((c) => (c.scope ? [{ start: at + place(c.scope.cpStart), limit: at + place(Math.min(c.scope.cpEnd, end)), tag: tags.get(c)! }] : []));
			if (scopes.length) for (const [k, v] of writeTags([...items, ...scopes], items.length ? last : s.ctx.extents.main.length + 2)) tables.set(k, v);
			return tables.size ? { bytes: writeEdit(s, { tables }), text: s.ctx.text, moves: [] } : { bytes: s.bytes, text: s.ctx.text, moves: [] };
		}],
	};
}
