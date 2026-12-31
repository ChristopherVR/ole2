/**
 * Delete rows, columns and tables with what stands in them. Like in Word the
 * bookmarks inside go too; notes, comments and drawings go on request only.
 *
 * @module doc-edit-table-removal
 */
import { removeBookmarks } from './doc-edit-bookmarks.js';
import { refuse } from './doc-edit-error.js';
import { removeNote } from './doc-edit-notes.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { removeShape } from './doc-edit-shapes.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import type { DocTable } from './doc-tables.js';

export interface DocTableRemovalOptions {
	/** Also delete the footnotes, endnotes, comments and drawings anchored there; without it they refuse the edit. */
	readonly removeAnchors?: boolean | undefined;
}

type Step = (src: EditSource) => EditOutcome;
/** Absolute positions of text that goes. */
type Range = readonly [from: number, to: number];

/** Steps that remove notes, comments and drawings anchored in these ranges, from the end. */
export function anchorSteps(src: EditSource, ranges: readonly Range[]): Step[] {
	return [
		...(['footnotes', 'endnotes', 'comments'] as const).flatMap((kind) => src.structure[kind].map((n, i) => ({ at: n.refCp, run: ((s) => removeNote(s, kind, i)) as Step }))),
		...src.objects.floatingShapes.map((x) => ({ at: x.cp, run: ((s) => removeShape(s, x.cp, x.spid)) as Step })),
	].filter(({ at }) => ranges.some(([from, to]) => at >= from && at < to)).sort((a, b) => b.at - a.at).map(({ run }) => run);
}

function tablesOf(src: EditSource, story: DocTable['story']): DocTable[] {
	const all = (tables: readonly DocTable[]): DocTable[] => tables.flatMap((t) => [t, ...t.rows.flatMap((r) => r.cells.flatMap((c) => all(c.nestedTables)))]);
	return all(src.structure.tables.filter((t) => t.story === story));
}

/**
 * Delete `ranges` of a table with `remove`, which gets the table as it is after
 * the steps before. While changes are recorded (`keepBookmarks`) the text stays, and so do its bookmarks.
 */
export function removeFromTable(
	src: EditSource, table: DocTable, ranges: readonly Range[], options: DocTableRemovalOptions, keepBookmarks: boolean,
	remove: (s: EditSource, t: DocTable) => EditOutcome,
): EditOutcome {
	const index = tablesOf(src, table.story).findIndex((t) => t.start === table.start && t.level === table.level);
	const inside = (b: { readonly start: number; readonly end: number }) => ranges.some(([from, to]) => b.start >= from && b.start < to && b.end <= to && b.end > from);
	const bookmarks = !keepBookmarks && src.bookmarks.some((b) => inside({ start: b.cpStart, end: b.cpEnd }));
	const anchors = options.removeAnchors ? anchorSteps(src, ranges) : [];
	if (!bookmarks && !anchors.length) return remove(src, table);
	const outcome = chain(src, [
		...(bookmarks ? [(s: EditSource) => removeBookmarks(s, inside)] : []), ...anchors,
		(s) => remove(s, tablesOf(s, table.story)[index] ?? refuse('stale-table')),
	]);
	return anchors.length ? { ...outcome, withText: true } : outcome;
}
