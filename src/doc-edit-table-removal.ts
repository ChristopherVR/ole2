/**
 * Delete rows, columns and tables with what stands in them. Like in Word the
 * bookmarks inside go too; notes, comments and drawings go on request only.
 *
 * @module doc-edit-table-removal
 */
import { hasBookmarksIn, removeBookmarksIn } from './doc-edit-bookmarks.js';
import { refuse } from './doc-edit-error.js';
import { removeNote } from './doc-edit-notes.js';
import { storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { removeShape } from './doc-edit-shapes.js';
import type { EditSource } from './doc-edit-source.js';
import { TableEditor } from './doc-edit-tables.js';
import { chain, setContainerText } from './doc-edit-text.js';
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
	const bookmarks = !keepBookmarks && hasBookmarksIn(src, ranges);
	const anchors = options.removeAnchors ? anchorSteps(src, ranges) : [];
	if (!bookmarks && !anchors.length) return remove(src, table);
	const outcome = chain(src, [
		...(bookmarks ? [(s: EditSource) => removeBookmarksIn(s, ranges)] : []), ...anchors,
		(s) => remove(s, tablesOf(s, table.story)[index] ?? refuse('stale-table')),
	]);
	return anchors.length ? { ...outcome, withText: true } : outcome;
}

/** Set the text of a cell, header, note or text box that may hold tables. Like in Word all of it goes, its tables too. */
export function setTextOverTables(src: EditSource, start: number, mark: number, text: unknown): EditOutcome {
	const story = storyAt(src, start, mark), base = src.ctx.extents[story].start;
	const inside = (tables: readonly DocTable[]): DocTable[] => tables.flatMap((t) => (
		base + t.start >= start && base + t.end <= mark ? [t] : t.rows.flatMap((r) => r.cells.flatMap((c) => inside(c.nestedTables)))));
	const tables = inside(src.structure.tables.filter((t) => t.story === story));
	if (!tables.length || typeof text !== 'string') return setContainerText(src, start, mark, text);
	let end = mark;
	// From the end, so that the tables before stay where they are.
	return chain(src, [...tables.reverse().map((t): Step => (s) => {
		const live = tablesOf(s, story).find((x) => x.start === t.start && x.level === t.level) ?? refuse('stale-table');
		const outcome = removeFromTable(s, live, [[base + t.start, base + t.end]], {}, false, (now, x) => new TableEditor(now, x).remove());
		for (const m of outcome.moves) end += m.inserted - m.removed;
		return outcome;
	}), (s) => setContainerText(s, start, end, text)]);
}
