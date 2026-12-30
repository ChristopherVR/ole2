/**
 * Empty a field result that holds notes, comments, drawings or section breaks,
 * as Word does before it puts another result there.
 *
 * @module doc-import-clear
 */
import { refuse } from './doc-edit-error.js';
import { heldInResult } from './doc-edit-field-content.js';
import { removeNote } from './doc-edit-notes.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { clearHeaders, deleteSectionBreak, headerStarts, SEPARATORS, SLOTS } from './doc-edit-sections.js';
import { removeShape } from './doc-edit-shapes.js';
import { openEditSource } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { sectionsIn } from './doc-import-sections.js';

type Step = (s: EditSource) => EditOutcome;

/** How to remove one thing that `[start, end)` anchors; undefined when it anchors nothing that can go. */
function next(s: EditSource, start: number, end: number): Step | undefined {
	const within = (cp: number) => cp >= start && cp < end;
	for (const kind of ['footnotes', 'endnotes'] as const) {
		const note = s.structure[kind].find((n) => within(n.refCp));
		if (note) return (x) => removeNote(x, kind, note.index);
	}
	// A comment on text before the result stays, and so does the result.
	const comment = s.structure.comments.find((c) => c.parent === undefined && within(c.refCp) && (c.scope?.cpStart ?? c.refCp) >= start);
	if (comment) return (x) => removeNote(x, 'comments', comment.index);
	const shape = s.objects.floatingShapes.find((x) => within(x.cp));
	if (shape) return (x) => removeShape(x, shape.cp, shape.spid);
	const { first, count } = sectionsIn(s, start, end);
	if (!count) return undefined;
	// The section after it takes over the headers and footers, unless it has any of its own; then those here go.
	const starts = headerStarts(s), base = s.ctx.extents.headers.start, slot = SEPARATORS + SLOTS * first;
	if (!starts || starts[slot + SLOTS] === starts[slot + 2 * SLOTS]) return (x) => deleteSectionBreak(x, first);
	const drawn = s.objects.floatingShapes.find((x) => x.cp >= base + starts[slot]! && x.cp < base + starts[slot + SLOTS]!);
	if (drawn) return (x) => removeShape(x, drawn.cp, drawn.spid);
	return (x) => chain(x, [(y) => clearHeaders(y, first), (y) => deleteSectionBreak(y, first)]);
}

/** Remove what the result `[start, end)` anchors; the text around it stays for the writer of the new one. */
export function clearResult(src: EditSource, start: number, end: number): EditOutcome {
	const none = (s: EditSource): EditOutcome => ({ bytes: s.bytes, text: s.ctx.text, moves: [] });
	let outcome = none(src), current = src, to = end;
	for (let step = next(src, start, to); step; step = next(current, start, to)) {
		const own = step, done = outcome, from = done.moves.length;
		outcome = chain(src, [() => done, () => own(current)]);
		for (const m of outcome.moves.slice(from)) if (m.at >= start && m.at < to) to += m.inserted - m.removed;
		current = openEditSource(outcome.bytes, outcome.base ?? src.base);
	}
	if (heldInResult(current, start, to)) return refuse('result-holds-references');
	// Notes and headers take their pictures and objects with them.
	const pictures = current.objects.inlinePictures.length - src.objects.inlinePictures.length, oleObjects = current.objects.oleObjects.length - src.objects.oleObjects.length;
	return { ...outcome, items: { ...outcome.items, pictures, oleObjects } };
}
