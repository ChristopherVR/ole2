/**
 * Replace a range that holds references and anchors, the way Word deletes a
 * selection: what the range anchors goes with it.
 *
 * @module doc-edit-anchors
 */
import { removeNote } from './doc-edit-notes.js';
import { replaceText, storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { removeShape } from './doc-edit-shapes.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { removeXmlTag } from './doc-edit-tags.js';
import { chain } from './doc-edit-text.js';
import { readTags } from './doc-tags.js';
import { unlistedFields } from './doc-unlisted-fields.js';

/** Word extends a selection that cuts a field to the whole field. */
function wholeFields(src: EditSource, from: number, to: number): [number, number] {
	const fields = [...src.fields, ...unlistedFields(src)];
	let [start, end] = [from, to];
	for (let again = true; again;) {
		again = false;
		for (const f of fields) {
			const inside = [f.cpBegin, f.cpSeparator ?? f.cpEnd, f.cpEnd].filter((cp) => cp >= start && cp < end).length;
			if (inside === 0 || inside === 3) continue;
			start = Math.min(start, f.cpBegin);
			end = Math.max(end, f.cpEnd + 1);
			again = true;
		}
	}
	return [start, end];
}

type Step = (s: EditSource) => EditOutcome;
/** Starts of the text that comments are about (PlcfAtnBkf). */
const COMMENT_STARTS = 42;

/** The range without the drawings anchored at either end of it; the whole range when it holds nothing else. */
function inner(src: EditSource, start: number, end: number): [number, number] {
	const comments = new Set(src.structure.comments.map((c) => c.refCp));
	const mark = (cp: number) => src.ctx.text[cp] === '\b' || comments.has(cp);
	let [from, to] = [start, end];
	while (from < to && mark(from)) from++;
	while (to > from && mark(to - 1)) to--;
	return from === to ? [start, end] : [from, to];
}

/**
 * What the deletion of `[start, end)` takes along. A comment goes only when all its text does. When Word's
 * user types over a selection, the drawings anchored at its ends stay (`edges`). When it is deleted on
 * request, only one right at the start does, unless a paragraph mark or nothing else goes.
 */
function anchored(src: EditSource, start: number, end: number, edges: boolean): Step[] {
	const within = (cp: number) => cp >= start && cp < end;
	const [from, to] = inner(src, start, end);
	const goes = (cp: number) => within(cp) && (edges ? cp >= from && cp < to
		: cp > start || from === start || /[\r\u0007\u000c]/u.test(src.ctx.text.slice(start, end)));
	return [
		...(['footnotes', 'endnotes'] as const).flatMap((kind) => src.structure[kind].filter((n) => within(n.refCp)).map((n): Step => (s) => removeNote(s, kind, n.index))),
		...src.structure.comments.filter((c) => c.parent === undefined && within(c.refCp) && (c.scope?.cpStart ?? c.refCp) >= start).map((c): Step => (s) => removeNote(s, 'comments', c.index)),
		...src.objects.floatingShapes.filter((x) => goes(x.cp)).map((x): Step => (s) => removeShape(s, x.cp, x.spid)),
		...readTags(src.ctx, 'xml').flatMap((t, i): Step[] => (t.cpStart >= start && t.cpEnd <= end ? [(s) => removeXmlTag(s, i)] : [])),
	];
}

/** Marks that stay although the text around them goes. */
function keptMarks(src: EditSource, start: number, end: number): number[] {
	const comments = new Set(src.structure.comments.map((c) => c.refCp));
	const tags = new Set(readTags(src.ctx, 'xml').flatMap((t) => [t.cpStart, t.cpEnd - 1]));
	const out: number[] = [];
	for (let cp = start; cp < end; cp++) {
		const code = src.ctx.text.charCodeAt(cp);
		if (code === 8 || comments.has(cp) || tags.has(cp) || (code === 5 && src.ctx.storyOf(cp) === 'comments')) out.push(cp);
	}
	return out;
}

/** A comment on text that starts in the replaced range starts after the new text. */
function startCommentsAt(src: EditSource, from: number, to: number): EditOutcome {
	const same = { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const { fc, lcb } = src.ctx.pair(COMMENT_STARTS), count = src.ctx.plc(COMMENT_STARTS, 4)?.count ?? 0;
	const table = src.ctx.table.slice(fc, fc + lcb), v = new DataView(table.buffer);
	let changed = false;
	for (let i = 0; i < count; i++) {
		const at = v.getInt32(i * 4, true);
		if (at < from || at >= to) continue;
		v.setInt32(i * 4, to, true);
		changed = true;
	}
	return changed ? { ...same, bytes: writeEdit(src, { tables: new Map([[COMMENT_STARTS, table]]) }) } : same;
}

/**
 * The end of the range behind the comment marks right after it. Word's user cannot tell the marks from the
 * text before them, so a comment on text that goes is treated as if its mark had been selected too.
 */
function behindMarks(src: EditSource, start: number, end: number): number {
	const starts = new Map(src.structure.comments.map((c) => [c.refCp, c.scope && c.scope.cpEnd > c.scope.cpStart ? c.scope.cpStart : Infinity]));
	let to = end;
	while (end > start && (starts.get(to) ?? Infinity) < end) to++;
	return to;
}

/** Whether Word keeps all that `[from, to)` anchors: drawings at its ends, or a comment on text before it. */
export function keepsAnchors(src: EditSource, from: number, to: number): boolean {
	const kept = keptMarks(src, from, to);
	if (!kept.length || kept.length === to - from || wholeFields(src, from, to).join() !== `${from},${to}` || anchored(src, from, to, true).length) return false;
	const comments = new Set(src.structure.comments.map((c) => c.refCp));
	return kept.every((cp) => src.ctx.text[cp] === '\b' || comments.has(cp));
}

/** Replace `[from, to)` with text and remove the notes, comments, drawings, fields and XML tags in it; with `edges` the drawings at its ends stay. */
export function replaceWithAnchors(src: EditSource, from: number, to: number, value: unknown, edges = false): EditOutcome {
	storyAt(src, from, to);
	const [start, first] = wholeFields(src, from, to);
	let end = edges ? first : behindMarks(src, start, first);
	const steps: Step[] = [];
	const total = anchored(src, start, end, edges).length;
	for (let i = 0; i < total; i++) {
		// Each step looks again, for every removal moves the rest.
		steps.push((s) => {
			const outcome = anchored(s, start, end, edges)[0]!(s);
			for (const m of outcome.moves) if (m.at >= start && m.at < end) end += m.inserted - m.removed;
			return outcome;
		});
	}
	steps.push((s) => {
		const kept = keptMarks(s, start, end);
		const cuts = [start - 1, ...kept].map((cp, i) => ({ from: cp + 1, to: kept[i] ?? end }));
		// The new text follows the marks that stay, except drawings at the end.
		let tail = end;
		while (tail > start && s.ctx.text[tail - 1] === '\b') tail--;
		const last = kept.filter((cp) => cp < tail).length;
		const edits = cuts.flatMap((c, i): Step[] => (c.from < c.to || (i === last && value !== '') ? [(x) => replaceText(x, c.from, c.to, i === last ? value : '')] : [])).reverse();
		return chain(s, kept.length || !edges ? [...edits, (x) => startCommentsAt(x, start, end + x.ctx.text.length - s.ctx.text.length)] : edits);
	});
	return chain(src, steps);
}
