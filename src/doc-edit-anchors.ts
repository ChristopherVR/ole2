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

/**
 * What the deletion of `[start, end)` takes along. A comment goes only when all its text does. A drawing
 * anchored right at the start stays there, unless a paragraph mark goes too.
 */
function anchored(src: EditSource, start: number, end: number): Step[] {
	const within = (cp: number) => cp >= start && cp < end;
	const crosses = /[\r\u0007\u000c]/u.test(src.ctx.text.slice(start, end));
	return [
		...(['footnotes', 'endnotes'] as const).flatMap((kind) => src.structure[kind].filter((n) => within(n.refCp)).map((n): Step => (s) => removeNote(s, kind, n.index))),
		...src.structure.comments.filter((c) => c.parent === undefined && within(c.refCp) && (c.scope?.cpStart ?? c.refCp) >= start).map((c): Step => (s) => removeNote(s, 'comments', c.index)),
		...src.objects.floatingShapes.filter((x) => within(x.cp) && (x.cp > start || crosses)).map((x): Step => (s) => removeShape(s, x.cp, x.spid)),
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

/** Replace `[from, to)` with text and remove the notes, comments, drawings, fields and XML tags in it. */
export function replaceWithAnchors(src: EditSource, from: number, to: number, value: unknown): EditOutcome {
	storyAt(src, from, to);
	const [start, first] = wholeFields(src, from, to);
	let end = first;
	const steps: Step[] = [];
	const total = anchored(src, start, end).length;
	for (let i = 0; i < total; i++) {
		// Each step looks again, for every removal moves the rest.
		steps.push((s) => {
			const outcome = anchored(s, start, end)[0]!(s);
			for (const m of outcome.moves) if (m.at >= start && m.at < end) end += m.inserted - m.removed;
			return outcome;
		});
	}
	steps.push((s) => {
		const kept = keptMarks(s, start, end);
		const cuts = [start - 1, ...kept].map((cp, i) => ({ from: cp + 1, to: kept[i] ?? end }));
		return chain(s, cuts.flatMap((c, i): Step[] => (c.from < c.to || (i === 0 && value !== '') ? [(x) => replaceText(x, c.from, c.to, i === 0 ? value : '')] : [])).reverse());
	});
	return chain(src, steps);
}
