/**
 * Work out the smallest text change that turns a paragraph or container into
 * a given text, so formatting, bookmarks and placeholders outside the
 * difference are untouched.
 *
 * @module doc-edit-text
 */
import { refuse } from './doc-edit-error.js';
import { hasBookmarksIn, removeBookmarksIn } from './doc-edit-bookmarks.js';
import { deleteParagraph, insertParagraphAfter, replaceText, tableRole } from './doc-edit-ops.js';
import type { CharacterMove, EditOutcome } from './doc-edit-ops.js';
import { openEditSource, paragraphAt } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { DocFormatParagraph } from './doc-formatting.js';

/** Characters that stand for something other than themselves: marks, fields, pictures, notes, drawings. */
const PLACEHOLDER = /[\u0000-\u0008\u000c\u000e-\u001d]/gu;

interface Segment {
	start: number;
	end: number;
	text: string;
}

function trim(old: string, base: number, text: string): Segment | undefined {
	let head = 0;
	while (head < old.length && head < text.length && old[head] === text[head]) head++;
	let tail = 0;
	while (tail < old.length - head && tail < text.length - head && old[old.length - 1 - tail] === text[text.length - 1 - tail]) tail++;
	// Never cut a surrogate pair in half.
	if (head && /[\ud800-\udbff]/u.test(text[head - 1]!)) head--;
	if (tail && /[\udc00-\udfff]/u.test(text[text.length - tail]!)) tail--;
	if (head === old.length && head === text.length) return undefined;
	return { start: base + head, end: base + old.length - tail, text: text.slice(head, text.length - tail) };
}

/** Changes that turn `old` (at `base`) into `text`; placeholders must be kept in order or dropped altogether. */
function segments(old: string, base: number, text: string): Segment[] {
	const marks = old.match(PLACEHOLDER) ?? [];
	let next = text;
	let kept = next.match(PLACEHOLDER) ?? [];
	const lead = /^[\u0002\u0005]+ ?/u.exec(old)?.[0];
	if (lead && !kept.length && marks.length === lead.trimEnd().length) {
		// A note or comment begins with its own mark; text without it means "the text after the mark".
		next = lead + text;
		kept = marks;
	}
	if (!kept.length || !marks.length) {
		if (kept.length) return refuse('protected-content');
		const s = trim(old, base, next);
		if (!s) return [];
		// The difference may cut through a field; replacing everything keeps field marks balanced.
		return [/[\u0013-\u0015]/u.test(old) ? { start: base, end: base + old.length, text: next } : s];
	}
	if (kept.join('') !== marks.join('')) return refuse('protected-content');
	const before = old.split(PLACEHOLDER);
	const after = next.split(PLACEHOLDER);
	const out: Segment[] = [];
	let at = base;
	before.forEach((part, i) => {
		const s = trim(part, at, after[i]!);
		if (s) out.push(s);
		at += part.length + 1;
	});
	return out;
}

/** Combine edits that each work on the result of the one before. */
export function chain(src: EditSource, steps: ReadonlyArray<(s: EditSource) => EditOutcome>): EditOutcome {
	let current = src;
	let result: EditOutcome = { bytes: src.bytes, text: src.ctx.text, moves: [] };
	steps.forEach((step, i) => {
		if (i > 0) current = openEditSource(result.bytes, result.base ?? src.base);
		const next = step(current);
		const items = { ...result.items };
		for (const [key, n] of Object.entries(next.items ?? {}) as [keyof typeof items, number][]) items[key] = (items[key] ?? 0) + n;
		const base = next.base ?? result.base;
		result = { ...next, ...(base ? { base } : {}), moves: [...result.moves, ...next.moves] as CharacterMove[], items };
	});
	return result;
}

/** Delete a paragraph and, unless the deletion is only recorded, the bookmarks in it. */
export function removeParagraph(src: EditSource, p: DocFormatParagraph, keepBookmarks: boolean): EditOutcome {
	const range = [[p.cpStart, tableRole(p) === 'none' ? p.cpEnd : p.cpEnd - 1]] as const;
	if (keepBookmarks || !hasBookmarksIn(src, range)) return deleteParagraph(src, p);
	return chain(src, [(s) => removeBookmarksIn(s, range), (s) => deleteParagraph(s, paragraphAt(s, p.cpStart))]);
}

/** Give the text `[start, end)` the new value `text`. */
export function setText(src: EditSource, start: number, end: number, text: unknown): EditOutcome {
	if (typeof text !== 'string') return refuse('invalid-text');
	const value = text.replaceAll(/\r\n?|\n/gu, '\r');
	const old = src.ctx.text.slice(start, end);
	const changes = segments(old, start, value).reverse();
	return chain(src, changes.map((c) => (s: EditSource) => replaceText(s, c.start, c.end, c.text)));
}

/** Replace the paragraphs of a container `[start, mark]` line by line, so each keeps its own formatting. */
export function setContainerText(src: EditSource, start: number, mark: number, text: unknown): EditOutcome {
	if (typeof text !== 'string') return refuse('invalid-text');
	const old = src.ctx.text.slice(start, mark);
	const lines = text.replaceAll(/\r\n?|\n/gu, '\r').split('\r');
	const before = old.split('\r');
	if (/[\u0007\u000c]/u.test(old) || text.match(PLACEHOLDER)) return setText(src, start, mark, text);
	const steps: Array<(s: EditSource) => EditOutcome> = [];
	const starts = before.map((_, i) => start + before.slice(0, i).reduce((n, l) => n + l.length + 1, 0));
	const shared = Math.min(lines.length, before.length);
	// Work backwards: earlier positions stay valid.
	if (lines.length > before.length) {
		steps.push((s) => insertParagraphAfter(s, paragraphAt(s, starts.at(-1)!), lines.slice(before.length).join('\r'), {}));
	}
	for (let i = before.length - 1; i >= shared; i--) steps.push((s) => deleteParagraph(s, paragraphAt(s, starts[i]!)));
	for (let i = shared - 1; i >= 0; i--) {
		if (lines[i] !== before[i]) steps.push((s) => setText(s, starts[i]!, starts[i]! + before[i]!.length, lines[i]!));
	}
	if (steps.length > 256) return setText(src, start, mark, text);
	return chain(src, steps);
}

