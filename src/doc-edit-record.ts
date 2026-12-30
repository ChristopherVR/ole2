/**
 * Record an edit as tracked changes. The edit is built as usual; what it
 * changed is then written again the way Word tracks it: new text is marked as
 * inserted, removed text stays and is marked as deleted, and formatting keeps
 * its former properties before a wall ([MS-DOC] 2.6.1, 2.6.2).
 *
 * @module doc-edit-record
 */
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import { colorRef } from './doc-edit-format.js';
import { shortDate } from './doc-edit-notes.js';
import { replaceText, sliceRuns, tableRole } from './doc-edit-ops.js';
import type { CharacterMove, EditOutcome } from './doc-edit-ops.js';
import { concatBytes, joinPrls, prl, prl16, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import {
	AUTHORS, DELETE_MARKS, INSERT_MARKS, KEPT_CHARACTER, KEPT_PARAGRAPH, WALLS, addAuthor, isMarked, removeMarked, rewriteFormatting, splitWall, withoutMarks,
} from './doc-edit-revisions.js';
import { columnSteps, layoutSteps } from './doc-edit-record-layout.js';
import { openEditSource, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditParagraph, EditRun, EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import type { DocRawSprm } from './doc-sprm.js';
import { STORY_ORDER } from './doc-story.js';
import type { DocStoryId } from './doc-story.js';
import type { DocTable } from './doc-tables.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';

export interface DocChangeAuthor {
	readonly author: string;
	/** Local time as `YYYY-MM-DDThh:mm`; the current time when left out. */
	readonly date?: string;
}

/** Check an author before the first edit uses it. */
export function changeAuthor(value: DocChangeAuthor): DocChangeAuthor {
	const { author, date } = value ?? {};
	try {
		if (typeof author !== 'string' || !author || author.length > 255 || /[\u0000-\u001f]/u.test(author)) refuse('invalid-author');
		if (date !== undefined) shortDate(date);
	} catch (error) {
		throw new UnsupportedOle2EditError((error as DocEditRefusal).reason);
	}
	return Object.freeze({ author, ...(date === undefined ? {} : { date }) });
}

/** `[from, to)` of the old text became `[newFrom, newTo)`. */
interface Hunk {
	from: number;
	to: number;
	newFrom: number;
	newTo: number;
}

/** Combine moves, each counted in the text the one before left, to changes against the first text. */
function hunksOf(moves: readonly CharacterMove[]): Hunk[] {
	let hunks: Hunk[] = [];
	for (const m of moves) {
		const end = m.at + m.removed, delta = m.inserted - m.removed;
		const before = hunks.filter((h) => h.newTo < m.at), after = hunks.filter((h) => h.newFrom > end);
		const touching = hunks.slice(before.length, hunks.length - after.length);
		const shift = before.reduce((n, h) => n + h.newTo - h.newFrom - (h.to - h.from), 0);
		const first = touching[0], last = touching.at(-1);
		const newFrom = Math.min(first?.newFrom ?? m.at, m.at), newTo = Math.max(last?.newTo ?? end, end);
		hunks = [...before, {
			newFrom, newTo: newTo + delta,
			from: first ? first.from - (first.newFrom - newFrom) : m.at - shift,
			to: last ? last.to + (newTo - last.newTo) : end - shift,
		}, ...after.map((h) => ({ ...h, newFrom: h.newFrom + delta, newTo: h.newTo + delta }))];
	}
	return hunks;
}

/** Leave out what is the same at both ends of a replacement. */
function trim(h: Hunk, old: string, next: string): Hunk {
	let { from, to, newFrom, newTo } = h;
	while (from < to && newFrom < newTo && old[from] === next[newFrom]) { from++; newFrom++; }
	while (from < to && newFrom < newTo && old[to - 1] === next[newTo - 1]) { to--; newTo--; }
	return { from, to, newFrom, newTo };
}

const rows = (src: EditSource, tables: readonly DocTable[] = src.structure.tables): { from: number; to: number; marks: number[] }[] => tables.flatMap((t) => {
	const base = src.ctx.extents[t.story].start;
	return t.rows.flatMap((r) => [
		{ from: base + r.start, to: base + r.end, marks: [...r.cells.map((c) => base + c.markCp), base + r.end - 1] },
		...r.cells.flatMap((c) => rows(src, c.nestedTables)),
	]);
});

/** Join insertions that hold only the start or the end of a field with what lies between. */
function wholeFields(hunks: readonly Hunk[], text: (h: Hunk) => string): Hunk[] {
	const out: Hunk[] = [];
	let open = 0;
	for (const h of hunks) {
		const last = open > 0 ? out.pop()! : undefined;
		out.push(last ? { ...last, to: h.to, newTo: h.newTo } : h);
		for (const ch of text(h)) open += ch === '\u0013' ? 1 : ch === '\u0015' ? -1 : 0;
	}
	return out;
}

/** End of the inserted text without the marks that close a note or a story, which are never tracked. */
function textEnd(src: EditSource, h: Hunk): number {
	const main = src.ctx.extents.main.length;
	let end = h.newTo;
	while (end > h.newFrom && end > main && (src.marks.has(end - 1) || src.guards.has(end - 1) || src.paragraphs.at(-1)!.cpEnd < end)) end--;
	return end;
}

/** Whether `[from, to)` takes in cell marks of a row it does not cover: a column or a merged cell changed. */
const splitsRow = (all: ReturnType<typeof rows>, from: number, to: number) => from < to && all.some((r) =>
	r.from < to && r.to > from && !(from <= r.from && to >= r.to) && r.marks.some((cp) => cp >= from && cp < to));

const SPECIAL = /[\u0001-\u0008\u000c\u0013-\u0015]/u;
/** Items whose removal on their own is not tracked. */
const UNTRACKED = ['comments'] as const;
/** Stories of items: the text of one that goes stays until its removal is accepted. */
const ITEM_STORIES = [['footnotes', 'footnotes'], ['endnotes', 'endnotes'], ['comments', 'comments'], ['textboxes', 'textboxes'], ['textboxes', 'headerTextboxes']] as const;

const auto = colorRef('auto');
const NO_BORDER = [8, ...auto, 0, 0, 0, 0];
const flagsOff = (codes: readonly number[]) => codes.map((op) => [op, [0]] as const);
const wordsOff = (codes: readonly number[]) => codes.map((op) => [op, [0, 0]] as const);
/** Operands that say "nothing special", for properties a change takes away and no style sets. */
const DEFAULTS: ReadonlyMap<number, readonly number[]> = new Map<number, readonly number[]>([
	...flagsOff([0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083a, 0x083b, 0x083c, 0x2a53, 0x0854, 0x0858, 0x2a3e, 0x2a48, 0x2a42, 0x2a0c]),
	...wordsOff([0x8840, 0x4845, 0x484b]),
	[0x4a43, [20, 0]], [0x4852, [100, 0]], [0x4a30, [10, 0]], [0x6877, auto], [0x6870, auto],
	...flagsOff([0x2405, 0x2406, 0x2407, 0x240c, 0x242a, 0x2431, 0x2441, 0x246d, 0x2403, 0x2461, 0x245b, 0x245c, 0x260a]),
	...wordsOff([0x845e, 0x840f, 0x465f, 0x4610, 0x4456, 0x845d, 0x840e, 0x4455, 0x8460, 0x8411, 0x4457, 0xa413, 0xa414, 0x4458, 0x4459, 0x460b, 0x442d]),
	[0x2640, [9]], [0x6412, [240, 0, 1, 0]], [0xc64d, [10, ...auto, ...auto, 0, 0]],
	...[0xc64e, 0xc64f, 0xc650, 0xc651, 0xc652, 0xc653].map((op) => [op, NO_BORDER] as const),
	...[0x6424, 0x6425, 0x6426, 0x6427, 0x6428, 0x6629].map((op) => [op, [0, 0, 0, 0]] as const),
]);
const FONTS = new Map([[0x4a4f, 'ascii'], [0x4a50, 'eastAsia'], [0x4a51, 'hAnsi'], [0x4a5e, 'cs']] as const);
/** Old and new codes for the same property. */
const SAME = [[0x2a42, 0x6870], [0x2403, 0x2461], [0x840f, 0x845e], [0x840e, 0x845d], [0x8411, 0x8460], [0x442d, 0xc64d],
	[0xc64e, 0x6424], [0xc64f, 0x6425], [0xc650, 0x6426], [0xc651, 0x6427], [0xc652, 0x6428], [0xc653, 0x6629]];
const TABS = 0xc60d, STYLE = 0x4600, CHARACTER_STYLE = 0x4a30;

const operandOf = (p: RawPrl) => p.bytes.subarray(2);
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((v, i) => v === b[i]);
const sprmBytes = (s: DocRawSprm) => prl(s.opcode, ...(s.opcode >>> 13 === 6 ? [s.operand.length] : []), ...s.operand);

class FormatRecorder {
	readonly #src: EditSource;
	readonly #stamp: readonly number[];

	constructor(src: EditSource, stamp: readonly number[]) {
		this.#src = src;
		this.#stamp = stamp;
	}

	/** What the style says about a property, else its default. */
	#inherited(opcode: number, key: 'characterSprms' | 'paragraphSprms', styles: readonly (number | undefined)[]): Uint8Array {
		const all = this.#src.formatting.styles;
		for (const style of styles) {
			const seen = new Set<number>();
			for (let id = style; id !== undefined && !seen.has(id); id = all[id]?.basedOn) {
				seen.add(id);
				const found = all[id]?.[key].filter((s) => s.opcode === opcode).at(-1);
				if (found) return sprmBytes(found);
			}
		}
		const slot = (FONTS as ReadonlyMap<number, 'ascii' | 'eastAsia' | 'hAnsi' | 'cs'>).get(opcode);
		if (slot) {
			const name = this.#src.formatting.defaultFonts[slot];
			const index = this.#src.formatting.fonts.find((f) => f.name === name)?.index;
			return prl16(opcode, index ?? refuse('change-cannot-be-recorded'));
		}
		return prl(opcode, ...(DEFAULTS.get(opcode) ?? refuse('change-cannot-be-recorded')));
	}

	#changes(before: readonly RawPrl[], own: readonly RawPrl[], inherited: (opcode: number) => Uint8Array): Uint8Array[] {
		const codes = new Set(own.map((p) => p.opcode));
		const covered = (op: number) => codes.has(op) || SAME.some((pair) => pair.includes(op) && pair.some((o) => codes.has(o)));
		const gone = [...new Set(before.map((p) => p.opcode))].filter((op) => !covered(op) && op !== TABS);
		const oldTabs = before.filter((p) => p.opcode === TABS).at(-1), newTabs = own.filter((p) => p.opcode === TABS).at(-1);
		const tabs = oldTabs && !(newTabs && same(oldTabs.bytes, newTabs.bytes)) ? [retab(operandOf(oldTabs), newTabs && operandOf(newTabs))] : [];
		return [
			...gone.map(inherited),
			...own.filter((p) => !(p.opcode === TABS && oldTabs) && !before.some((b) => same(b.bytes, p.bytes))).map((p) => p.bytes),
			...tabs,
		];
	}

	#wall(kind: 'character' | 'paragraph') {
		return concatBytes([prl(WALLS[kind].marks[0]!, 7, 1, ...this.#stamp), prl(WALLS[kind].wall, 1)]);
	}

	character(old: Uint8Array, next: Uint8Array, istd: number): Uint8Array {
		if (same(old, next)) return next;
		const from = splitPrls(old), to = splitPrls(next);
		// Text that is itself a tracked insertion has no earlier look.
		if (isMarked(from, 'insert')) return next;
		const kept = to.filter((p) => KEPT_CHARACTER.has(p.opcode));
		const plain = (p: RawPrl) => !KEPT_CHARACTER.has(p.opcode);
		const before = (splitWall(from, 'character')?.before ?? from).filter(plain);
		const wall = splitWall(to, 'character');
		const own = (wall ? [...wall.before.filter((p) => !wall.after.some((a) => a.opcode === p.opcode)), ...wall.after] : to).filter(plain);
		const styleOf = (list: readonly RawPrl[]) => list.filter((p) => p.opcode === CHARACTER_STYLE).map((p) => p.bytes[2]! | (p.bytes[3]! << 8)).at(-1);
		const restyled = styleOf(own) !== styleOf(before);
		const after = this.#changes(before, own, (op) => this.#inherited(op, 'characterSprms', [styleOf(own), istd]));
		if (!after.length) return joinPrls([...kept, ...before]);
		// A character style is applied first, so all that refines it follows again.
		const list = restyled ? [prl16(CHARACTER_STYLE, styleOf(own) ?? 10), ...after.filter((b) => (b[0]! | (b[1]! << 8)) !== CHARACTER_STYLE && !own.some((p) => same(p.bytes, b))), ...own.filter((p) => p.opcode !== CHARACTER_STYLE).map((p) => p.bytes)] : after;
		return concatBytes([joinPrls(kept), joinPrls(before), this.#wall('character'), ...list]);
	}

	paragraph(old: EditParagraph, next: EditParagraph): EditParagraph {
		const a = old.expanded ?? old, b = next.expanded ?? next;
		if (a.istd === b.istd && same(a.grpprl, b.grpprl)) return next;
		const from = splitPrls(a.grpprl), to = splitPrls(b.grpprl);
		const kept = to.filter((p) => KEPT_PARAGRAPH.has(p.opcode));
		const plain = (p: RawPrl) => !KEPT_PARAGRAPH.has(p.opcode);
		const styleOf = (list: readonly RawPrl[]) => list.filter((p) => p.opcode === STYLE).map((p) => p.bytes[2]! | (p.bytes[3]! << 8)).at(-1);
		const before = (splitWall(from, 'paragraph')?.before ?? from).filter(plain);
		const wall = splitWall(to, 'paragraph');
		const istd = (wall && styleOf(wall.after)) ?? b.istd;
		const own = (wall ? [...(styleOf(wall.after) === undefined ? wall.before.filter((p) => !wall.after.some((x) => x.opcode === p.opcode)) : []), ...wall.after] : to)
			.filter((p) => plain(p) && p.opcode !== STYLE);
		// A new style clears the direct formatting, so what remains of it follows again.
		const after = istd === a.istd ? this.#changes(before, own, (op) => this.#inherited(op, 'paragraphSprms', [istd])) : [prl16(STYLE, istd), joinPrls(own)];
		return { length: next.length, istd: a.istd, grpprl: concatBytes([joinPrls(kept), joinPrls(before), ...(after.length ? [this.#wall('paragraph'), ...after] : [])]) };
	}
}

/** Tab stops add to those before the wall, so the ones that go are cleared by name ([MS-DOC] 2.9.183). */
function retab(old: Uint8Array, next: Uint8Array | undefined): Uint8Array {
	const read = (b: Uint8Array | undefined) => {
		const words = (at: number, n: number) => Array.from({ length: n }, (_, i) => b![at + i * 2]! | (b![at + i * 2 + 1]! << 8));
		if (!b) return { cleared: [], set: [], kinds: [] as number[] };
		const cleared = words(2, b[1]!), at = 2 + cleared.length * 2, set = words(at + 1, b[at]!);
		return { cleared, set, kinds: [...b.subarray(at + 1 + set.length * 2)] };
	};
	const a = read(old), b = read(next);
	if (a.cleared.some((t) => !b.cleared.includes(t) && !b.set.includes(t))) refuse('change-cannot-be-recorded');
	const signed = (v: number) => (v << 16) >> 16;
	const cleared = [...new Set([...b.cleared, ...a.set.filter((t) => !b.set.includes(t))])].sort((x, y) => signed(x) - signed(y));
	const word = (v: number) => [v & 255, v >>> 8];
	const operand = [cleared.length, ...cleared.flatMap(word), b.set.length, ...b.set.flatMap(word), ...b.kinds];
	if (operand.length > 254) refuse('formatting-too-large');
	return prl(TABS, operand.length, ...operand);
}

/** Rewrite formatting the edit changed outside `hunks`; positions are those of `target`, whose text is the old or the new one. */
function recordFormats(src: EditSource, next: EditSource, hunks: readonly Hunk[], stamp: readonly number[], onto: 'old' | 'new', target: EditSource): EditOutcome {
	const recorder = new FormatRecorder(next, stamp);
	let result: EditOutcome = { bytes: target.bytes, text: target.ctx.text, moves: [] };
	const steps: ((s: EditSource) => EditOutcome)[] = [];
	for (const story of STORY_ORDER) {
		const old = src.ctx.extents[story], now = next.ctx.extents[story];
		if (!old.length || !now.length) continue;
		const inside = hunks.filter((h) => h.from >= old.start && h.to <= old.start + old.length && h.newFrom >= now.start && h.newTo <= now.start + now.length);
		const a = readBlock(src, old.start, old.start + old.length), b = readBlock(next, now.start, now.start + now.length);
		const paragraphStyles = b.paragraphs.flatMap((p) => ({ length: p.length, istd: p.istd }));
		// Stretches of text that both have.
		const shared: { from: number; newFrom: number; length: number }[] = [];
		let from = old.start, newFrom = now.start;
		for (const h of [...inside, { from: old.start + old.length, to: 0, newFrom: now.start + now.length, newTo: 0 }]) {
			if (h.from > from) shared.push({ from, newFrom, length: h.from - from });
			from = h.to;
			newFrom = h.newTo;
		}
		let changed = false;
		const block = onto === 'old' ? a : b;
		const base = onto === 'old' ? old.start : now.start;
		const runs: EditRun[] = [];
		let at = base, p = 0, pAt = now.start;
		for (const s of shared) {
			const start = onto === 'old' ? s.from : s.newFrom;
			runs.push(...sliceRuns(block.runs, at - base, start - base));
			const left = sliceRuns(a.runs, s.from - old.start, s.from - old.start + s.length), right = sliceRuns(b.runs, s.newFrom - now.start, s.newFrom - now.start + s.length);
			for (let i = 0, j = 0, x = 0, y = 0, cp = s.newFrom; i < left.length && j < right.length;) {
				const n = Math.min(left[i]!.length - x, right[j]!.length - y);
				while (p < paragraphStyles.length - 1 && pAt + paragraphStyles[p]!.length <= cp) pAt += paragraphStyles[p++]!.length;
				const grpprl = recorder.character(left[i]!.grpprl, right[j]!.grpprl, paragraphStyles[p]?.istd ?? 0);
				if (n && !same(left[i]!.grpprl, right[j]!.grpprl)) changed = true;
				if (n) runs.push({ length: n, grpprl });
				cp += n;
				x += n;
				y += n;
				if (x >= left[i]!.length) { i++; x = 0; }
				if (y >= right[j]!.length) { j++; y = 0; }
			}
			at = start + s.length;
		}
		runs.push(...sliceRuns(block.runs, at - base, block.text.length));
		// Whole paragraphs that no text change touches.
		const ends = new Map<number, EditParagraph>();
		let end = old.start;
		const inserted = new Set<number>();
		let runAt = old.start;
		for (const r of a.runs) {
			if (isMarked(splitPrls(r.grpprl), 'insert')) for (let i = 0; i < r.length; i++) inserted.add(runAt + i);
			runAt += r.length;
		}
		for (const q of a.paragraphs) {
			const start = end;
			end += q.length;
			if (!inside.some((h) => h.from < end && (h.to > start || (h.from === h.to && h.from > start)))) ends.set(end, q);
		}
		const roles = new Set(next.paragraphs.filter((q) => tableRole(q) === 'row').map((q) => q.cpEnd));
		const toOld = (cp: number) => shared.filter((s) => cp > s.newFrom && cp <= s.newFrom + s.length).map((s) => cp - s.newFrom + s.from)[0];
		const paragraphs = new Map<number, EditParagraph>();
		end = now.start;
		for (const q of b.paragraphs) {
			end += q.length;
			const was = toOld(end), before = was === undefined ? undefined : ends.get(was);
			if (!before || before.length !== q.length || roles.has(end) || inserted.has(was! - 1)) continue;
			const recorded = recorder.paragraph(before, q);
			if (recorded === q) continue;
			paragraphs.set(onto === 'old' ? was! : end, recorded);
		}
		if (!changed && !paragraphs.size) continue;
		end = base;
		const list = block.paragraphs.map((q) => paragraphs.get(end += q.length) ?? q);
		steps.push((s) => ({
			bytes: writeEdit(s, { content: { start: base, end: base + block.text.length, block: { text: block.text, runs, paragraphs: list } } }), text: s.ctx.text, moves: [],
		}));
	}
	if (steps.length) result = chain(target, steps);
	return result;
}

/**
 * Turn the outcome of an edit into tracked changes by `who`. Changes Word does
 * not track (merged and split cells, comments, moved shapes, styles) come back
 * as they are. `rewritten` says that removed text stayed, so counted items did too.
 */
export function recordOutcome(src: EditSource, outcome: EditOutcome, who: DocChangeAuthor): { outcome: EditOutcome; rewritten: boolean } {
	const plain = { outcome, rewritten: false };
	const items = outcome.items ?? {};
	// Word tracks drawings by their anchor, but comments only when the text around their mark goes.
	if (items.comments && !outcome.withText) return plain;
	if (UNTRACKED.some((key) => (items[key] ?? 0) < 0) && !outcome.withText) return plain;
	const next = openEditSource(outcome.bytes, outcome.base ?? src.base);
	const all = hunksOf(outcome.moves);
	const trimmed = all.map((h) => trim(h, src.ctx.text, next.ctx.text)).filter((h) => h.to > h.from || h.newTo > h.newFrom);
	const pure = trimmed.every((h) => h.from === h.to);
	// A field put around text: Word undoes a field as a whole, so the text counts as replaced.
	const hunks = pure ? wholeFields(trimmed, (h) => next.ctx.text.slice(h.newFrom, h.newTo)) : wholeFields(trimmed, (h) => src.ctx.text.slice(h.from, h.to));
	const wrapped = pure ? hunks.filter((h) => h.to > h.from) : [];
	if (wrapped.some((h) => SPECIAL.test(src.ctx.text.slice(h.from, h.to)))) return plain;
	const oldRows = rows(src), newRows = rows(next);
	if (outcome.columns) return { outcome: recordColumns(src, next, outcome, all, who), rewritten: false };
	if (hunks.some((h) => splitsRow(oldRows, h.from, h.to) || splitsRow(newRows, h.newFrom, h.newTo))) return plain;

	const { index, stamp, names, mark } = signature(src, who);
	// Formatting only, or new text only: the edit stands and is marked.
	if (pure) {
		const formats = (s: EditSource) => recordFormats(src, next, hunks, stamp, 'new', s);
		if (!hunks.length) {
			const layout = layoutSteps(src, next, newRows.map((r) => r.to - 1), stamp);
			const recorded = chain(next, [formats, ...layout]);
			return recorded.bytes === next.bytes ? plain : { outcome: { ...chain(next, [() => recorded, names]), moves: outcome.moves, items, ...(outcome.base ? { base: outcome.base } : {}) }, rewritten: false };
		}
		return { outcome: chain(src, [() => outcome, formats, ...hunks.map((h) => (s: EditSource) => rewriteFormatting(s, h.newFrom, textEnd(next, h), mark('insert'))), ...[...wrapped].reverse().flatMap((h) => {
			const { runs } = readBlock(src, h.from, h.to);
			return [
				(s: EditSource) => replaceText(s, h.newTo, h.newTo, src.ctx.text.slice(h.from, h.to)),
				(s: EditSource) => rewriteRuns(s, h.newTo, runs, mark('delete')),
			];
		}), names]), rewritten: false };
	}

	const gone: DocStoryId[] = ITEM_STORIES.filter(([key]) => (items[key] ?? 0) < 0).map(([, story]) => story);
	// So do the headers and footers of a section whose break goes.
	if ((items.sections ?? 0) < 0) gone.push('headers');
	const steps: ((s: EditSource) => EditOutcome)[] = [(s) => recordFormats(src, next, all, stamp, 'old', s), names];
	for (const h of [...hunks].reverse()) {
		// The last note also takes the closing marks after its story along.
		// The text of a deleted note goes when the deletion of its mark is accepted.
		if (gone.some((story) => h.from >= src.ctx.extents[story].start && h.from < src.ctx.extents[story].start + src.ctx.extents[story].length)) continue;
		const breaks = (items.sections ?? 0) < 0 && src.ctx.text.slice(h.from, h.to) === '\u000c';
		const text = breaks ? '' : next.ctx.text.slice(h.newFrom, h.newTo);
		if (SPECIAL.test(text)) refuse('change-cannot-be-recorded');
		let at = h.from;
		const parts: { from: number; to: number; mine: boolean }[] = [];
		for (const r of readBlock(src, h.from, h.to).runs) {
			if (!r.length) continue;
			const prls = splitPrls(r.grpprl);
			const mine = isMarked(prls, 'insert') && prls.some((p) => p.opcode === 0x4804 && (p.bytes[2]! | (p.bytes[3]! << 8)) === index);
			const open = parts.at(-1);
			if (open?.mine === mine) open.to = at + r.length;
			else parts.push({ from: at, to: at + r.length, mine });
			at += r.length;
		}
		// What the author added earlier really goes; other text is only marked.
		for (const p of parts.reverse()) {
			steps.push((s) => (p.mine ? removeMarked(s, p.from, p.to, INSERT_MARKS) : rewriteFormatting(s, p.from, p.to, (g) => (isMarked(splitPrls(g), 'delete') ? g : mark('delete')(g)))));
		}
		if (text) {
			const { runs } = readBlock(next, h.newFrom, h.newTo);
			steps.push((s) => replaceText(s, h.from, h.from, text), (s) => rewriteRuns(s, h.from, runs, mark('insert')));
		}
	}
	return { outcome: chain(src, steps), rewritten: true };
}

/** Who makes the change, and how text and properties say so. */
function signature(src: EditSource, who: DocChangeAuthor) {
	const { index, table } = addAuthor(src, who.author);
	const date = shortDate(who.date ?? now());
	const stamp = [index & 255, index >>> 8, date & 255, (date >>> 8) & 255, (date >>> 16) & 255, date >>> 24];
	const names = (s: EditSource): EditOutcome => (table ? { bytes: writeEdit(s, { tables: new Map([[AUTHORS, table]]) }), text: s.ctx.text, moves: [] } : { bytes: s.bytes, text: s.ctx.text, moves: [] });
	const mark = (kind: 'insert' | 'delete') => {
		const [on, author, time] = kind === 'insert' ? [0x0801, 0x4804, 0x6805] : [0x0800, 0x4863, 0x6864];
		const added = concatBytes([prl(on!, 0x81), prl(author!, ...stamp.slice(0, 2)), prl(time!, ...stamp.slice(2))]);
		const clean = withoutMarks(kind === 'insert' ? new Set([...INSERT_MARKS, ...DELETE_MARKS]) : DELETE_MARKS);
		return (grpprl: Uint8Array) => concatBytes([added, clean(grpprl)]);
	};
	return { index, stamp, names, mark };
}

/** Columns come and go at once, as in Word: tracked are the new width of the table and text put into new cells. */
function recordColumns(src: EditSource, next: EditSource, outcome: EditOutcome, hunks: readonly Hunk[], who: DocChangeAuthor): EditOutcome {
	const { stamp, names, mark } = signature(src, who);
	const ends = (s: EditSource) => rows(s).map((r) => r.to - 1);
	const before = ends(src), after = ends(next);
	if (before.length !== after.length && hunks.every((h) => h.newFrom === h.newTo)) {
		// Nested tables went with their cell.
		const kept = before.filter((cp) => !hunks.some((h) => cp >= h.from && cp < h.to));
		before.splice(0, before.length, ...kept);
	}
	if (before.length !== after.length) return outcome;
	const steps = [
		...columnSteps(src, next, after.map((cp, i) => [before[i]!, cp] as const), stamp),
		...hunks.filter((h) => h.newTo - h.newFrom > 1).map((h) => (s: EditSource) => rewriteFormatting(s, h.newFrom, h.newTo - 1, mark('insert'))),
	];
	if (!steps.length) return outcome;
	return { ...chain(next, [...steps, names]), moves: outcome.moves, ...(outcome.items ? { items: outcome.items } : {}), ...(outcome.base ? { base: outcome.base } : {}) };
}

/** Give the characters from `at` on the formatting of `runs`. */
function rewriteRuns(src: EditSource, at: number, runs: readonly EditRun[], edit: (grpprl: Uint8Array) => Uint8Array): EditOutcome {
	let from = at;
	return chain(src, runs.filter((r) => r.length).map((r) => {
		const start = from;
		from += r.length;
		return (s: EditSource) => rewriteFormatting(s, start, start + r.length, () => edit(r.grpprl));
	}));
}

function now(): string {
	const d = new Date();
	const two = (n: number) => String(n).padStart(2, '0');
	return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}T${two(d.getHours())}:${two(d.getMinutes())}`;
}
