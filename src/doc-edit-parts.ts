/**
 * Edits made of several changes in one story, written together so no
 * intermediate document has half a field or table.
 *
 * @module doc-edit-parts
 */
import type { CpEdit, FieldMark, TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { moveOf, sliceRuns, storyAt } from './doc-edit-ops.js';
import type { CharacterMove, EditOutcome } from './doc-edit-ops.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import { FIELD_TABLES } from './doc-fields.js';
import type { EditBlock, EditRun, EditSource } from './doc-edit-source.js';

/** Part of the text that is rewritten: `[from, to)` becomes `block`. */
export interface Part {
	readonly from: number;
	readonly to: number;
	readonly block: EditBlock;
	/** What changes in the text, when anything does. */
	readonly change?: Pick<CpEdit, 'at' | 'removed' | 'inserted'> & Partial<CpEdit>;
	/** Several changes, in order, instead of one. */
	readonly changes?: ReadonlyArray<NonNullable<Part['change']>>;
}

export const EMPTY: EditBlock = { text: '', runs: [], paragraphs: [] };

export function joinBlocks(blocks: readonly EditBlock[]): EditBlock {
	return {
		text: blocks.map((b) => b.text).join(''),
		runs: blocks.flatMap((b) => b.runs),
		paragraphs: blocks.flatMap((b) => b.paragraphs),
	};
}

/** What an edit changes besides text and tables. */
export interface StreamChanges {
	/** The complete new `Data` stream. */
	readonly data?: Uint8Array;
	readonly hasPictures?: boolean;
}

/** Write consecutive parts; positions between them must be covered too, so gaps are read back unchanged. */
export function writeParts(src: EditSource, parts: readonly Part[], tables: TableUpdates = new Map(), extra: StreamChanges = {}): EditOutcome {
	const [first] = parts;
	if (!first) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	const story = storyAt(src, first.from, first.from);
	const blocks: EditBlock[] = [];
	const changes: CpEdit[] = [];
	const moves: CharacterMove[] = [];
	let text = src.ctx.text;
	let at = first.from;
	for (const p of parts) {
		if (p.from > at) blocks.push(readBlock(src, at, p.from));
		blocks.push(p.block);
		at = p.to;
	}
	// From the end to the start, so every change uses positions of the unchanged document.
	for (const p of [...parts].reverse()) {
		const own = p.changes ?? (p.change ? [p.change] : []);
		if (own.length) text = text.slice(0, p.from) + p.block.text + text.slice(p.to);
		for (const change of [...own].reverse()) {
			changes.push({ story, before: true, dirtyStart: p.from, dirtyEnd: p.to, ...(tables.size ? { skip: new Set(tables.keys()) } : {}), ...change });
			moves.push(moveOf(src, change.at, change.removed, change.inserted, change.before ?? true));
		}
	}
	const block = joinBlocks(blocks);
	if (src.ctx.text.length + block.text.length > src.ctx.limits.maxCharacters) refuse('resource-limit');
	return { bytes: writeEdit(src, { content: { start: first.from, end: at, block }, change: changes, tables, ...extra }), text, moves };
}

/** Text without paragraph marks that replaces `[start, end)`. */
export interface Splice {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	readonly runs: readonly EditRun[];
	readonly fieldMarks?: readonly FieldMark[];
	/** Bookmarks that start here take the new text in, unless set. */
	readonly before?: boolean;
	readonly dropReferences?: boolean;
}

/** Replace text inside paragraphs; `splices` are in order and do not overlap. */
export function writeSplices(src: EditSource, splices: readonly Splice[], tables?: TableUpdates, extra?: StreamChanges): EditOutcome {
	const parts = splices.map((s): Part => {
		const first = paragraphAt(src, s.start);
		if (s.end > first.cpEnd || (s.end === first.cpEnd && s.end > s.start)) refuse('spans-paragraphs');
		if (src.guards.has(s.start)) refuse('closing-paragraph');
		const block = readBlock(src, first.cpStart, first.cpEnd);
		const { fieldMarks, dropReferences } = s;
		return {
			from: first.cpStart, to: first.cpEnd,
			block: spliceBlock(block, s.start - first.cpStart, s.end - first.cpStart, s),
			change: {
				at: s.start, removed: s.end - s.start, inserted: s.text.length, before: s.before === true,
				...(fieldMarks ? { fieldMarks } : {}), ...(dropReferences ? { dropReferences } : {}),
			},
		};
	});
	return writeParts(src, joinParts(src, parts, splices), tables, extra);
}

/** Changes in the same paragraph become one rewritten paragraph with several changes. */
function joinParts(src: EditSource, parts: readonly Part[], splices: readonly Splice[]): Part[] {
	const out: Part[] = [];
	parts.forEach((p, i) => {
		const last = out.at(-1);
		if (last?.from !== p.from) {
			out.push({ ...p, changes: [p.change!] });
			return;
		}
		const shift = last.changes!.reduce((n, c) => n + c.inserted - c.removed, 0);
		const s = splices[i]!;
		out[out.length - 1] = { ...last, block: spliceBlock(last.block, s.start - p.from + shift, s.end - p.from + shift, s), changes: [...last.changes!, p.change!] };
	});
	return out;
}

/** `block` (one paragraph) with characters replaced. */
function spliceBlock(block: EditBlock, from: number, to: number, s: Pick<Splice, 'text' | 'runs'>): EditBlock {
	const [paragraph] = block.paragraphs;
	return {
		text: block.text.slice(0, from) + s.text + block.text.slice(to),
		runs: [...sliceRuns(block.runs, 0, from), ...s.runs, ...sliceRuns(block.runs, to, block.text.length)],
		paragraphs: [{ ...paragraph!, length: paragraph!.length + s.text.length - (to - from) }],
	};
}

/** The field marks in `[from, to)`, to be written elsewhere with their text. Only whole fields can move. */
export function fieldMarksIn(src: EditSource, from: number, to: number): FieldMark[] {
	const story = storyAt(src, from, from), index = FIELD_TABLES.find(([, s]) => s === story)?.[0];
	const plc = index === undefined ? undefined : src.ctx.plc(index, 2);
	const marks = (plc?.cps.slice(0, plc.count) ?? []).flatMap((cp, i): FieldMark[] => {
		const offset = src.ctx.extents[story].start + cp - from, at = plc!.dataAt(i);
		return offset >= 0 && offset < to - from ? [{ offset, ch: src.ctx.table[at]!, value: src.ctx.table[at + 1]! }] : [];
	});
	const text = src.ctx.text.slice(from, to), shown = [...text].filter((c) => c >= '\u0013' && c <= '\u0015').length;
	let depth = 0;
	for (const m of marks) {
		depth += (m.ch & 0x1f) === 0x13 ? 1 : (m.ch & 0x1f) === 0x15 ? -1 : 0;
		if (depth < 0) refuse('field-structure');
	}
	if (depth || shown !== marks.length) refuse('field-structure');
	return marks;
}
