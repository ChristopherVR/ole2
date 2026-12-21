/**
 * The parsed document an edit works on, and the writer that applies one edit.
 *
 * Every edit replaces whole paragraphs: their text, character runs and
 * paragraph properties are read into an {@link EditBlock}, changed there, and
 * appended to `WordDocument` as one new piece with its own CHPX and PAPX pages.
 * Existing text and formatting pages are never overwritten, so shared or
 * aliased formatting of other text cannot change. The piece table and the two
 * page tables are rebuilt and every CP table is rewritten (`doc-edit-cp.ts`).
 *
 * @module doc-edit-source
 */
import { containerMarks, NOT_A_TABLE, shiftCpTables } from './doc-edit-cp.js';
import type { CpEdit, TableUpdates } from './doc-edit-cp.js';
import { refuse } from './doc-edit-error.js';
import { buildFkpPages, chpxBlob, papxBlob } from './doc-edit-fkp.js';
import type { FkpRow } from './doc-edit-fkp.js';
import { concatBytes, filterPrls } from './doc-edit-prl.js';
import { readDocBookmarks } from './doc-bookmarks.js';
import { readDocFields } from './doc-fields.js';
import { firstRunEndingAfter } from './doc-fkp-runs.js';
import { formatFromContext } from './doc-formatting.js';
import type { DocFormatParagraph, DocFormatting } from './doc-formatting.js';
import type { DocBookmark, DocField } from './doc-objects-types.js';
import { sprmGroup } from './doc-sprm.js';
import { openStoryContext, pieceGrpprl, STORY_ORDER } from './doc-story.js';
import type { DocStoryId, StoryContext } from './doc-story.js';
import { structureFromContext } from './doc-structure.js';
import type { DocStructure } from './doc-structure.js';
import { unwrapDocBytes } from './ole-document-doc-cfb.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { buildBteTableBytes, parseBteTable } from './ole-document-doc-fkp.js';
import { buildClxBytes, encodePieceText } from './ole-document-doc-pieces.js';
import type { DocPiece } from './ole-document-doc-pieces.js';

/** A run of characters with one raw character grpprl. */
export interface EditRun {
	length: number;
	grpprl: Uint8Array;
}

/** A paragraph of `length` characters including its mark. */
export interface EditParagraph {
	length: number;
	istd: number;
	grpprl: Uint8Array;
	/** The complete formatting when `grpprl` only points to it (sprmPHugePapx); used once the formatting changes. */
	expanded?: { istd: number; grpprl: Uint8Array };
}

/** Whole paragraphs lifted out of the document. */
export interface EditBlock {
	text: string;
	runs: EditRun[];
	paragraphs: EditParagraph[];
}

/** One parsed revision of a document. */
export interface EditSource {
	readonly bytes: Uint8Array;
	/** Container the edited streams are written into: the file before the first edit, so repeated edits do not pile up old streams. */
	readonly base: Uint8Array;
	readonly ctx: StoryContext;
	readonly formatting: DocFormatting;
	readonly structure: DocStructure;
	readonly fields: readonly DocField[];
	readonly bookmarks: readonly DocBookmark[];
	/** Paragraphs of every story in CP order. */
	readonly paragraphs: readonly DocFormatParagraph[];
	/** CPs of marks that end a section, note, header, comment, text box or story. */
	readonly marks: ReadonlySet<number>;
	/** CPs of the empty paragraphs that follow the content of stories, headers and text boxes. */
	readonly guards: ReadonlySet<number>;
	readonly warnings: readonly string[];
}

export function openEditSource(bytes: Uint8Array, base: Uint8Array = bytes): EditSource {
	const ctx = openStoryContext(bytes);
	if (ctx.text.length < ctx.extents.main.length) refuse('invalid-document');
	const structure = structureFromContext(ctx);
	const formatting = formatFromContext(ctx, new Set(structure.sections.map((s) => s.end)));
	const fields = readDocFields(ctx);
	const bookmarks = readDocBookmarks(ctx);
	const paragraphs = STORY_ORDER.flatMap((s) => formatting.stories[s] ?? []);
	return {
		bytes, base, ctx, formatting, structure, fields, bookmarks, paragraphs, ...containerMarks(ctx),
		warnings: [...new Set([...ctx.warnings, ...formatting.warnings, ...structure.warnings])],
	};
}

/** Index of the paragraph containing `cp`, or -1. */
export function paragraphIndexAt(src: EditSource, cp: number): number {
	let lo = 0;
	let hi = src.paragraphs.length;
	while (lo < hi) {
		const mid = (lo + hi) >>> 1;
		if (src.paragraphs[mid]!.cpEnd <= cp) lo = mid + 1;
		else hi = mid;
	}
	const p = src.paragraphs[lo];
	return p && p.cpStart <= cp ? lo : -1;
}

export function paragraphAt(src: EditSource, cp: number): DocFormatParagraph {
	return src.paragraphs[paragraphIndexAt(src, cp)] ?? refuse('invalid-range');
}

/** Read whole paragraphs `[start, end)` with their raw formatting; piece modifiers are folded into the grpprls. */
export function readBlock(src: EditSource, start: number, end: number): EditBlock {
	const { ctx } = src;
	const chpx = ctx.fkpRuns('chpx');
	const runs: EditRun[] = [];
	const paragraphs: EditParagraph[] = [];
	const modifiers = new Map<number, { character: Uint8Array; paragraph: Uint8Array }>();
	const modifier = (piece: DocPiece) => {
		let hit = modifiers.get(piece.prm);
		if (!hit) {
			const grpprl = pieceGrpprl(ctx.prcBytes, piece.prm);
			modifiers.set(piece.prm, (hit = {
				character: filterPrls(grpprl, (op) => sprmGroup(op) === 2),
				paragraph: filterPrls(grpprl, (op) => sprmGroup(op) === 1 || sprmGroup(op) === 5),
			}));
		}
		return hit;
	};
	const join = (a: Uint8Array, b: Uint8Array) => (b.length ? concatBytes([a, b]) : a);
	for (let cp = start; cp < end; ) {
		const piece = ctx.pieceAt(cp) ?? refuse('invalid-document');
		const unit = piece.compressed ? 1 : 2;
		const fc = piece.fc + (cp - piece.cpStart) * unit;
		const run = chpx[firstRunEndingAfter(chpx, fc)];
		if (!run || run.fcStart > fc) return refuse('unsupported-formatting');
		const next = Math.min(end, piece.cpEnd, cp + Math.max(1, Math.ceil((run.fcEnd - fc) / unit)));
		runs.push({ length: next - cp, grpprl: join(run.grpprl, modifier(piece).character) });
		cp = next;
	}
	for (let cp = start; cp < end; ) {
		const p = paragraphAt(src, cp);
		const piece = ctx.pieceAt(p.cpEnd - 1) ?? refuse('invalid-document');
		const run = ctx.runAt('papx', piece.fc + (p.cpEnd - 1 - piece.cpStart) * (piece.compressed ? 1 : 2));
		if (!run) return refuse('unsupported-formatting');
		const full = { istd: run.istd ?? 0, grpprl: join(run.grpprl, modifier(piece).paragraph) };
		const length = p.cpEnd - cp;
		paragraphs.push(run.stored && !modifier(piece).paragraph.length ? { length, istd: 0, grpprl: run.stored, expanded: full } : { length, ...full });
		cp = p.cpEnd;
	}
	return { text: ctx.text.slice(start, end), runs, paragraphs };
}

/** Replace CPs `[start, end)` of the piece list; an empty new piece removes the text. */
function splicePieces(pieces: readonly DocPiece[], start: number, end: number, added: Omit<DocPiece, 'cpStart' | 'cpEnd'>, length: number): DocPiece[] {
	const parts: Array<{ piece: Omit<DocPiece, 'cpStart' | 'cpEnd'>; length: number }> = [];
	const keep = (p: DocPiece, from: number, to: number) => {
		if (to > from) parts.push({ piece: { ...p, fc: p.fc + (from - p.cpStart) * (p.compressed ? 1 : 2) }, length: to - from });
	};
	for (const p of pieces) keep(p, p.cpStart, Math.min(p.cpEnd, start));
	if (length > 0) parts.push({ piece: added, length });
	for (const p of pieces) keep(p, Math.max(p.cpStart, end), p.cpEnd);
	let cp = 0;
	return parts.map(({ piece, length: n }) => {
		const cpStart = cp;
		cp += n;
		return { fc: piece.fc, compressed: piece.compressed, flagsWord: piece.flagsWord, prm: piece.prm, cpStart, cpEnd: cp };
	});
}

/** Merge neighbours with the same formatting so repeated edits do not fragment runs. */
function mergeRuns(runs: readonly EditRun[]): EditRun[] {
	const out: EditRun[] = [];
	for (const r of runs) {
		const last = out.at(-1);
		if (r.length === 0) continue;
		if (last && last.grpprl.length === r.grpprl.length && last.grpprl.every((v, i) => v === r.grpprl[i])) last.length += r.length;
		else out.push({ ...r });
	}
	return out;
}

export interface BlockEdit {
	/** Replaced paragraph range; `start === end` inserts whole paragraphs. */
	readonly start: number;
	readonly end: number;
	readonly block: EditBlock;
}

const STORY_LENGTH_FIELD: Readonly<Record<DocStoryId, number>> = {
	main: 3, footnotes: 4, headers: 5, comments: 7, endnotes: 8, textboxes: 9, headerTextboxes: 10,
};

/**
 * Write one edit: `content` replaces whole paragraphs, `change` says which
 * characters that moves (absent for formatting only), `tables` replaces or
 * unlinks further tables, `tail` is stored at {@link tailOffset} of the document
 * stream (only without `content`), `data` replaces the `Data` stream, and
 * `trailing` is stored right after a table without counting in its size.
 * Returns a new file; the source is untouched.
 */
export function writeEdit(src: EditSource, edit: { content?: BlockEdit; change?: CpEdit; tables?: TableUpdates; tail?: Uint8Array; data?: Uint8Array; trailing?: ReadonlyMap<number, Uint8Array> }): Uint8Array {
	const { ctx } = src;
	const updates: TableUpdates = edit.change ? shiftCpTables(ctx, edit.change) : new Map();
	for (const [index, bytes] of edit.tables ?? []) updates.set(index, bytes);
	let word: Uint8Array = ctx.word.slice();
	if (edit.content) word = appendContent(src, edit.content, updates);
	if (edit.tail) {
		word = concatBytes([ctx.word, new Uint8Array(tailOffset(ctx) - ctx.word.length), edit.tail]);
		new DataView(word.buffer).setUint32(ctx.fib.cbMacOffset, word.length, true);
	}
	const view = new DataView(word.buffer, word.byteOffset, word.byteLength);
	if (edit.change) {
		const field = ctx.fib.fibRgFcLcbOffset - 2 - 22 * 4 + STORY_LENGTH_FIELD[edit.change.story] * 4;
		view.setInt32(field, view.getInt32(field, true) + edit.change.inserted - edit.change.removed, true);
	}
	const table = writeTables(ctx, updates, view, edit.trailing);
	const container = unwrapDocBytes(src.base) ?? refuse('invalid-document');
	const bytes = container.rewrap(word, table);
	// The container is the original one, so data from earlier edits has to be stored again too.
	const data = edit.data ?? ctx.data;
	const stored = readCompoundFileStream(src.base, ['Data']);
	if (!data || !stored || (data.length === stored.length && data.every((v, i) => v === stored[i]))) return bytes;
	const resized = resizeCompoundFileStream(bytes, ['Data'], data);
	return resized.ok ? resized.bytes : refuse(`container-${resized.reason}`);
}

/**
 * When other stories follow the main one, the paragraph mark after all of them
 * ([MS-DOC] 2.4.1) is the end of the main story to Word: it takes the last
 * main paragraph's formatting from there. An edit of that paragraph updates both.
 */
function closingMark(src: EditSource, content: BlockEdit): EditBlock | undefined {
	const { ctx } = src;
	const stories = Object.values(ctx.extents).reduce((n, e) => n + e.length, 0);
	const main = ctx.extents.main.length;
	const paragraph = content.block.paragraphs.at(-1);
	const run = content.block.runs.at(-1);
	if (content.start >= main || content.end !== main || !paragraph || !run || stories === main || ctx.text.length !== stories + 1 || !ctx.text.endsWith('\r')) return undefined;
	return { text: '\r', runs: [{ length: 1, grpprl: run.grpprl }], paragraphs: [{ ...paragraph, length: 1 }] };
}

/** Where data appended to the document stream starts. */
export const tailOffset = (ctx: StoryContext): number => ctx.word.length + (ctx.word.length & 1);

/** Append text and formatting pages, and queue the new piece and page tables. */
function appendContent(src: EditSource, content: BlockEdit, updates: TableUpdates): Uint8Array {
	const { ctx } = src;
	const { start, end } = content;
	const length = content.block.text.length;
	const closing = closingMark(src, content);
	const block = closing ? {
		text: content.block.text + closing.text,
		runs: [...content.block.runs, ...closing.runs],
		paragraphs: [...content.block.paragraphs, ...closing.paragraphs],
	} : content.block;
	const { bytes, compressed } = encodePieceText(block.text);
	const unit = compressed ? 1 : 2;
	const fc = tailOffset(ctx);
	const fcEnd = fc + bytes.length;
	const rows = (items: ReadonlyArray<{ length: number; blob: Uint8Array }>): FkpRow[] => {
		let at = fc;
		return items.map((x) => ({ fcStart: at, fcEnd: (at += x.length * unit), blob: x.blob }));
	};
	const papxRows = rows(block.paragraphs.map((p) => ({ length: p.length, blob: papxBlob(p.istd, p.grpprl) })));
	const chpxRows = rows(mergeRuns(block.runs).map((r) => ({ length: r.length, blob: chpxBlob(r.grpprl) })));
	if (length > 0 && (papxRows.at(-1)?.fcEnd !== fcEnd || chpxRows.at(-1)?.fcEnd !== fcEnd)) refuse('invalid-document');
	const papx = buildFkpPages('papx', papxRows);
	const chpx = buildFkpPages('chpx', chpxRows);
	const pageBase = Math.ceil(fcEnd / 512);
	const size = length > 0 ? (pageBase + papx.pages.length + chpx.pages.length) * 512 : ctx.word.length;
	const word = new Uint8Array(size);
	word.set(ctx.word);
	if (length > 0) word.set(bytes, fc);
	[...papx.pages, ...chpx.pages].forEach((page, i) => word.set(page, (pageBase + i) * 512));

	const old = ctx.pieceAt(start) ?? ctx.pieceAt(start - 1) ?? refuse('invalid-document');
	// The new piece holds paragraph marks, so fNoParaLast (bit 0) must be clear.
	const added = { fc, compressed, flagsWord: old.flagsWord & ~1, prm: 0 };
	let pieces = splicePieces(ctx.pieces, start, end, added, length);
	if (closing) {
		const cp = ctx.text.length - 1 + length - (end - start);
		pieces = splicePieces(pieces, cp, cp + 1, { ...added, fc: fc + length * unit }, 1);
	}
	if (pieces.length > ctx.limits.maxPieces || pieces.length === 0) refuse('resource-limit');
	updates.set(33, buildClxBytes(pieces, ctx.prcBytes));
	if (length > 0) {
		const paragraphPages = new Set(parseBteTable(ctx.table, ctx.pair(13)).pns.map((pn) => pn & 0x3fffff));
		if (parseBteTable(ctx.table, ctx.pair(12)).pns.some((pn) => paragraphPages.has(pn & 0x3fffff))) refuse('aliased-formatting');
		for (const [index, pages, base] of [[13, papx, pageBase], [12, chpx, pageBase + papx.pages.length]] as const) {
			const bte = parseBteTable(ctx.table, ctx.pair(index));
			if (bte.fcs.at(-1)! > fc) refuse('invalid-document');
			if (bte.pns.length + pages.pages.length > ctx.limits.maxFormattingPages) refuse('resource-limit');
			// The last old range is stretched to the new text: Word rejects a gap or a filler page here.
			updates.set(index, buildBteTableBytes({
				fcs: [...bte.fcs.slice(0, -1), ...pages.starts, fcEnd],
				pns: [...bte.pns, ...pages.pages.map((_, i) => base + i)],
			}));
		}
	}
	const view = new DataView(word.buffer, word.byteOffset, word.byteLength);
	view.setUint32(ctx.fib.cbMacOffset, word.length, true);
	view.setUint16(ctx.fib.flags1Offset, ctx.fib.flags1 | 4, true);
	return word;
}

/** Store rewritten tables: in place when the size is unchanged and nothing else points there, else at the end. */
function writeTables(ctx: StoryContext, updates: TableUpdates, word: DataView, trailing: ReadonlyMap<number, Uint8Array> = new Map()): Uint8Array {
	const pairs = Array.from({ length: ctx.fib.fibRgFcLcbCount }, (_, i) => ctx.pair(i));
	const glossary = word.getUint16(8, true) !== 0; // pnNext: a second FIB shares the table stream
	const shared = (index: number) => glossary || pairs.some((p, i) => i !== index && !NOT_A_TABLE.has(i) && p.lcb > 0 &&
		p.fc < pairs[index]!.fc + pairs[index]!.lcb && p.fc + p.lcb > pairs[index]!.fc);
	const parts: Uint8Array[] = [];
	const table = ctx.table.slice();
	let end = table.length;
	for (const [index, bytes] of updates) {
		const at = pairs[index]!;
		const slot = ctx.fib.fibRgFcLcbOffset + index * 8;
		if (bytes === null) {
			word.setUint32(slot + 4, 0, true);
			continue;
		}
		const extra = trailing.get(index);
		if (!extra && bytes.length === at.lcb && !shared(index)) {
			table.set(bytes, at.fc);
			continue;
		}
		if (end & 1) {
			parts.push(new Uint8Array(1));
			end++;
		}
		word.setUint32(slot, end, true);
		word.setUint32(slot + 4, bytes.length, true);
		parts.push(bytes);
		end += bytes.length;
		if (extra) {
			parts.push(extra);
			end += extra.length;
		}
	}
	return parts.length ? concatBytes([table, ...parts]) : table;
}
