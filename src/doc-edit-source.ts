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
import type { FkpPages, FkpRow } from './doc-edit-fkp.js';
import { concatBytes, filterPrls, joinPrls, prl, prl16, splitPrls } from './doc-edit-prl.js';
import { readDocBookmarks } from './doc-bookmarks.js';
import { readDocFields } from './doc-fields.js';
import { firstRunEndingAfter } from './doc-fkp-runs.js';
import { formatFromContext } from './doc-formatting.js';
import type { DocFormatParagraph, DocFormatting } from './doc-formatting.js';
import { objectsFromContext } from './doc-objects.js';
import type { DocBookmark, DocField, DocObjects } from './doc-objects-types.js';
import { sprmGroup } from './doc-sprm.js';
import { openStoryContext, pieceGrpprl, STORY_ORDER } from './doc-story.js';
import type { DocStoryId, StoryContext } from './doc-story.js';
import { structureFromContext } from './doc-structure.js';
import type { DocStructure } from './doc-structure.js';
import { unwrapDocBytes, wholeSectors } from './ole-document-doc-cfb.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';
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
	/** Pictures and shapes; read when first asked for. */
	readonly objects: DocObjects;
}

export function openEditSource(bytes: Uint8Array, base: Uint8Array = bytes): EditSource {
	const ctx = openStoryContext(bytes);
	if (ctx.text.length < ctx.extents.main.length) refuse('invalid-document');
	const structure = structureFromContext(ctx);
	const formatting = formatFromContext(ctx, new Set(structure.sections.map((s) => s.end)), structure.tables);
	const fields = readDocFields(ctx);
	const bookmarks = readDocBookmarks(ctx);
	let objects: DocObjects | undefined;
	const paragraphs = STORY_ORDER.flatMap((s) => formatting.stories[s] ?? []);
	return {
		bytes, base, ctx, formatting, structure, fields, bookmarks, paragraphs, ...containerMarks(ctx),
		warnings: [...new Set([...ctx.warnings, ...formatting.warnings, ...structure.warnings])],
		get objects() { return (objects ??= objectsFromContext(ctx)); },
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
		// Text that no run covers has no formatting of its own; some programs leave out the last mark.
		const covered = !!run && run.fcStart <= fc, limit = covered ? run.fcEnd : run?.fcStart ?? Infinity;
		const next = Math.min(end, piece.cpEnd, cp + Math.max(1, Math.ceil((limit - fc) / unit)));
		runs.push({ length: next - cp, grpprl: join(covered ? run.grpprl : new Uint8Array(0), modifier(piece).character) });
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

export interface NewPiece {
	readonly piece: Omit<DocPiece, 'cpStart' | 'cpEnd'>;
	readonly length: number;
}

/** Replace CPs `[start, end)` of the piece list. */
function splicePieces(pieces: readonly DocPiece[], start: number, end: number, added: readonly NewPiece[]): DocPiece[] {
	const parts: NewPiece[] = [];
	const keep = (p: DocPiece, from: number, to: number) => {
		if (to > from) parts.push({ piece: { ...p, fc: p.fc + (from - p.cpStart) * (p.compressed ? 1 : 2) }, length: to - from });
	};
	for (const p of pieces) keep(p, p.cpStart, Math.min(p.cpEnd, start));
	parts.push(...added.filter((x) => x.length > 0));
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
 * characters that moves (absent for formatting only). Several changes apply one
 * after the other, so list them from the last to the first to use the positions
 * before the edit.
 * `tables` replaces or
 * unlinks further tables, `tail` is stored at {@link tailOffset} of the document
 * stream (only without `content`), `data` replaces the `Data` stream, and
 * `trailing` is stored right after a table without counting in its size.
 * Returns a new file; the source is untouched.
 */
export function writeEdit(src: EditSource, edit: { content?: BlockEdit; change?: CpEdit | readonly CpEdit[]; tables?: TableUpdates; tail?: Uint8Array; data?: Uint8Array; hasPictures?: boolean; trailing?: ReadonlyMap<number, Uint8Array> }): Uint8Array {
	const { ctx } = src;
	const changes: readonly CpEdit[] = edit.change === undefined ? [] : 'story' in edit.change ? [edit.change] : edit.change;
	const updates: TableUpdates = shiftCpTables(ctx, changes);
	for (const [index, bytes] of edit.tables ?? []) updates.set(index, bytes);
	let word: Uint8Array = ctx.word.slice();
	const store = new DataStore(edit.data ?? ctx.data);
	if (edit.content) word = appendContent(src, edit.content, updates, store);
	if (edit.tail) {
		word = concatBytes([ctx.word, new Uint8Array(tailOffset(ctx) - ctx.word.length), edit.tail]);
		new DataView(word.buffer).setUint32(ctx.fib.cbMacOffset, word.length, true);
	}
	const view = new DataView(word.buffer, word.byteOffset, word.byteLength);
	if (edit.hasPictures) word[ctx.fib.flags1Offset]! |= 8; // fHasPic
	for (const change of changes) {
		const field = ctx.fib.fibRgFcLcbOffset - 2 - 22 * 4 + STORY_LENGTH_FIELD[change.story] * 4;
		view.setInt32(field, view.getInt32(field, true) + change.inserted - change.removed, true);
	}
	const table = writeTables(ctx, updates, view, edit.trailing);
	shareWithGlossary(ctx, view);
	const container = unwrapDocBytes(src.base) ?? refuse('invalid-document');
	const bytes = container.rewrap(word, table);
	// The container is the original one, so data from earlier edits has to be stored again too.
	const { data } = store;
	const stored = readCompoundFileStream(src.base, ['Data']);
	if (data && !stored) return addDataStream(bytes, data);
	if (!data || !stored || (data.length === stored.length && data.every((v, i) => v === stored[i]))) return bytes;
	const resized = resizeCompoundFileStream(bytes, ['Data'], data, { reuseReleased: true });
	return resized.ok ? resized.bytes : refuse(`container-${resized.reason}`);
}

/** The `Data` stream with records appended to it. */
export class DataStore {
	data: Uint8Array | undefined;
	constructor(data: Uint8Array | undefined) {
		this.data = data;
	}
	/** Append bytes and return their offset. */
	add(bytes: Uint8Array): number {
		const at = this.data?.length ?? 0;
		if (at + bytes.length > 0x7fffffff) refuse('resource-limit');
		this.data = this.data ? concatBytes([this.data, bytes]) : bytes;
		return at;
	}
	/** Append a PrcData ([MS-DOC] 2.9.210) and return its offset as an operand. */
	addPrc(grpprl: Uint8Array): number[] {
		if (grpprl.length > MAX_PRC) refuse('formatting-too-large');
		const at = this.add(concatBytes([Uint8Array.of(grpprl.length & 255, grpprl.length >>> 8), grpprl]));
		return [at & 255, (at >>> 8) & 255, (at >>> 16) & 255, at >>> 24];
	}
}

/** Largest cbGrpprl of a PrcData. */
export const MAX_PRC = 0x3fa2;
/** Longest paragraph formatting kept in the formatting page itself. */
const MAX_INLINE = 480;
const MAX_CHPX = 255;

function addDataStream(bytes: Uint8Array, data: Uint8Array): Uint8Array {
	const { nodes, options } = listCompoundFile(wholeSectors(bytes), { strict: true });
	return buildCompoundFile([...nodes, { path: ['Data'], data }], options);
}

/** Character formatting that fits a Chpx, and the records left for the piece's own modifier. */
function splitChpx(grpprl: Uint8Array): { stored: Uint8Array; over: Uint8Array } {
	if (grpprl.length <= MAX_CHPX) return { stored: grpprl, over: new Uint8Array(0) };
	const prls = splitPrls(grpprl);
	let size = 0;
	let n = 0;
	while (n < prls.length && size + prls[n]!.bytes.length <= MAX_CHPX) size += prls[n++]!.bytes.length;
	const over = joinPrls(prls.slice(n));
	if (over.length > MAX_PRC) refuse('formatting-too-large');
	return { stored: joinPrls(prls.slice(0, n)), over };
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

/** The Prc records of the piece table; a piece selects one by index (Prm1, [MS-DOC] 2.9.216). */
export class PrcList {
	bytes: Uint8Array;
	readonly #known = new Map<string, number>();
	#count = 0;
	constructor(bytes: Uint8Array) {
		this.bytes = bytes;
		for (let at = 0; at + 3 <= bytes.length; at += 3 + (bytes[at + 1]! | (bytes[at + 2]! << 8))) this.#count++;
	}
	/** The prm of a piece with this extra formatting. */
	add(grpprl: Uint8Array): number {
		if (grpprl.length === 0) return 0;
		const key = grpprl.join();
		let index = this.#known.get(key);
		if (index === undefined) {
			index = this.#count++;
			if (index > 0x7fff) refuse('resource-limit');
			this.#known.set(key, index);
			this.bytes = concatBytes([this.bytes, Uint8Array.of(1, grpprl.length & 255, grpprl.length >>> 8), grpprl]);
		}
		return (index << 1) | 1;
	}
}

/** Take the closing paragraph mark, which is stored after the content, off the content's pieces. */
function closePart(parts: NewPiece[], unit: number): NewPiece[] {
	const last = parts.pop()!;
	if (last.length > 1) parts.push({ piece: last.piece, length: last.length - 1 });
	return [{ piece: { ...last.piece, fc: last.piece.fc + (last.length - 1) * unit }, length: 1 }];
}

/** Where data appended to the document stream starts. */
export const tailOffset = (ctx: StoryContext): number => ctx.word.length + (ctx.word.length & 1);

/** A block as it is stored: its text at `fc`, the formatting pages for it and the pieces that select it. */
export interface StoredBlock {
	readonly bytes: Uint8Array;
	readonly fcEnd: number;
	readonly unit: number;
	readonly papx: FkpPages;
	readonly chpx: FkpPages;
	readonly pieces: NewPiece[];
}

/** Encode a block for byte `fc` of the document stream. Formatting too large for a page goes to `store` or `prcs`. */
export function storeBlock(block: EditBlock, fc: number, flagsWord: number, store: DataStore, prcs: PrcList): StoredBlock {
	const { bytes, compressed } = encodePieceText(block.text);
	const unit = compressed ? 1 : 2;
	const fcEnd = fc + bytes.length;
	const rows = (items: ReadonlyArray<{ length: number; blob: Uint8Array }>): FkpRow[] => {
		let at = fc;
		return items.map((x) => ({ fcStart: at, fcEnd: (at += x.length * unit), blob: x.blob }));
	};
	const papxRows = rows(block.paragraphs.map((p) => ({
		length: p.length,
		// sprmPHugePapx: too large for a page, so the formatting goes to the Data stream with its style, unless that is the default.
		blob: p.grpprl.length <= MAX_INLINE ? papxBlob(p.istd, p.grpprl)
			: papxBlob(0, prl(0x6646, ...store.addPrc(concatBytes([...(p.istd ? [prl16(0x4600, p.istd)] : []), p.grpprl])))),
	})));
	const runs = mergeRuns(block.runs).map((r) => ({ length: r.length, ...splitChpx(r.grpprl) }));
	const chpxRows = rows(runs.map((r) => ({ length: r.length, blob: chpxBlob(r.stored) })));
	if (bytes.length > 0 && (papxRows.at(-1)?.fcEnd !== fcEnd || chpxRows.at(-1)?.fcEnd !== fcEnd)) refuse('invalid-document');
	const pieces: NewPiece[] = [];
	let at = 0;
	for (const r of runs) {
		const prm = prcs.add(r.over);
		const last = pieces.at(-1);
		if (last?.piece.prm === prm) pieces[pieces.length - 1] = { piece: last.piece, length: last.length + r.length };
		else pieces.push({ piece: { compressed, flagsWord, fc: fc + at * unit, prm }, length: r.length });
		at += r.length;
	}
	return { bytes, fcEnd, unit, papx: buildFkpPages('papx', papxRows), chpx: buildFkpPages('chpx', chpxRows), pieces };
}

/** Append text and formatting pages, and queue the new piece and page tables. */
function appendContent(src: EditSource, content: BlockEdit, updates: TableUpdates, store: DataStore): Uint8Array {
	const { ctx } = src;
	const { start, end } = content;
	const length = content.block.text.length;
	const closing = closingMark(src, content);
	const block = closing ? {
		text: content.block.text + closing.text,
		runs: [...content.block.runs, ...closing.runs],
		paragraphs: [...content.block.paragraphs, ...closing.paragraphs],
	} : content.block;
	const fc = tailOffset(ctx);
	const old = ctx.pieceAt(start) ?? ctx.pieceAt(start - 1) ?? refuse('invalid-document');
	const prcs = new PrcList(ctx.prcBytes);
	// The new piece holds paragraph marks, so fNoParaLast (bit 0) must be clear.
	const { bytes, fcEnd, unit, papx, chpx, pieces: parts } = storeBlock(block, fc, old.flagsWord & ~1, store, prcs);
	const pageBase = Math.ceil(fcEnd / 512);
	const size = length > 0 ? (pageBase + papx.pages.length + chpx.pages.length) * 512 : ctx.word.length;
	const word = new Uint8Array(size);
	word.set(ctx.word);
	if (length > 0) word.set(bytes, fc);
	[...papx.pages, ...chpx.pages].forEach((page, i) => word.set(page, (pageBase + i) * 512));

	const closed = closing ? closePart(parts, unit) : [];
	let pieces = splicePieces(ctx.pieces, start, end, parts);
	if (closing) {
		const cp = ctx.text.length - 1 + length - (end - start);
		pieces = splicePieces(pieces, cp, cp + 1, closed);
	}
	if (pieces.length > ctx.limits.maxPieces || pieces.length === 0) refuse('resource-limit');
	updates.set(33, buildClxBytes(pieces, prcs.bytes));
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

/** The FIB of the AutoText entries of a template must name the same formatting page tables and text end ([MS-DOC] 2.5.2 pnNext). */
function shareWithGlossary(ctx: StoryContext, word: DataView): void {
	const at = word.getUint16(8, true) * 512;
	if (at === 0) return;
	const { fibRgFcLcbOffset, cbMacOffset } = ctx.fib;
	if (at + fibRgFcLcbOffset + 14 * 8 > word.byteLength || word.getUint16(at, true) !== 0xa5ec) refuse('invalid-document');
	for (const offset of [cbMacOffset, ...[12, 12.5, 13, 13.5].map((i) => fibRgFcLcbOffset + i * 8)]) word.setUint32(at + offset, word.getUint32(offset, true), true);
}

/** Limits and properties of smart tags. */
const [TAG_LIMITS, TAG_STORE] = [117, 118];

/** Uses of the lists, stored right after the levels of all lists. */
const LIST_INSTANCES = 74;

/** Store rewritten tables: in place when the size is unchanged and nothing else points there, else at the end. */
function writeTables(ctx: StoryContext, updates: TableUpdates, word: DataView, trailing: ReadonlyMap<number, Uint8Array> = new Map()): Uint8Array {
	const pairs = Array.from({ length: ctx.fib.fibRgFcLcbCount }, (_, i) => ctx.pair(i));
	const glossary = word.getUint16(8, true) !== 0; // pnNext: a second FIB shares the table stream
	const shared = (index: number) => glossary || pairs.some((p, i) => i !== index && !NOT_A_TABLE.has(i) && p.lcb > 0 &&
		p.fc < pairs[index]!.fc + pairs[index]!.lcb && p.fc + p.lcb > pairs[index]!.fc);
	const parts: Uint8Array[] = [];
	const table = ctx.table.slice();
	let end = table.length;
	// Word reads the properties of smart tags right after their limits, whatever the block says.
	const limits = updates.get(TAG_LIMITS), store = pairs[TAG_STORE];
	const tagsMove = !!limits && !!store && (limits.length !== pairs[TAG_LIMITS]!.lcb || (updates.get(TAG_STORE)?.length ?? store.lcb) !== store.lcb || shared(TAG_LIMITS) || shared(TAG_STORE));
	const order = new Map(updates);
	if (tagsMove) for (const [index, bytes] of [[TAG_LIMITS, limits], [TAG_STORE, updates.get(TAG_STORE) ?? ctx.table.slice(store.fc, store.fc + store.lcb)]] as const) {
		order.delete(index);
		order.set(index, bytes);
	}
	for (const [index, bytes] of order) {
		const at = pairs[index]!;
		const slot = ctx.fib.fibRgFcLcbOffset + index * 8;
		if (bytes === null) {
			word.setUint32(slot + 4, 0, true);
			continue;
		}
		const extra = trailing.get(index);
		if (!extra && bytes.length === at.lcb && !shared(index) && !(tagsMove && (index === TAG_LIMITS || index === TAG_STORE))) {
			table.set(bytes, at.fc);
			continue;
		}
		// Word can refuse a file with a gap between the levels of the lists and the instances of lists.
		if (end & 1 && !(index === LIST_INSTANCES && parts.length)) {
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
