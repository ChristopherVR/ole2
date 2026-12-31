/**
 * Character-position bookkeeping for DOC edits: every `(fc, lcb)` pair of the
 * FIB ([MS-DOC] 2.5.6 to 2.5.10) is classified, and every table that stores
 * character positions (CPs) is rewritten for a text change. A populated pair
 * that is not classified refuses the edit, so no table is left silently stale.
 *
 * @module doc-edit-cp
 */
import { refuse } from './doc-edit-error.js';
import { STORY_ORDER } from './doc-story.js';
import type { DocStoryId, StoryContext } from './doc-story.js';

/** A field character added to a story ([MS-DOC] 2.9.88 Fld). */
export interface FieldMark {
	/** Offset in the inserted text. */
	readonly offset: number;
	/** 0x13 begins a field, 0x14 separates code and result, 0x15 ends it. */
	readonly ch: number;
	/** Field type of the begin mark, flags of the end mark. */
	readonly value: number;
}

/** A mark in inserted text with an entry in a table of notes, comments or drawings. */
export interface ReferenceMark {
	/** Offset in the inserted text. */
	readonly offset: number;
	readonly data: Uint8Array;
}

/** One text change in absolute document CPs: `removed` characters at `at` become `inserted` characters. */
export interface CpEdit {
	readonly at: number;
	readonly removed: number;
	readonly inserted: number;
	/** The insertion belongs before whatever starts at `at` (a new paragraph or row), so a bookmark starting there moves. */
	readonly before?: boolean;
	/** Bookmark (index in start order) at `at` that takes in the inserted text although it is empty. */
	readonly growBookmark?: number;
	/** Whole edited paragraphs (absolute, before the edit), marked for rechecking in the proofing tables. */
	/** Empty header or footer story (index in PlcfHdd) that receives the text inserted at `at`. */
	readonly growHeader?: number;
	readonly dirtyStart: number;
	readonly dirtyEnd: number;
	/** The one story the change lies in. */
	readonly story: DocStoryId;
	/** Reference marks in the removed text go together with their table entries (note and comment removal). */
	readonly dropReferences?: boolean;
	/** Field characters in the inserted text, for the story's field table. */
	readonly fieldMarks?: readonly FieldMark[];
	/** Entries for marks in the inserted text, by the FIB index of their table. */
	readonly references?: ReadonlyMap<number, readonly ReferenceMark[]>;
	/** Tables the caller rewrites itself. */
	readonly skip?: ReadonlySet<number>;
}

type Frame = DocStoryId | 'document';

/** CPs of special characters; every entry but the last names a character. */
const CHARACTER_PLCS: ReadonlyMap<number, readonly [Frame, number, 'field' | 'anchor']> = new Map([
	[2, ['main', 2, 'anchor']], [4, ['main', 30, 'anchor']], [46, ['main', 2, 'anchor']],
	[40, ['main', 26, 'anchor']], [41, ['headers', 26, 'anchor']],
	[16, ['main', 2, 'field']], [17, ['headers', 2, 'field']], [18, ['footnotes', 2, 'field']],
	[19, ['comments', 2, 'field']], [48, ['endnotes', 2, 'field']], [57, ['textboxes', 2, 'field']],
	[59, ['headerTextboxes', 2, 'field']],
] as const);

/** Starts of the AutoText entries of a template. */
const AUTOTEXT = 10;

/** CPs that partition a story into sections, notes, header stories or text boxes. The flag allows empty items. */
const PARTITION_PLCS: ReadonlyMap<number, readonly [Frame, number, boolean]> = new Map([
	[6, ['main', 12, false]], [3, ['footnotes', 0, false]], [5, ['comments', 0, false]], [47, ['endnotes', 0, false]],
	[AUTOTEXT, ['main', 0, false]],
	[11, ['headers', 0, true]], [54, ['main', 12, false]],
	[56, ['textboxes', 22, false]], [58, ['headerTextboxes', 22, false]],
	[75, ['textboxes', 6, false]], [76, ['headerTextboxes', 6, false]],
] as const);

/** Bookmark pairs: start index, limit index, start data size, limit data size. */
export const BOOKMARK_PLCS: ReadonlyArray<readonly [number, number, number, number]> = [
	[22, 23, 4, 0], [42, 43, 4, 0], [115, 117, 6, 4], [121, 122, 6, 4], [124, 125, 4, 0], [138, 139, 10, 8], [142, 143, 6, 0],
];

/** Comment ranges lie in the main story, and so does the end of their tables. */
const COMMENT_RANGES = 42;

/** Proofing state per text range (spelling, grammar, language detection, smart tags): SPLS values. */
export const PROOFING_PLCS = [55, 90, 98, 132] as const;
const SPLF_DIRTY = 3;

/** Grammar cookies: positions only, duplicates allowed. */
export const COOKIE_PLCS: ReadonlyMap<number, number> = new Map([[101, 16], [116, 10]]);

const SUMMARY_PLC = 89;
const SELECTION = 30;
const TABLE_CHARACTER_CACHE = 93;
const TEXT_SERVICES = 110;

/**
 * Pairs that [MS-DOC] reserves: their size "MUST be 0, and MUST be ignored". A writer that sets one anyway leaves
 * something no reader may use; Word 16 drops it on saving or does not open the file at all.
 */
const RESERVED = [7, 14, 20, 25, 26, 34, 35, 38, 39, 45, 49, 69, 108, 131, 145, 164, 165, 166, 167, 168, 169, 170, 171, 172, 173, 174, 175, 176, 177, 178, 179, 180];

/** Deprecated layout, numbering, author-filter and undo caches ("SHOULD be ignored"): unlinked by a text change. */
const CACHES = new Set([
	8, 63, 64, 65, 66, 67, 68, 77, 78, 79, 80, 81, 82, 86, 88, 92, 102, 103, 104, 105, 106, 107, 119,
	128, 129, 130, 133, 134, 135, 146, 147, 148, 149, 150, 151, 152, 153, 154, 155, 156, 157, 158, 159, 160, 161, 162, 163,
	...RESERVED,
]);

/** Tables without character positions, tables handled by their owner (CLX, PlcBte), and pairs the format ignores. */
const INDEPENDENT = new Set([
	0, 1, 9, 12, 13, 15, 21, 24, 27, 28, 29, 31, 32, 33, 36, 37, 44, 50, 51, 52, 53, 60, 61, 62, 70, 71, 72, 73, 74, 83, 84, 85,
	87, 91, 94, 95, 96, 97, 99, 100, 109, 111, 112, 113, 114, 118, 120, 123, 126, 127, 136, 137, 140, 141, 144, 181, 182,
]);

/** Pairs whose fields are not pointers to a table ([MS-DOC]: undefined, ignored, or a timestamp). */
export const NOT_A_TABLE: ReadonlySet<number> = new Set([0, 87, 95, 181, 182]);

interface RawPlc {
	cps: number[];
	data: Uint8Array[];
}

function readPlc(ctx: StoryContext, index: number, size: number): RawPlc | undefined {
	const at = ctx.pair(index);
	if (at.lcb === 0) return undefined;
	if (at.lcb < 4 || at.fc > ctx.table.length - at.lcb || (at.lcb - 4) % (4 + size)) refuse(`invalid-table-${index}`);
	const n = (at.lcb - 4) / (4 + size);
	if (n > ctx.limits.maxEntries) refuse('resource-limit');
	const view = new DataView(ctx.table.buffer, ctx.table.byteOffset + at.fc, at.lcb);
	const cps = Array.from({ length: n + 1 }, (_, i) => view.getInt32(i * 4, true));
	const start = at.fc + (n + 1) * 4;
	return { cps, data: Array.from({ length: n }, (_, i) => ctx.table.slice(start + i * size, start + (i + 1) * size)) };
}

function writePlc(plc: RawPlc, size: number): Uint8Array {
	const out = new Uint8Array(plc.cps.length * 4 + plc.data.length * size);
	const view = new DataView(out.buffer);
	plc.cps.forEach((cp, i) => view.setInt32(i * 4, cp, true));
	plc.data.forEach((d, i) => out.set(d, plc.cps.length * 4 + i * size));
	return out;
}

/** The edit relative to a table's frame, or undefined when the table lies in another story. */
function relative(ctx: StoryContext, frame: Frame, edit: CpEdit): CpEdit | undefined {
	if (frame === 'document') return edit;
	if (frame !== edit.story) return undefined;
	return { ...edit, at: edit.at - ctx.extents[frame].start };
}

/** Shift an ignored final CP without letting it overflow or fall below its predecessor. */
function shiftLast(cp: number, edit: CpEdit, floor: number): number {
	const moved = cp >= edit.at + edit.removed ? cp + edit.inserted - edit.removed : cp;
	return Math.max(moved > 0x7fffffff ? cp : moved, floor);
}

function mapCharacters(plc: RawPlc, e: CpEdit, kind: 'field' | 'anchor'): RawPlc {
	const out: RawPlc = { cps: [], data: [] };
	const delta = e.inserted - e.removed;
	for (let i = 0; i < plc.data.length; i++) {
		const cp = plc.cps[i]!;
		if (cp >= e.at && cp < e.at + e.removed) {
			if (kind === 'anchor' && !e.dropReferences) refuse('reference-mark');
			continue;
		}
		out.cps.push(cp < e.at ? cp : cp + delta);
		out.data.push(plc.data[i]!);
	}
	out.cps.push(shiftLast(plc.cps.at(-1)!, e, (out.cps.at(-1) ?? -1) + 1));
	return out;
}

/** Put new field characters in a field table and renew the nesting flag of every field. */
function addFieldMarks(plc: RawPlc | undefined, e: CpEdit, length: number): RawPlc {
	const marks = (plc?.data ?? []).map((data, i) => ({ cp: plc!.cps[i]!, data }));
	const at = marks.findIndex((m) => m.cp >= e.at);
	marks.splice(at < 0 ? marks.length : at, 0, ...e.fieldMarks!.map((m) => ({ cp: e.at + m.offset, data: Uint8Array.of(m.ch, m.value) })));
	let depth = 0;
	for (const m of marks) {
		const ch = m.data[0]! & 0x1f;
		if (ch === 0x13) depth++;
		if (ch !== 0x15) continue;
		if (depth > 0) depth--;
		m.data = Uint8Array.of(m.data[0]!, depth ? m.data[1]! | 0x40 : m.data[1]! & ~0x40);
	}
	return {
		cps: [...marks.map((m) => m.cp), Math.max(plc?.cps.at(-1) ?? length + e.inserted - e.removed, (marks.at(-1)?.cp ?? -1) + 1)],
		data: marks.map((m) => m.data),
	};
}

/** Put entries for new marks in a table of notes, comments or drawings. */
function addReferences(plc: RawPlc | undefined, e: CpEdit, added: readonly ReferenceMark[], length: number): RawPlc {
	const cps = plc?.cps.slice(0, -1) ?? [], at = cps.filter((cp) => cp < e.at).length;
	const last = plc?.cps.at(-1) ?? length + e.inserted - e.removed + 2;
	return {
		cps: [...cps.slice(0, at), ...added.map((r) => e.at + r.offset), ...cps.slice(at), last],
		data: [...(plc?.data ?? []).slice(0, at), ...added.map((r) => r.data), ...(plc?.data ?? []).slice(at)],
	};
}

function mapBoundary(cp: number, e: CpEdit): number {
	if (cp <= e.at) return cp;
	return cp >= e.at + e.removed ? cp + e.inserted - e.removed : e.at + e.inserted;
}

function mapPartition(plc: RawPlc, e: CpEdit, allowEmpty: boolean, grow = Infinity): RawPlc {
	const n = plc.data.length || plc.cps.length - 1;
	const cps = plc.cps.map((cp, i) => {
		if (cp > e.at && cp < e.at + e.removed) refuse('spans-containers');
		if (i === n) return shiftLast(cp, e, 0);
		return cp === e.at && i > grow ? cp + e.inserted : mapBoundary(cp, e);
	});
	for (let i = 1; i < n; i++) {
		if (cps[i]! < cps[i - 1]! || (!allowEmpty && cps[i] === cps[i - 1])) refuse('empty-container');
	}
	return { cps, data: plc.data };
}

/** Rewrite a bookmark pair. Limits are kept sorted, so the start records' limit indexes are renumbered. */
function mapBookmarks(starts: RawPlc, limits: RawPlc, e: CpEdit, index: number, startSize: number, limitSize: number): [RawPlc, RawPlc] {
	const n = starts.data.length;
	// FBKF, FBKFD and FBKLD link with 16-bit indexes; BKF, BKFD and BKLD with 32-bit ones.
	const width = startSize === 10 || (startSize === 6 && limitSize === 0) ? 4 : 2;
	const get = (d: Uint8Array) => {
		const v = new DataView(d.buffer, d.byteOffset, d.byteLength);
		return width === 4 ? v.getUint32(0, true) : v.getUint16(0, true);
	};
	const put = (d: Uint8Array, value: number) => {
		const copy = d.slice();
		const v = new DataView(copy.buffer);
		if (width === 4) v.setUint32(0, value, true);
		else v.setUint16(0, value, true);
		return copy;
	};
	const limitCount = limits.cps.length - 1;
	const delta = e.inserted - e.removed;
	const end = e.at + e.removed;
	// Files of other programs let two starts share a limit; each gets its own here.
	const items = starts.data.map((d, i) => {
		const at = get(d);
		if (limitCount !== n || at >= limitCount) refuse(`invalid-table-${index}`);
		const s = starts.cps[i]!;
		const l = limits.cps[at]!;
		if (l < s) refuse(`invalid-table-${index}`);
		// Text put before a paragraph stays outside a bookmark that starts there; other insertions extend it.
		const moves = e.before === true && e.removed === 0 && s === e.at;
		const start = s < e.at || (s === e.at && !moves) ? s : s >= end ? s + delta : e.at + e.inserted;
		const grown = index === 22 && e.growBookmark === i && l === e.at;
		const limit = grown ? l + delta : l >= end && l > e.at ? l + delta : l < e.at ? l : Math.max(start, e.at);
		return { start, limit, startData: d, limitData: limits.data[at], order: at };
	});
	const sorted = items.map((item, i) => ({ item, i })).sort((a, b) => a.item.limit - b.item.limit || a.item.order - b.item.order);
	const place = new Map(sorted.map(({ i }, k) => [i, k]));
	return [
		{ cps: [...items.map((x) => x.start), Math.max(starts.cps.at(-1)! + delta, items.at(-1)?.start ?? 0)], data: items.map((x, i) => put(x.startData, place.get(i)!)) },
		{
			cps: [...sorted.map((x) => x.item.limit), Math.max(limits.cps.at(-1)! + delta, sorted.at(-1)?.item.limit ?? 0)],
			data: limitSize ? sorted.map((x) => put(x.item.limitData!, x.i)) : [],
		},
	];
}

/** Text ranges with a state: the edited paragraphs become one dirty range, the rest moves. */
function mapProofing(plc: RawPlc, e: CpEdit): RawPlc {
	const delta = e.inserted - e.removed;
	const from = e.dirtyStart;
	const to = e.dirtyEnd;
	const last = plc.cps.at(-1)!;
	const cps: number[] = [];
	const data: Uint8Array[] = [];
	const add = (cp: number, d: Uint8Array) => {
		cps.push(cp);
		data.push(d);
	};
	let resume: Uint8Array | undefined;
	plc.data.forEach((d, i) => {
		const cp = plc.cps[i]!;
		if (cp < from) add(cp, d);
		if (cp <= to) resume = d;
	});
	if (to + delta > from) add(from, Uint8Array.of(SPLF_DIRTY, 0));
	if (resume && last > to && !plc.cps.slice(0, -1).includes(to)) add(to + delta, resume);
	plc.data.forEach((d, i) => {
		if (plc.cps[i]! >= to) add(plc.cps[i]! + delta, d);
	});
	const end = last >= to ? last + delta : Math.max(last, to + delta);
	cps.push(Math.max(end, cps.at(-1) ?? 0));
	return { cps, data };
}

function mapSummary(plc: RawPlc, e: CpEdit): RawPlc {
	const cps = plc.cps.map((cp) => mapBoundary(cp, e));
	const out: RawPlc = { cps: [], data: [] };
	plc.data.forEach((d, i) => {
		if (cps[i + 1]! <= cps[i]!) return;
		out.cps.push(cps[i]!);
		out.data.push(d);
	});
	out.cps.push(cps.at(-1)!);
	return out;
}

/** Last selection: moved with the text, dropped when the edit touches it. */
function mapSelection(ctx: StoryContext, e: CpEdit): Uint8Array | null {
	const at = ctx.pair(SELECTION);
	if (at.lcb !== 36 || at.fc > ctx.table.length - 36) return null;
	const out = ctx.table.slice(at.fc, at.fc + 36);
	const view = new DataView(out.buffer);
	const first = view.getInt32(4, true);
	const limit = view.getInt32(8, true);
	if (limit >= e.at && first <= e.at + e.removed) return null;
	if (first > e.at) for (const field of [4, 8, 20, 28]) view.setInt32(field, view.getInt32(field, true) + e.inserted - e.removed, true);
	return out;
}

/** What an input method knows of text it wrote ([MS-DOC] Plcfuim). It goes when its text changes. */
function mapTextServices(plc: RawPlc, e: CpEdit): RawPlc | undefined {
	const kept = plc.data.map((data, i) => ({ data, cp: plc.cps[i]! })).filter(({ data, cp }) => {
		const length = new DataView(data.buffer, data.byteOffset, data.byteLength).getInt32(8, true);
		return cp >= e.at + e.removed || cp + length <= e.at;
	});
	return kept.length ? { data: kept.map((k) => k.data), cps: [...kept.map((k) => shiftLast(k.cp, e, 0)), shiftLast(plc.cps.at(-1)!, e, 0)] } : undefined;
}

/** The cache of table characters, written in its "undefined" form ([MS-DOC] 2.8.29). */
function undefinedTableCache(mainLength: number): Uint8Array {
	const out = new Uint8Array(20);
	const view = new DataView(out.buffer);
	view.setInt32(4, mainLength, true);
	view.setInt32(8, mainLength + 2, true);
	out[16] = 1;
	return out;
}

/** Caches and undo data that nothing needs, some of it stored in the document stream ([MS-DOC] 2.5.6 to 2.5.8). */
export const isDiscardable = (index: number): boolean => CACHES.has(index);

/** Rewritten table bytes by FIB pair index; `null` unlinks a stale cache. */
export type TableUpdates = Map<number, Uint8Array | null>;

/** Refuse when a populated table is of a kind the edit engine does not know. */
export function assertKnownTables(ctx: StoryContext): void {
	for (const index of unknownTables(ctx)) refuse(`unknown-table-${index}`);
}

/** Pairs of a later version than [MS-DOC] describes, and AutoText entries of a file that has none. */
export function unknownTables(ctx: StoryContext): number[] {
	const out: number[] = [];
	const bookmarks = new Set(BOOKMARK_PLCS.flatMap((b) => [b[0], b[1]]));
	for (let i = 0; i < ctx.fib.fibRgFcLcbCount; i++) {
		if (i === AUTOTEXT && ctx.pair(i).lcb && !(ctx.fib.flags1 & 2)) { out.push(i); continue; } // only for fGlsy
		if (ctx.pair(i).lcb === 0 || INDEPENDENT.has(i) || CACHES.has(i) || CHARACTER_PLCS.has(i) || PARTITION_PLCS.has(i) ||
			bookmarks.has(i) || COOKIE_PLCS.has(i) || (PROOFING_PLCS as readonly number[]).includes(i) ||
			i === SUMMARY_PLC || i === SELECTION || i === TABLE_CHARACTER_CACHE || i === TEXT_SERVICES) continue;
		out.push(i);
	}
	return out;
}

/** Rewrite every position table for text changes that apply one after the other. */
export function shiftCpTables(ctx: StoryContext, edits: readonly CpEdit[]): TableUpdates {
	if (edits.length) assertKnownTables(ctx);
	const all: TableUpdates = new Map();
	let current = ctx;
	edits.forEach((edit, i) => {
		for (const [index, bytes] of shiftOnce(current, edit)) all.set(index, bytes);
		if (i + 1 < edits.length) current = withTables(ctx, all, edits.slice(0, i + 1));
	});
	return all;
}

/** `ctx` as it is after the first changes: rewritten tables and story lengths. */
function withTables(ctx: StoryContext, updates: TableUpdates, done: readonly CpEdit[]): StoryContext {
	const places = new Map<number, { fc: number; lcb: number }>();
	let end = ctx.table.length;
	for (const [index, bytes] of updates) {
		places.set(index, { fc: end, lcb: bytes?.length ?? 0 });
		end += bytes?.length ?? 0;
	}
	const table = new Uint8Array(end);
	table.set(ctx.table);
	for (const [index, bytes] of updates) if (bytes) table.set(bytes, places.get(index)!.fc);
	const lengths = new Map<DocStoryId, number>();
	for (const e of done) lengths.set(e.story, (lengths.get(e.story) ?? 0) + e.inserted - e.removed);
	const extents = { ...ctx.extents };
	let start = 0;
	for (const id of STORY_ORDER) {
		extents[id] = { start, length: ctx.extents[id].length + (lengths.get(id) ?? 0) };
		start += extents[id].length;
	}
	return { ...ctx, table, extents, pair: (index) => places.get(index) ?? ctx.pair(index) };
}

function shiftOnce(ctx: StoryContext, edit: CpEdit): TableUpdates {
	const out: TableUpdates = new Map();
	for (const [index, [frame, size, kind]] of CHARACTER_PLCS) {
		if (edit.skip?.has(index)) continue;
		const e = relative(ctx, frame, edit);
		const plc = e && readPlc(ctx, index, size);
		const added = kind === 'anchor' && e ? e.references?.get(index) : undefined;
		if (added?.length) out.set(index, writePlc(addReferences(plc && mapCharacters(plc, e!, kind), e!, added, ctx.extents[edit.story].length), size));
		else if (e?.fieldMarks && kind === 'field') out.set(index, writePlc(addFieldMarks(plc && mapCharacters(plc, e, kind), e, ctx.extents[edit.story].length), size));
		else if (plc) out.set(index, writePlc(mapCharacters(plc, e!, kind), size));
	}
	for (const [index, [frame, size, allowEmpty]] of PARTITION_PLCS) {
		if (edit.skip?.has(index)) continue;
		const e = relative(ctx, frame, edit);
		const plc = e && readPlc(ctx, index, size);
		if (plc) out.set(index, writePlc(mapPartition(plc, e!, allowEmpty, index === 11 ? e!.growHeader : undefined), size));
	}
	for (const [startIndex, limitIndex, startSize, limitSize] of BOOKMARK_PLCS) {
		if (startIndex === COMMENT_RANGES && edit.story !== 'main') continue;
		const starts = readPlc(ctx, startIndex, startSize);
		const limits = readPlc(ctx, limitIndex, limitSize);
		if (!starts && !limits) continue;
		if (!starts || !limits) refuse(`invalid-table-${startIndex}`);
		const [s, l] = mapBookmarks(starts, limits, edit, startIndex, startSize, limitSize);
		out.set(startIndex, writePlc(s, startSize));
		out.set(limitIndex, writePlc(l, limitSize));
	}
	for (const index of PROOFING_PLCS) {
		const plc = readPlc(ctx, index, 2);
		if (plc) out.set(index, writePlc(mapProofing(plc, edit), 2));
	}
	for (const [index, size] of COOKIE_PLCS) {
		const plc = readPlc(ctx, index, size);
		if (plc) out.set(index, writePlc({ data: plc.data, cps: plc.cps.map((cp) => mapBoundary(cp, edit)) }, size));
	}
	const summary = readPlc(ctx, SUMMARY_PLC, 4);
	if (summary) out.set(SUMMARY_PLC, writePlc(mapSummary(summary, edit), 4));
	const services = readPlc(ctx, TEXT_SERVICES, 20);
	if (services) {
		const mapped = mapTextServices(services, edit);
		out.set(TEXT_SERVICES, mapped ? writePlc(mapped, 20) : null);
	}
	if (ctx.pair(SELECTION).lcb) out.set(SELECTION, mapSelection(ctx, edit));
	if (ctx.pair(TABLE_CHARACTER_CACHE).lcb) {
		const main = ctx.extents.main.length + (edit.story === 'main' ? edit.inserted - edit.removed : 0);
		out.set(TABLE_CHARACTER_CACHE, undefinedTableCache(main));
	}
	for (const index of CACHES) if (ctx.pair(index).lcb) out.set(index, null);
	return out;
}

/**
 * Absolute CPs of characters that terminate a section, note, header story,
 * comment or text box and must survive (`marks`), and those among them that
 * form an extra empty paragraph after the content (`guards`).
 */
export function containerMarks(ctx: StoryContext): { marks: ReadonlySet<number>; guards: ReadonlySet<number> } {
	const out = new Set<number>();
	const guards = new Set<number>();
	for (const story of ctx.stories) {
		out.add(story.cpEnd - 1);
		if (story.story !== 'main') guards.add(story.cpEnd - 1);
	}
	for (const [index, [frame, size]] of PARTITION_PLCS) {
		if (frame === 'document') continue;
		const extent = ctx.extents[frame];
		const plc = extent.length ? readPlc(ctx, index, size) : undefined;
		for (const [i, cp] of (plc?.cps ?? []).entries()) {
			if (cp <= 0 || cp > extent.length) continue;
			out.add(extent.start + cp - 1);
			// Header stories and text boxes end with an extra empty paragraph, so the mark before it stays too.
			// Behind a table, and in a story of one paragraph, there is none.
			if (cp > 1 && cp - (plc!.cps[i - 1] ?? 0) !== 1 && ctx.text[extent.start + cp - 2] === '\r' && (index === 11 || index === 56 || index === 58)) {
				out.add(extent.start + cp - 2);
				guards.add(extent.start + cp - 1);
			}
		}
	}
	return { marks: out, guards };
}
