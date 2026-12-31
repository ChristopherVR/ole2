/**
 * Create and delete footnotes, endnotes and comments. Each has a reference
 * mark in the main story, an entry in a reference table, and its own
 * paragraphs in another story ([MS-DOC] 2.3.2, 2.3.4, 2.3.5, 2.8.7, 2.8.8,
 * 2.9.4 to 2.9.7).
 *
 * @module doc-edit-notes
 */
import type { FieldMark, TableUpdates } from './doc-edit-cp.js';
import { DocEditRefusal, refuse } from './doc-edit-error.js';
import { editableText, moveOf, neighbourFormatting, replaceText, storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { joinBlocks } from './doc-edit-parts.js';
import { concatBytes, filterPrls, prl, prl16 } from './doc-edit-prl.js';
import { paragraphAt, readBlock, writeEdit } from './doc-edit-source.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';
import { addBuiltInStyle } from './doc-edit-styles.js';
import { chain } from './doc-edit-text.js';
import type { DocStoryId } from './doc-story.js';

export type NoteKind = 'footnotes' | 'endnotes' | 'comments';

interface NoteLayout {
	/** FIB pairs: reference table, text table, fields of the story. */
	readonly refs: number;
	readonly text: number;
	readonly fields: number;
	/** Bytes per reference. */
	readonly size: number;
	/** Style identifiers of the note text and of the reference mark. */
	readonly textSti: number;
	readonly markSti: number;
	/** Automatic number or comment mark. */
	readonly mark: string;
}

export const LAYOUT: Readonly<Record<NoteKind, NoteLayout>> = {
	footnotes: { refs: 2, text: 3, fields: 18, size: 2, textSti: 29, markSti: 38, mark: '\u0002' },
	endnotes: { refs: 46, text: 47, fields: 48, size: 2, textSti: 43, markSti: 42, mark: '\u0002' },
	comments: { refs: 4, text: 5, fields: 19, size: 30, textSti: 30, markSti: 39, mark: '\u0005' },
};

export const OWNERS = 36;
const TAGS = 37;
const TAG_STARTS = 42;
const TAG_LIMITS = 43;
export const EXTRA = 112;
export const EXTRA_SIZE = 18;

export interface Plc {
	cps: number[];
	data: Uint8Array[];
}

export function readPlc(src: EditSource, index: number, size: number): Plc {
	const { ctx } = src;
	const plc = ctx.plc(index, size);
	if (!plc) return ctx.pair(index).lcb ? refuse(`invalid-table-${index}`) : { cps: [], data: [] };
	return { cps: plc.cps.slice(), data: plc.cps.slice(1).map((_, i) => ctx.table.slice(plc.dataAt(i), plc.dataAt(i) + size)) };
}

export function writePlc(plc: Plc): Uint8Array {
	const cps = new Uint8Array(plc.cps.length * 4);
	plc.cps.forEach((cp, i) => new DataView(cps.buffer).setInt32(i * 4, cp, true));
	return concatBytes([cps, ...plc.data]);
}

const u16 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255);
const u32 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255);
const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** Characters in all stories, without the mark that closes the document. */
export const documentLength = (src: EditSource) => Object.values(src.ctx.extents).reduce((n, e) => n + e.length, 0);

function styleOf(src: EditSource, sti: number, type: 'paragraph' | 'character'): number | undefined {
	return src.formatting.styles.find((s) => s?.sti === sti && s.type === type)?.istd;
}

/** Add the built-in styles of the note text and its mark when the document has none, as Word does. */
function addNoteStyles(src: EditSource, kind: NoteKind): EditOutcome {
	const { textSti, markSti } = LAYOUT[kind];
	const missing = [...(styleOf(src, markSti, 'character') === undefined ? [markSti] : []), ...(styleOf(src, textSti, 'paragraph') === undefined ? [textSti] : [])];
	try {
		if (missing.length) return chain(src, missing.map((sti) => (s) => addBuiltInStyle(s, sti)));
	} catch (error) {
		// A style sheet that takes no more styles: the note looks like the default paragraph, with a raised mark.
		if (!(error instanceof DocEditRefusal)) throw error;
	}
	return { bytes: src.bytes, text: src.ctx.text, moves: [] };
}

/** Character formatting of a reference mark: its style (or superscript) and the special-character flag. */
function markFormatting(src: EditSource, kind: NoteKind): Uint8Array {
	const istd = styleOf(src, LAYOUT[kind].markSti, 'character');
	const look = istd !== undefined ? prl16(0x4a30, istd) : kind === 'comments' ? new Uint8Array(0) : prl(0x2a48, 1);
	return concatBytes([look, prl(0x0855, 1)]);
}

/** The mark that closes the whole document when other stories follow the main one: a copy of the last main mark. */
export function closingParagraph(src: EditSource): EditBlock {
	const from = readBlock(src, src.paragraphs.at(-1)!.cpStart, src.ctx.extents.main.length);
	return { text: '\r', runs: [{ length: 1, grpprl: from.runs.at(-1)!.grpprl }], paragraphs: [{ ...from.paragraphs.at(-1)!, length: 1 }] };
}

/** Text of a note or comment, with its mark and the fields in it. */
export interface StoryItem {
	readonly block: EditBlock;
	readonly fieldMarks?: readonly FieldMark[];
}

/** Put a new note's paragraphs at item `index` of its story, creating the story when it is empty. */
function insertStoryText(src: EditSource, kind: NoteKind, index: number, value: string, mark?: string): EditOutcome {
	const layout = LAYOUT[kind];
	const lead = kind === 'comments' ? layout.mark : `${mark ?? layout.mark} `;
	const size = (mark ?? layout.mark).length;
	const note = `${lead}${value}\r`;
	const istd = styleOf(src, layout.textSti, 'paragraph') ?? 0;
	const plain = new Uint8Array(0);
	return insertStoryItems(src, kind, index, [{ block: {
		text: note,
		runs: [{ length: size, grpprl: mark === undefined ? markFormatting(src, kind) : typedMarkFormatting(src, kind) }, { length: note.length - size, grpprl: plain }],
		paragraphs: note.split('\r').slice(0, -1).map((line) => ({ length: line.length + 1, istd, grpprl: plain })),
	} }]);
}

/** Put the texts of notes that follow each other at item `index` of their story, creating the story when it is empty. */
export function insertStoryItems(src: EditSource, kind: NoteKind, index: number, items: readonly StoryItem[]): EditOutcome {
	const { ctx } = src;
	const layout = LAYOUT[kind];
	const extent = ctx.extents[kind];
	const first = extent.length === 0;
	const starts: number[] = [], fieldMarks: FieldMark[] = [];
	let length = 0;
	for (const { block, fieldMarks: marks = [] } of items) {
		starts.push(length);
		fieldMarks.push(...marks.map((m) => ({ ...m, offset: m.offset + length })));
		length += block.text.length;
	}
	const blocks = items.map((x) => x.block);
	let texts = readPlc(src, layout.text, 0);
	let inserted = length;
	if (first) {
		// Every such story ends with an extra empty paragraph.
		blocks.push({ text: '\r', runs: [{ length: 1, grpprl: new Uint8Array(0) }], paragraphs: [{ length: 1, istd: 0, grpprl: new Uint8Array(0) }] });
		inserted++;
		texts = { cps: [...starts, length, length + 3], data: [] };
		// The first story after the main one also needs the mark that closes the whole document.
		if (documentLength(src) === ctx.extents.main.length) blocks.push(closingParagraph(src));
	} else {
		const at = texts.cps[index] ?? refuse(`invalid-table-${layout.text}`);
		texts.cps = [...texts.cps.slice(0, index), ...starts.map((x) => x + at), ...texts.cps.slice(index).map((cp) => cp + length)];
		if (at >= extent.length) refuse(`invalid-table-${layout.text}`);
	}
	const block = joinBlocks(blocks);
	const at = extent.start + (first ? 0 : texts.cps[index]!);
	const change = { at, removed: 0, inserted, story: kind as DocStoryId, before: true, dirtyStart: at, dirtyEnd: at, skip: new Set([layout.text]), ...(fieldMarks.length ? { fieldMarks } : {}) };
	return {
		bytes: writeEdit(src, { content: { start: at, end: at, block }, change, tables: new Map([[layout.text, writePlc(texts)]]) }),
		text: ctx.text.slice(0, at) + block.text + ctx.text.slice(at),
		moves: [moveOf(src, at, 0, block.text.length, true)],
	};
}

/** Characters of a mark the author typed: what the note text repeats at its start. */
export function customMark(src: EditSource, kind: 'footnotes' | 'endnotes', index: number): string | undefined {
	const note = src.structure[kind][index];
	if (!note || note.autoNumbered) return undefined;
	const lead = /^[^\s\u0000-\u001f]*/u.exec(note.range.text)![0];
	return lead && src.ctx.text.startsWith(lead, note.refCp) ? lead : src.ctx.text[note.refCp];
}

const checkedMark = (mark: unknown): string =>
	typeof mark === 'string' && /^[^\s\u0000-\u001f]{1,10}$/u.test(mark) ? mark : refuse('invalid-note-mark');

/** Change a typed mark in the text and in the note. */
export function setCustomMark(src: EditSource, kind: 'footnotes' | 'endnotes', index: number, value: unknown): EditOutcome {
	const next = checkedMark(value);
	const old = customMark(src, kind, index) ?? refuse('automatic-note-mark');
	const { refCp, range } = src.structure[kind][index]!;
	const layout = LAYOUT[kind];
	const refs = readPlc(src, layout.refs, layout.size);
	const by = next.length - old.length;
	const tables: TableUpdates = new Map([[layout.refs, writePlc({ ...refs, cps: refs.cps.map((cp, i) => (i > index ? cp + by : cp)) })]]);
	return chain(src, [
		...(src.ctx.text.startsWith(old, range.cpStart) ? [(s: EditSource) => replaceText(s, range.cpStart, range.cpStart + old.length, next)] : []),
		(s) => {
			const outcome = replaceText(s, refCp, refCp + old.length, next, { reference: typedMarkFormatting(s, kind), dropReferences: true, tables });
			// Handles find the note by the first character of its mark, which stays.
			return { ...outcome, moves: outcome.moves.map((m) => ({ ...m, at: m.at + 1, removed: m.removed - 1, inserted: m.inserted - 1 })) };
		},
	]);
}

/** Typed marks look like automatic ones but are ordinary characters. */
const typedMarkFormatting = (src: EditSource, kind: NoteKind): Uint8Array => filterPrls(markFormatting(src, kind), (op) => op !== 0x0855);

/** Add the reference mark at main-story CP `at` with its table entry. */
function insertReference(src: EditSource, kind: NoteKind, index: number, at: number, data: Uint8Array, mark?: string): EditOutcome {
	const layout = LAYOUT[kind];
	const text = mark ?? layout.mark;
	const refs = readPlc(src, layout.refs, layout.size);
	const end = refs.cps.at(-1) ?? documentLength(src) + 1;
	const starts = refs.cps.slice(0, -1);
	const plc: Plc = {
		cps: [...starts.slice(0, index), at, ...starts.slice(index).map((cp) => cp + text.length), end + text.length],
		data: [...refs.data.slice(0, index), data, ...refs.data.slice(index)],
	};
	// Like in Word, the mark also has the direct formatting of the text it stands in.
	const p = paragraphAt(src, at);
	const around = filterPrls(neighbourFormatting(readBlock(src, p.cpStart, p.cpEnd), at - p.cpStart, at - p.cpStart), (op) => op !== 0x4a30);
	const reference = concatBytes([around, mark === undefined ? markFormatting(src, kind) : typedMarkFormatting(src, kind)]);
	return replaceText(src, at, at, text, { reference, tables: new Map([[layout.refs, writePlc(plc)]]) });
}

/** Where a new reference at `at` belongs among the existing ones. */
function referenceIndex(src: EditSource, kind: NoteKind, at: number): number {
	const layout = LAYOUT[kind];
	if (storyAt(src, at, at) !== 'main') refuse('note-outside-main-text');
	const refs = readPlc(src, layout.refs, layout.size);
	return refs.cps.slice(0, -1).filter((cp) => cp < at).length;
}

export function addNote(src: EditSource, kind: 'footnotes' | 'endnotes', at: number, value: unknown, mark?: string): { index: number; outcome: EditOutcome } {
	const text = editableText(value);
	if (mark !== undefined) checkedMark(mark);
	const index = referenceIndex(src, kind, at);
	return {
		index,
		outcome: chain(src, [(s) => addNoteStyles(s, kind), (s) => insertStoryText(s, kind, index, text, mark), (s) => insertReference(s, kind, index, at, u16(mark === undefined ? 1 : 0), mark)]),
	};
}

export interface NewCommentOptions {
	author?: string | undefined;
	/** At most nine characters. */
	initials?: string | undefined;
	/** Local time, `YYYY-MM-DDTHH:MM`; seconds are not stored. */
	date?: string | undefined;
}

/** A date as DTTM ([MS-DOC] 2.9.62); 0 when there is none. */
export function shortDate(value: string | undefined): number {
	if (value === undefined) return 0;
	const m = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)/u.exec(value);
	if (!m) return refuse('invalid-date');
	const [year, month, day, hour, minute] = m.slice(1).map(Number) as [number, number, number, number, number];
	const date = new Date(Date.UTC(year, month - 1, day));
	if (year < 1900 || year > 2411 || date.getUTCMonth() !== month - 1 || hour > 23 || minute > 59) return refuse('invalid-date');
	return (minute | (hour << 6) | (day << 11) | (month << 16) | ((year - 1900) << 20) | (date.getUTCDay() << 29)) >>> 0;
}

const shortText = (value: unknown, max: number): string =>
	typeof value === 'string' && value.length <= max && !/[\u0000-\u001f]/u.test(value) ? value : refuse('invalid-comment-author');

const utf16 = (s: string) => concatBytes([...Array(s.length).keys()].map((i) => u16(s.charCodeAt(i))));

/** Names of those who made the comments. */
export function readOwners({ ctx }: EditSource): { names: string[]; bytes: Uint8Array } {
	const { fc, lcb } = ctx.pair(OWNERS);
	const bytes = ctx.table.slice(fc, fc + lcb), names: string[] = [];
	for (let at = 0; at + 2 <= bytes.length;) {
		const cch = view(bytes).getUint16(at, true);
		if (at + 2 + cch * 2 > bytes.length) return refuse(`invalid-table-${OWNERS}`);
		names.push([...Array(cch).keys()].map((i) => String.fromCharCode(view(bytes).getUint16(at + 2 + i * 2, true))).join(''));
		at += 2 + cch * 2;
	}
	return { names, bytes };
}

export const ownerEntry = (name: string): Uint8Array => concatBytes([u16(name.length), utf16(name)]);

/** Comment ranges: annotation bookmarks linked to comments by a tag. */
export interface Tagged {
	start: number;
	limit: number;
	tag: number;
}

export function readTags(src: EditSource): { items: Tagged[]; end: number } {
	const { ctx } = src;
	const starts = readPlc(src, TAG_STARTS, 4);
	const limits = readPlc(src, TAG_LIMITS, 0);
	const at = ctx.pair(TAGS);
	const n = starts.data.length;
	if (n === 0) return { items: [], end: starts.cps.at(-1) ?? ctx.extents.main.length + 2 };
	if (limits.cps.length !== n + 1 || at.lcb !== 6 + n * 12 || at.fc > ctx.table.length - at.lcb) return refuse(`invalid-table-${TAGS}`);
	const tags = view(ctx.table.subarray(at.fc, at.fc + at.lcb));
	return {
		end: starts.cps.at(-1)!,
		items: starts.data.map((d, i) => ({
			start: starts.cps[i]!, limit: limits.cps[view(d).getUint16(0, true)] ?? refuse(`invalid-table-${TAG_STARTS}`),
			tag: tags.getInt32(6 + i * 12 + 4, true),
		})),
	};
}

export function writeTags(items: readonly Tagged[], end: number): TableUpdates {
	if (!items.length) return new Map([[TAGS, null], [TAG_STARTS, null], [TAG_LIMITS, null]]);
	const sorted = [...items].sort((a, b) => a.start - b.start);
	const byLimit = [...sorted].sort((a, b) => a.limit - b.limit);
	return new Map([
		[TAGS, concatBytes([u16(0xffff), u16(sorted.length), u16(10), ...sorted.flatMap((x) => [u16(0), u16(0x100), u32(x.tag), u32(0xffffffff)])])],
		[TAG_STARTS, writePlc({ cps: [...sorted.map((x) => x.start), end], data: sorted.map((x) => concatBytes([u16(byLimit.indexOf(x)), u16(0)])) })],
		[TAG_LIMITS, writePlc({ cps: [...byLimit.map((x) => x.limit), end], data: [] })],
	]);
}

export function readExtra(src: EditSource, count: number): Uint8Array[] | undefined {
	if (EXTRA >= src.ctx.fib.fibRgFcLcbCount) return undefined;
	const at = src.ctx.pair(EXTRA);
	if (count === 0) return [];
	if (at.lcb !== count * EXTRA_SIZE || at.fc > src.ctx.table.length - at.lcb) return undefined;
	return Array.from({ length: count }, (_, i) => src.ctx.table.slice(at.fc + i * EXTRA_SIZE, at.fc + (i + 1) * EXTRA_SIZE));
}

/** Parent links are distances in the comment list; keep them right when an entry at `index` comes or goes. */
export function relinkParents(extra: readonly Uint8Array[], index: number, by: number): Uint8Array[] {
	return extra.map((entry, i) => {
		const distance = view(entry).getInt32(10, true);
		if (distance === 0 || i < index === i + distance < index) return entry;
		const copy = entry.slice();
		view(copy).setInt32(10, distance + (distance < 0 ? -by : by), true);
		return copy;
	});
}

/** First comment of the thread `index` belongs to; replies follow it directly. */
function threadRoot(src: EditSource, index: number): number {
	let at = index;
	for (let parent = src.structure.comments[at]?.parent; parent !== undefined && parent < at; parent = src.structure.comments[at]?.parent) at = parent;
	return at;
}

/** Comments that answer `index`, directly or not, last first. */
function repliesTo(src: EditSource, index: number): number[] {
	const inside = new Set([index]);
	src.structure.comments.forEach((c, i) => { if (c.parent !== undefined && inside.has(c.parent)) inside.add(i); });
	inside.delete(index);
	return [...inside].sort((a, b) => b - a);
}

/** Answer a comment. Like Word, a reply to a reply joins the thread of the first comment. */
export function addReply(src: EditSource, to: number, value: unknown, options: NewCommentOptions = {}): { index: number; outcome: EditOutcome } {
	const root = threadRoot(src, to);
	const { comments } = src.structure;
	const parent = comments[root] ?? refuse('stale-note');
	const last = comments[repliesTo(src, root)[0] ?? root]!;
	const at = last.refCp + 1;
	return addComment(src, parent.scope?.cpStart ?? at, at, value, options, { root, limit: parent.scope?.cpEnd ?? at });
}

export function addComment(
	src: EditSource, start: number, end: number, value: unknown, options: NewCommentOptions = {}, reply?: { root: number; limit: number },
): { index: number; outcome: EditOutcome } {
	const text = editableText(value);
	const author = shortText(options.author ?? '', 255);
	const initials = shortText(options.initials ?? author.split(/\s+/u).map((w) => w.slice(0, 1)).join('').slice(0, 9), 9);
	const stamp = shortDate(options.date);
	if (storyAt(src, start, end) !== 'main') refuse('note-outside-main-text');
	const index = referenceIndex(src, 'comments', end);
	const count = src.structure.comments.length;
	// Files from before Word 2002 have no dates; replies need the table that holds them.
	if (reply && EXTRA >= src.ctx.fib.fibRgFcLcbCount) refuse('file-version');
	const extra = readExtra(src, count) ?? (reply ? Array.from({ length: count }, () => new Uint8Array(EXTRA_SIZE)) : undefined);
	const { names, bytes: owners } = readOwners(src);
	const known = names.indexOf(author);
	const { items, end: sentinel } = readTags(src);
	const tag = start === end ? -1 : items.reduce((n, x) => Math.max(n, x.tag), 0) + 1;
	const data = new Uint8Array(30);
	data.set(u16(initials.length));
	data.set(utf16(initials), 2);
	data.set(u16(known < 0 ? names.length : known), 20);
	data.set(u32(tag), 26);
	const tables: TableUpdates = new Map();
	if (known < 0) tables.set(OWNERS, concatBytes([owners, ownerEntry(author)]));
	if (extra) {
		const entry = new Uint8Array(EXTRA_SIZE);
		entry.set(u32(stamp));
		if (reply) {
			entry.set(u32(1), 6);
			entry.set(u32(reply.root - index), 10);
		}
		const linked = relinkParents(extra, index, 1);
		tables.set(EXTRA, concatBytes([...linked.slice(0, index), entry, ...linked.slice(index)]));
	}
	return {
		index,
		outcome: chain(src, [
			(s) => addNoteStyles(s, 'comments'),
			(s) => insertStoryText(s, 'comments', index, text),
			(s) => insertReference(s, 'comments', index, end, data),
			(s) => {
				for (const [k, v] of start === end ? [] : writeTags([...readTags(s).items, { start, limit: reply?.limit ?? end, tag }], items.length ? sentinel + 1 : s.ctx.extents.main.length + 2)) tables.set(k, v);
				return tables.size ? { bytes: writeEdit(s, { tables }), text: s.ctx.text, moves: [] } : { bytes: s.bytes, text: s.ctx.text, moves: [] };
			},
		]),
	};
}

/** Delete a note's paragraphs; the last one takes its story with it. */
function removeStoryText(src: EditSource, kind: NoteKind, index: number): EditOutcome {
	const { ctx } = src;
	const layout = LAYOUT[kind];
	const extent = ctx.extents[kind];
	const texts = readPlc(src, layout.text, 0);
	const from = texts.cps[index];
	const to = texts.cps[index + 1];
	if (from === undefined || to === undefined || to > extent.length || to <= from) return refuse(`invalid-table-${layout.text}`);
	const only = to - from >= extent.length - 1;
	const start = extent.start + (only ? 0 : from);
	const end = extent.start + (only ? extent.length : to);
	const removed = end - start;
	const tables: TableUpdates = new Map();
	if (only) for (const table of [layout.refs, layout.text, layout.fields]) tables.set(table, null);
	else {
		const size = to - from;
		tables.set(layout.text, writePlc({ cps: [...texts.cps.slice(0, index + 1), ...texts.cps.slice(index + 2).map((cp) => cp - size)], data: [] }));
	}
	// Without any story after the main one the mark that closes the document goes too.
	const closing = only && documentLength(src) === ctx.extents.main.length + extent.length && ctx.text.length === documentLength(src) + 1 ? 1 : 0;
	const change = { at: start, removed, inserted: 0, story: kind as DocStoryId, dirtyStart: start, dirtyEnd: end, skip: new Set([layout.refs, layout.text, ...(only ? [layout.fields] : [])]) };
	return {
		bytes: writeEdit(src, { content: { start, end: end + closing, block: { text: '', runs: [], paragraphs: [] } }, change, tables }),
		text: ctx.text.slice(0, start) + ctx.text.slice(end + closing),
		moves: [moveOf(src, start, removed + closing, 0)],
	};
}

/** Delete a footnote, endnote or comment with its reference mark. */
export function removeNote(src: EditSource, kind: NoteKind, index: number): EditOutcome {
	const replies = kind === 'comments' ? repliesTo(src, index) : [];
	if (replies.length) return chain(src, [...replies, index].map((i) => (s) => removeOne(s, kind, i)));
	return removeOne(src, kind, index);
}

function removeOne(src: EditSource, kind: NoteKind, index: number): EditOutcome {
	const note = src.structure[kind][index] ?? refuse('stale-note');
	const steps: Array<(s: EditSource) => EditOutcome> = [];
	if (kind === 'comments') {
		const tables: TableUpdates = new Map();
		const count = src.structure.comments.length;
		const extra = readExtra(src, count);
		if (count === 1) for (const table of [EXTRA, OWNERS]) tables.set(table, null);
		else if (extra) tables.set(EXTRA, concatBytes(relinkParents(extra, index, -1).filter((_, i) => i !== index)));
		const tag = view(readPlc(src, LAYOUT.comments.refs, LAYOUT.comments.size).data[index]!).getInt32(26, true);
		const { items, end } = readTags(src);
		if (tag !== -1 && items.some((x) => x.tag === tag)) for (const [k, v] of writeTags(items.filter((x) => x.tag !== tag), end)) tables.set(k, v);
		if (tables.size) steps.push((s) => ({ bytes: writeEdit(s, { tables }), text: s.ctx.text, moves: [] }));
	}
	const size = kind === 'comments' ? 1 : customMark(src, kind, index)?.length ?? 1;
	steps.push((s) => replaceText(s, note.refCp, note.refCp + size, '', { dropReferences: true }), (s) => removeStoryText(s, kind, index));
	return { ...chain(src, steps), items: { [kind]: -1 } };
}
