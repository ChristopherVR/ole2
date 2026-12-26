/**
 * Text of another document as a field result: paragraphs, tables, pictures,
 * lists and the fields in it, with the formatting they had. INCLUDETEXT uses
 * it for a document that the caller supplies.
 *
 * @module doc-import-content
 */
import { placeBookmarks } from './doc-edit-bookmarks.js';
import type { FieldMark } from './doc-edit-cp.js';
import { append, contentStart, isTableText, OBJECT_FIELD, richText, writeContent } from './doc-edit-field-content.js';
import type { FieldContent, RichText } from './doc-edit-field-content.js';
import { depth, sliceRuns, tableRole } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, filterPrls, inheritableChpx, joinPrls, prl, splitPrls } from './doc-edit-prl.js';
import { sprmGroup } from './doc-sprm.js';
import { DataStore, paragraphAt, readBlock } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { chain } from './doc-edit-text.js';
import { skip } from './doc-field-format.js';
import { FormatImport } from './doc-import-formats.js';
import type { DocField } from './doc-objects-types.js';
import { unlistedFields } from './doc-unlisted-fields.js';

export interface ImportRequest {
	readonly other: EditSource;
	/** Bookmark to take; the whole main text when left out. */
	readonly item: string | undefined;
	/** Formats of the field: `MERGEFORMAT` keeps the look of the result by words, `CHARFORMAT` gives it that of the field code. */
	readonly look: 'MERGEFORMAT' | 'CHARFORMAT' | undefined;
}

interface Imported {
	readonly content: FieldContent;
	readonly formats: FormatImport;
	readonly data: Uint8Array | undefined;
	/** Bookmarks inside, from the beginning of the content. */
	readonly bookmarks: readonly { readonly name: string; readonly start: number; readonly end: number }[];
}

/** Names that a bookmark can have here. */
const NAME = /^[\p{L}_][\p{L}\p{M}\p{N}_]{0,39}$/u;
/** Notes, comments and drawings, whose text stands elsewhere, and separators of notes. */
const ANCHORS = /[\u0000\u0002-\u0006\u0008\u000f-\u0012]/u;
/** The character stands for the data of a field, not for a picture. */
const FIELD_DATA = 0x0806;
/** What follows is formatting that a tracked change has set. */
const TRACKED = 0x2664;
const ROW_END = 0x2417, IN_TABLE = 0x2416, NESTED_CELL = 0x244b, NESTED_ROW = 0x244c, DEPTH = 0x6649, DEPTH_CHANGE = 0x664a;
const PLACES = new Set([ROW_END, IN_TABLE, NESTED_CELL, NESTED_ROW, DEPTH, DEPTH_CHANGE]);

/** What the field takes from the other document. */
export function rangeOf({ other, item }: ImportRequest): { start: number; end: number } {
	const { main } = other.ctx.extents;
	if (item === undefined || item === '') return { start: main.start, end: main.start + main.length };
	const b = other.bookmarks.find((x) => x.name.toLowerCase() === item.toLowerCase());
	if (!b || b.cpStart < main.start || b.cpEnd > main.start + main.length) return skip('missing-bookmark');
	return { start: b.cpStart, end: b.cpEnd };
}

/** Marks of the fields in `[start, end)`, which must be whole. */
function marksIn(src: EditSource, start: number, end: number): FieldMark[] {
	const listed = src.fields.map((f) => ({ ...f, value: f.flt, flags: f.endFlags }));
	const fields = [...listed, ...unlistedFields(src).map((f) => ({ ...f, value: undefined, flags: 0 }))];
	return fields.flatMap((f) => {
		if (f.cpEnd < start || f.cpBegin >= end) return [];
		if (f.cpBegin < start || f.cpEnd >= end) return skip('unsupported-content');
		if (OBJECT_FIELD.test(f.instruction) && !/^\s*FORM/iu.test(f.instruction)) return skip('unsupported-content');
		// Fields without an entry in the field table have none here either.
		if (f.value === undefined) return [];
		return [
			{ offset: f.cpBegin, ch: 0x13, value: f.value },
			...(f.cpSeparator === undefined ? [] : [{ offset: f.cpSeparator, ch: 0x14, value: 0xff }]),
			{ offset: f.cpEnd, ch: 0x15, value: f.flags },
		];
	}).sort((a, b) => a.offset - b.offset);
}

/** Content of the other document in the terms of this one, for a field in the paragraph `at`. */
function convert(src: EditSource, request: ImportRequest, at: EditSource['paragraphs'][number]): Imported {
	const within = depth(at);
	const { other } = request, { start, end } = rangeOf(request);
	const formats = new FormatImport(src, other);
	const store = new DataStore(src.ctx.data);
	const places = new Map<number, number>();
	const locate = (offset: number) => {
		const known = places.get(offset);
		if (known !== undefined) return known;
		const { data } = other.ctx;
		if (!data || offset + 4 > data.length) return skip('unsupported-content');
		const size = new DataView(data.buffer, data.byteOffset + offset, 4).getInt32(0, true);
		if (size < 6 || offset + size > data.length) return skip('unsupported-content');
		const to = store.add(data.slice(offset, offset + size));
		places.set(offset, to);
		return to;
	};
	const paragraphs = other.paragraphs.filter((p) => p.cpStart < end && p.cpEnd > start && start < end);
	const outer = outerDepth(other, paragraphs, start, end);
	const marks = marksIn(other, start, end);
	const pictures = other.objects.inlinePictures;
	let count = 0;
	const sections = new Set(other.structure.sections.slice(0, -1).map((s) => s.end - 1));
	const content: { paragraphs: FieldContent['paragraphs']; tail: RichText; placed: true; opening: true; line: Uint8Array } = { paragraphs: [], tail: richText(), placed: true, opening: true, line: formats.plain(at.style) };
	for (const p of paragraphs) {
		const from = Math.max(start, p.cpStart), to = Math.min(end, p.cpEnd), whole = to === p.cpEnd;
		if (sections.has(p.cpEnd - 1) && whole) return skip('section-break');
		const block = readBlock(other, p.cpStart, p.cpEnd), role = tableRole(p);
		const text = richText();
		let offset = from - p.cpStart;
		for (const run of sliceRuns(block.runs, offset, to - p.cpStart)) {
			const own = block.text.slice(offset, offset + run.length);
			// Every special character is a picture that can be read, or the data of a field.
			const data = own.includes('\u0001') && filterPrls(run.grpprl, (op) => op === FIELD_DATA).at(-1) === 1;
			const drawn = pictures.filter((x) => x.cp >= p.cpStart + offset && x.cp < p.cpStart + offset + run.length).length;
			if (ANCHORS.test(own) || (!data && own.split('\u0001').length - 1 !== drawn)) return skip('unsupported-content');
			count += drawn;
			append(text, own, formats.map(run.grpprl, own.includes('\u0001') ? locate : undefined));
			offset += run.length;
		}
		text.marks.push(...marks.filter((m) => m.offset >= from && m.offset < to).map((m) => ({ ...m, offset: m.offset - from })));
		if (!whole) { content.tail = text; continue; }
		const [stored] = block.paragraphs, { istd, grpprl } = stored!.expanded ?? stored!;
		const own = formats.map(filterPrls(grpprl, (op) => !PLACES.has(op))), nested = depth(p) - outer, level = nested && nested + within;
		// The mark of a cell or row depends on how deep the table stands.
		if (role !== 'none') text.text = text.text.slice(0, -1) + (level > 1 ? '\r' : '\u0007');
		content.paragraphs.push({ ...text, nested: nested > 0, istd: formats.style(istd), grpprl: concatBytes([
			...withLook(formats.listLook(istd, filterPrls(grpprl, (op) => !PLACES.has(op) && sprmGroup(op) === 1)), own), ...membership(level || within, nested ? role : 'none'),
		]) });
	}
	const bookmarks = other.bookmarks.filter((b) => b.cpStart >= start && b.cpEnd <= end).map((b) => ({ name: b.name, start: b.cpStart - start, end: b.cpEnd - start }));
	return { content: { ...content, pictures: count }, formats, data: places.size ? store.data : undefined, bookmarks };
}

/** Formatting in front of that of the paragraph, on both sides of a tracked change of it. */
function withLook(look: Uint8Array, own: Uint8Array): Uint8Array[] {
	const prls = splitPrls(own), wall = prls.findIndex((p) => p.opcode === TRACKED) + 1;
	return look.length ? [look, joinPrls(prls.slice(0, wall)), ...(wall ? [look] : []), joinPrls(prls.slice(wall))] : [own];
}

function membership(level: number, role: ReturnType<typeof tableRole>): Uint8Array[] {
	if (!level) return [];
	const cell = role === 'cell', row = role === 'row';
	return [
		prl(IN_TABLE, 1), prl(DEPTH, level, level >> 8, 0, 0),
		...(level > 1 ? [...(cell || row ? [prl(NESTED_CELL, 1)] : []), ...(row ? [prl(NESTED_ROW, 1)] : [])] : row ? [prl(ROW_END, 1)] : []),
	];
}

/** Tables around the range. Tables that begin or end inside must be whole. */
function outerDepth(src: EditSource, paragraphs: readonly EditSource['paragraphs'][number][], start: number, end: number): number {
	if (!paragraphs.length) return 0;
	const { start: shift } = src.ctx.extents.main;
	let outer = 0;
	for (const t of src.structure.tables) {
		if (t.story !== 'main') continue;
		const from = t.start + shift, to = t.end + shift;
		if (from >= end || to <= start || (from >= start && to <= end)) continue;
		// Part of a table is text only when it stands in one cell.
		const cell = t.rows.flatMap((r) => r.cells).some((c) => c.start + shift <= start && c.markCp + shift >= end);
		if (!cell) return skip('part-of-a-table');
		outer = Math.max(outer, t.level);
	}
	return outer;
}

/** The text and look of the result, to tell whether the field shows it already. */
export function importedContent(src: EditSource, f: DocField, request: ImportRequest): FieldContent {
	return dressed(src, f, request, convert(src, request, paragraphAt(src, f.cpBegin))).content;
}

/** Put the text of the other document in place of the result. */
export function writeImported(src: EditSource, f: DocField, request: ImportRequest): EditOutcome {
	const plan = dressed(src, f, request, convert(src, request, paragraphAt(src, f.cpBegin)));
	const { content, formats, data, bookmarks } = plan;
	// A bookmark from the beginning takes in the line before a table too.
	const start = contentStart(f, content), first = (f.cpSeparator ?? f.cpEnd) + 1;
	return chain(src, [
		(s) => formats.write(s) ?? { bytes: s.bytes, text: s.ctx.text, moves: [] },
		(s) => writeContent(s, f, content, data && { data, hasPictures: true }),
		(s) => {
			// A bookmark that the document has elsewhere stays there.
			const added = bookmarks.filter((b) => NAME.test(b.name) && !s.bookmarks.some((x) => x.name.toLowerCase() === b.name.toLowerCase()));
			return added.length ? placeBookmarks(s, added.map((b) => ({ name: b.name, start: b.start ? start + b.start : first, end: start + b.end }))) : { bytes: s.bytes, text: s.ctx.text, moves: [] };
		},
	]);
}

/** Apply the format switch of the field. */
function dressed(src: EditSource, f: DocField, { look }: ImportRequest, plan: Imported): Imported {
	const { content, formats } = plan;
	const parts = [...content.paragraphs, content.tail];
	if (look === undefined) return plan;
	if (parts.some((x) => /[\u0001\u0007\u0013]/u.test(x.text)) || content.paragraphs.some((x) => isTableText(x.grpprl))) return skip('unsupported-format');
	const p = paragraphAt(src, f.cpBegin);
	if (look === 'CHARFORMAT') {
		const block = readBlock(src, p.cpStart, p.cpEnd), letter = src.ctx.text.slice(f.cpBegin + 1).search(/\S/u) + f.cpBegin + 1 - p.cpStart;
		const code = inheritableChpx(sliceRuns(block.runs, letter, letter + 1)[0]!.grpprl);
		const set = (x: RichText, istd: number) => {
			const grpprl = formats.characterLook(p.style, code, istd);
			x.runs = x.text ? [{ length: x.text.length, grpprl }] : [];
		};
		for (const x of content.paragraphs) set(x, x.istd);
		set(content.tail, paragraphAt(src, f.cpEnd).style);
		return plan;
	}
	const start = f.cpSeparator === undefined ? f.cpEnd : f.cpSeparator + 1;
	if (start >= f.cpEnd) return plan;
	const old = src.paragraphs.filter((x) => x.cpEnd > start && x.cpStart <= f.cpEnd);
	if (old.some((x) => x.props.inTable) || /[\u0000-\u0008\u000c-\u001f]/u.test(src.ctx.text.slice(start, f.cpEnd).replaceAll('\r', ''))) return skip('unsupported-format');
	// Words and the characters between them keep the look of those in the same place before.
	const block = readBlock(src, old[0]!.cpStart, old.at(-1)!.cpEnd), first = old[0]!.cpStart;
	const looks = pieces(src.ctx.text.slice(start, f.cpEnd)).map(({ at }) => inheritableChpx(sliceRuns(block.runs, start - first + at, start - first + at + 1)[0]!.grpprl));
	let word = 0;
	parts.forEach((x, i) => {
		const runs: RichText = richText();
		let from = 0;
		for (const { at, length } of pieces(x.text)) {
			const own = looks[word++];
			if (own) append(runs, x.text.slice(at, at + length), own);
			else for (const r of sliceRuns(x.runs, at, at + length)) append(runs, x.text.slice(from, from += r.length), r.grpprl);
			from = at + length;
		}
		x.runs = runs.runs;
		const was = old[i];
		if (i === 0 || !was || i >= old.length - 1 || i >= content.paragraphs.length) return;
		const own = readBlock(src, was.cpStart, was.cpEnd).paragraphs[0]!;
		content.paragraphs[i] = { ...content.paragraphs[i]!, istd: own.istd, grpprl: own.grpprl };
	});
	return plan;
}

/** Words, with hyphens and apostrophes inside, and every other character by itself. */
const pieces = (text: string) => [...text.matchAll(/[\p{L}\p{M}\p{N}]+(?:['\u2019-][\p{L}\p{M}\p{N}]+)*|[^]/gu)].map((m) => ({ at: m.index, length: m[0].length }));
