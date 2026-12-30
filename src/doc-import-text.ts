/**
 * Paragraphs of another document in the terms of this one: their text, runs,
 * fields and pictures, and where the marks of notes, comments and drawings
 * stand in them.
 *
 * @module doc-import-text
 */
import type { FieldMark } from './doc-edit-cp.js';
import { append, OBJECT_FIELD, richText } from './doc-edit-field-content.js';
import type { FieldContent, RichText } from './doc-edit-field-content.js';
import { depth, sliceRuns, tableRole } from './doc-edit-ops.js';
import { joinBlocks } from './doc-edit-parts.js';
import { concatBytes, filterPrls, joinPrls, prl, splitPrls } from './doc-edit-prl.js';
import { DataStore, paragraphIndexAt, readBlock } from './doc-edit-source.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';
import { skip } from './doc-field-format.js';
import { FormatImport } from './doc-import-formats.js';
import { ObjectImport } from './doc-import-objects.js';
import { sprmGroup } from './doc-sprm.js';
import { unlistedFields } from './doc-unlisted-fields.js';

/** Characters that no import understands: old marks, separators of notes and numbers of pages. */
const UNKNOWN = /[\u0000\u0003\u0004\u0006\u000f-\u0012]/u;
/** The character stands for the data of a field, not for a picture. */
const FIELD_DATA = 0x0806;
/** The character names the storage of an object, not a picture. */
const OBJECT = 0x080a;
/** What follows is formatting that a tracked change has set. */
const TRACKED = 0x2664;
const ROW_END = 0x2417, IN_TABLE = 0x2416, NESTED_CELL = 0x244b, NESTED_ROW = 0x244c, DEPTH = 0x6649, DEPTH_CHANGE = 0x664a;
const PLACES = new Set([ROW_END, IN_TABLE, NESTED_CELL, NESTED_ROW, DEPTH, DEPTH_CHANGE]);

/** Which marks may stand in a text, by their places in the other document. */
export interface Marks {
	/** Automatic numbers of notes, and drawings. */
	readonly known: ReadonlySet<number>;
	/** Marks that do not come along. */
	readonly dropped: ReadonlySet<number>;
}

export interface ImportedText {
	readonly paragraphs: FieldContent['paragraphs'];
	readonly tail: RichText;
	readonly pictures: number;
}

/** Marks of the fields in `[start, end)`, which must be whole. */
function marksIn(src: EditSource, start: number, end: number): FieldMark[] {
	const listed = src.fields.map((f) => ({ ...f, value: f.flt, flags: f.endFlags }));
	const fields = [...listed, ...unlistedFields(src).map((f) => ({ ...f, value: undefined, flags: 0 }))];
	return fields.flatMap((f) => {
		if (f.cpEnd < start || f.cpBegin >= end) return [];
		if (f.cpBegin < start || f.cpEnd >= end) return skip('unsupported-content');
		if (OBJECT_FIELD.test(f.instruction) && !/^\s*(?:FORM|EMBED\b|CONTROL\b)/iu.test(f.instruction)) return skip('unsupported-content');
		// Fields without an entry in the field table have none here either.
		if (f.value === undefined) return [];
		return [
			{ offset: f.cpBegin, ch: 0x13, value: f.value },
			...(f.cpSeparator === undefined ? [] : [{ offset: f.cpSeparator, ch: 0x14, value: 0xff }]),
			{ offset: f.cpEnd, ch: 0x15, value: f.flags },
		];
	}).sort((a, b) => a.offset - b.offset);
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

/** Brings text of `other` into `src`: collects the formats it needs and the data of its pictures. */
export class TextImport {
	readonly formats: FormatImport;
	readonly objects: ObjectImport;
	readonly #store: DataStore;
	readonly #places = new Map<number, number>();

	constructor(src: EditSource, readonly other: EditSource) {
		this.formats = new FormatImport(src, other);
		this.objects = new ObjectImport(src, other);
		this.#store = new DataStore(src.ctx.data);
	}

	/** The new `Data` stream when pictures were added to it. */
	get data(): Uint8Array | undefined { return this.#places.size ? this.#store.data : undefined; }

	readonly #locate = (offset: number): number => {
		const known = this.#places.get(offset);
		if (known !== undefined) return known;
		const { data } = this.other.ctx;
		if (!data || offset + 4 > data.length) return skip('unsupported-content');
		const size = new DataView(data.buffer, data.byteOffset + offset, 4).getInt32(0, true);
		if (size < 6 || offset + size > data.length) return skip('unsupported-content');
		const to = this.#store.add(data.slice(offset, offset + size));
		this.#places.set(offset, to);
		return to;
	};

	/** Text `[start, end)` for a place in tables `within` deep; `outer` tables stand around it there. */
	read(start: number, end: number, { known, dropped }: Marks, outer: number, within: number): ImportedText {
		const { other, formats } = this;
		const marks = marksIn(other, start, end), drawn = new Set(other.objects.inlinePictures.map((x) => x.cp));
		const previews = new Set(other.objects.oleObjects.flatMap((x) => (x.preview ? [x.preview.cp] : [])));
		this.objects.count += other.objects.oleObjects.filter((x) => x.cp >= start && x.cp < end).length;
		const out: { paragraphs: FieldContent['paragraphs']; tail: RichText; pictures: number } = { paragraphs: [], tail: richText(), pictures: 0 };
		for (let i = start < end ? paragraphIndexAt(other, start) : -1; i >= 0 && other.paragraphs[i] && other.paragraphs[i]!.cpStart < end; i++) {
			const p = other.paragraphs[i]!;
			const from = Math.max(start, p.cpStart), to = Math.min(end, p.cpEnd), whole = to === p.cpEnd;
			const block = readBlock(other, p.cpStart, p.cpEnd), role = tableRole(p), text = richText();
			let at = from;
			for (const run of sliceRuns(block.runs, from - p.cpStart, to - p.cpStart)) {
				let own = '';
				// Every special character is one that can be read, or the data of a field.
				const data = filterPrls(run.grpprl, (op) => op === FIELD_DATA).at(-1) === 1, object = filterPrls(run.grpprl, (op) => op === OBJECT).at(-1) === 1;
				for (const until = at + run.length; at < until; at++) {
					const ch = other.ctx.text[at]!;
					if (dropped.has(at)) continue;
					if (UNKNOWN.test(ch) || (/[\u0002\u0005\u0008]/u.test(ch) && !known.has(at)) || (ch === '\u0001' && !data && !drawn.has(at) && !previews.has(at))) return skip('unsupported-content');
					if (ch === '\u0001' && drawn.has(at)) out.pictures++;
					own += ch;
				}
				append(text, own, formats.map(run.grpprl, object && own ? this.objects.number : own.includes('\u0001') ? this.#locate : undefined));
			}
			const gone = (cp: number) => [...dropped].filter((x) => x >= from && x < cp).length;
			text.marks.push(...marks.filter((m) => m.offset >= from && m.offset < to).map((m) => ({ ...m, offset: m.offset - from - gone(m.offset) })));
			if (!whole) { out.tail = text; continue; }
			const [stored] = block.paragraphs, { istd, grpprl } = stored!.expanded ?? stored!;
			const own = formats.map(filterPrls(grpprl, (op) => !PLACES.has(op))), nested = depth(p) - outer, level = nested && nested + within;
			// The mark of a cell or row depends on how deep the table stands.
			if (role !== 'none') text.text = text.text.slice(0, -1) + (level > 1 ? '\r' : '\u0007');
			out.paragraphs.push({ ...text, nested: nested > 0, istd: formats.style(istd), grpprl: concatBytes([
				...withLook(formats.listLook(istd, filterPrls(grpprl, (op) => !PLACES.has(op) && sprmGroup(op) === 1)), own), ...membership(level || within, nested ? role : 'none'),
			]) });
		}
		return out;
	}

	/** Whole paragraphs `[start, end)` of another story as they are stored, with the fields in them. */
	story(start: number, end: number, marks: Marks): { block: EditBlock; fieldMarks: FieldMark[]; pictures: number } {
		const { paragraphs, tail, pictures } = this.read(start, end, marks, 0, 0);
		if (tail.text) return skip('unsupported-content');
		let at = 0;
		const fieldMarks = paragraphs.flatMap((p) => {
			const from = at;
			at += p.text.length;
			return p.marks.map((m) => ({ ...m, offset: m.offset + from }));
		});
		const block = joinBlocks(paragraphs.map((p) => ({ text: p.text, runs: p.runs, paragraphs: [{ length: p.text.length, istd: p.istd, grpprl: p.grpprl }] })));
		return { block, fieldMarks, pictures };
	}
}
