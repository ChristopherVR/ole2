/**
 * Adds, changes and removes cell comments over an `XlsWorkbookEditor`.
 *
 * A comment is a `NOTE` record that names an object of the sheet's drawing: an
 * OfficeArt shape in `MSODRAWING`, its `OBJ`, and its text in `TXO`. The
 * drawing's containers span several `MSODRAWING` records, so their lengths and
 * shape counts, and the counters in the workbook's `MSODRAWINGGROUP`, change
 * with every added or removed shape. Other shapes keep their bytes.
 *
 * @module legacy-excel-comment-edit
 */
import {
	ByteWriter,
	joinRecord,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	recordSpan,
	refuse,
	splitRecord,
	viewOf,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { checkCell, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

const MSODRAWING = 0x00ec;
const MSODRAWINGGROUP = 0x00eb;
const MSODRAWINGSELECTION = 0x00ed;
const OBJ = 0x005d;
const TXO = 0x01b6;
const NOTE = 0x001c;
const CONTINUE = 0x003c;
const SST = 0x00fc;
const EOF = 0x000a;
/** Records after the sheet's objects, in case it has none yet. */
const AFTER_OBJECTS = [0x0866, NOTE, 0x00b0, 0x0050, 0x023e];
const NOTE_OBJECT = 0x19;
const DGG_CONTAINER = 0xf000;
const DG_CONTAINER = 0xf002;
const SPGR_CONTAINER = 0xf003;
const FDGG = 0xf006;
const FDG = 0xf008;
const CLUSTER = 1024;

export interface XlsCommentInput {
	text: string;
	/** Default: the current author, or an empty name for a new comment. */
	author?: string;
	/** Shown all the time instead of only under the pointer. Default: unchanged, or false. */
	visible?: boolean;
}

interface Note {
	record: XlsRec;
	id: number;
}

function findNote(editor: XlsWorkbookEditor, tab: number, row: number, col: number): Note | undefined {
	for (const record of editor.records(tab, NOTE)) {
		const { data } = record;
		if (data.length < 11) refuse('malformed-records');
		const view = viewOf(data);
		if (view.getUint16(0, true) === row && view.getUint16(2, true) === col)
			return { record, id: view.getUint16(6, true) };
	}
	return undefined;
}

function noteRecord(
	row: number,
	col: number,
	visible: boolean,
	id: number,
	author: string,
): Uint8Array {
	const wide = needsWide(author);
	return new ByteWriter()
		.u16(row)
		.u16(col)
		.u16(visible ? 0x02 : 0)
		.u16(id)
		.u16(author.length)
		.u8(wide ? 1 : 0)
		.chars(author, wide)
		.u8(0)
		.done();
}

/** `TXO` with its text and formatting runs in `CONTINUE` records. */
function textRecords(head: Uint8Array, text: string, font: number): XlsRec[] {
	const data = head.slice();
	const view = viewOf(data);
	view.setUint16(10, text.length, true);
	view.setUint16(12, text ? 16 : 0, true);
	const out = [rec(TXO, data)];
	if (!text) return out;
	const wide = needsWide(text);
	const step = Math.floor((MAX_RECORD_DATA - 1) / (wide ? 2 : 1));
	for (let at = 0; at < text.length; at += step) {
		const part = new ByteWriter().u8(wide ? 1 : 0).chars(text.slice(at, at + step), wide);
		out.push(rec(CONTINUE, part.done()));
	}
	// The last run only marks the end of the text.
	const runs = new ByteWriter().u16(0).u16(font).u32(0).u16(text.length).u16(0).u32(0);
	out.push(rec(CONTINUE, runs.done()));
	return out;
}

function objectId(record: XlsRec | undefined): number | undefined {
	if (record?.op !== OBJ || record.data.length < 8) return undefined;
	const view = viewOf(record.data);
	return view.getUint16(4, true) === NOTE_OBJECT ? view.getUint16(6, true) : undefined;
}

/** The drawing of one sheet: its `MSODRAWING` parts joined, and the shapes they hold. */
class Drawing {
	readonly records: XlsRec[];
	/** `MSODRAWING` runs with the `[start, end)` they cover in `bytes`. */
	readonly parts: { record: XlsRec; start: number; end: number }[] = [];
	readonly bytes: Uint8Array;

	constructor(editor: XlsWorkbookEditor, tab: number) {
		this.records = editor.sheet(tab).records;
		const chunks: Uint8Array[] = [];
		let size = 0;
		for (const record of editor.records(tab, MSODRAWING)) {
			const data = joinRecord(this.records, this.records.indexOf(record));
			this.parts.push({ record, start: size, end: size + data.length });
			chunks.push(data);
			size += data.length;
		}
		this.bytes = new Uint8Array(size);
		chunks.forEach((chunk, i) => this.bytes.set(chunk, this.parts[i]!.start));
		if (!size) return;
		const view = viewOf(this.bytes);
		// DgContainer { FDG, SpgrContainer { patriarch, shapes... } }
		const known =
			size >= 32 &&
			view.getUint16(2, true) === DG_CONTAINER &&
			view.getUint16(10, true) === FDG &&
			view.getUint32(12, true) === 8 &&
			view.getUint16(26, true) === SPGR_CONTAINER &&
			view.getUint32(4, true) + 8 === size &&
			view.getUint32(28, true) + 32 === size;
		if (!known) refuse('drawing-layout-not-supported');
	}

	get id(): number {
		return viewOf(this.bytes).getUint16(8, true) >>> 4;
	}

	/** `[start, end)` of the top-level shape that contains an offset. */
	shapeAt(offset: number): [number, number] {
		const view = viewOf(this.bytes);
		for (let at = 32; at + 8 <= this.bytes.length; ) {
			const end = at + 8 + view.getUint32(at + 4, true);
			if (end > this.bytes.length) break;
			if (offset > at && offset <= end) return [at, end];
			at = end;
		}
		return refuse('drawing-layout-not-supported');
	}

	/** Make room for one more shape in the first part. */
	grow(size: number, shape: number): void {
		const first = this.parts[0]!;
		const at = this.records.indexOf(first.record);
		const data = joinRecord(this.records, at).slice();
		if (data.length < 32) refuse('drawing-layout-not-supported');
		resizeContainers(data, size, 1);
		viewOf(data).setUint32(20, shape, true);
		this.replace(first.record, data);
	}

	replace(record: XlsRec, data: Uint8Array): void {
		const at = this.records.indexOf(record);
		const span = recordSpan(this.records, at);
		// Keep the record's identity: later steps look it up.
		const [head, ...rest] = data.length ? splitRecord(MSODRAWING, data) : [];
		if (head) {
			record.data = head.data;
			this.records.splice(at, span, record, ...rest);
		} else this.records.splice(at, span);
	}

	/** Position after the last object, including an embedded chart. */
	end(): number {
		let depth = 0;
		let at = -1;
		let object = false;
		for (let i = 0; i < this.records.length; i++) {
			const { op } = this.records[i]!;
			if (op === 0x0809) depth++;
			if (op === EOF) {
				depth--;
				if (depth === 1 && object) at = i + 1;
			}
			if (depth !== 1 || op === EOF || op === CONTINUE) continue;
			object = [MSODRAWING, OBJ, TXO].includes(op);
			if (object) at = i + recordSpan(this.records, i);
		}
		if (at >= 0) return at;
		depth = 0;
		at = this.records.findIndex(({ op }) => {
			if (op === 0x0809) depth++;
			if (op === EOF) depth--;
			return depth === 1 && AFTER_OBJECTS.includes(op);
		});
		return at < 0 ? refuse('malformed-records') : at;
	}
}

/** `MSODRAWINGGROUP` counters: shapes saved, drawings, and shape id clusters. */
class DrawingGroup {
	#data: Uint8Array;
	readonly #globals: XlsRec[];

	constructor(editor: XlsWorkbookEditor) {
		this.#globals = editor.stream.globals;
		const at = this.#globals.findIndex((record) => record.op === MSODRAWINGGROUP);
		this.#data = at < 0 ? emptyGroup() : this.#join();
		const view = viewOf(this.#data);
		const known =
			this.#data.length >= 32 &&
			view.getUint16(2, true) === DGG_CONTAINER &&
			view.getUint16(10, true) === FDGG &&
			view.getUint32(12, true) === 16 + (view.getUint32(20, true) - 1) * 8 &&
			view.getUint32(12, true) + 16 <= this.#data.length;
		if (!known) refuse('drawing-layout-not-supported');
	}

	#join(): Uint8Array {
		const out = new ByteWriter();
		let inside = false;
		for (const { op, data } of this.#globals) {
			inside = op === MSODRAWINGGROUP || (inside && op === CONTINUE);
			if (inside) out.bytes(data);
		}
		return out.done();
	}

	/** Id for one more shape of a drawing; `drawing` undefined starts a new one. */
	allocate(drawing: number | undefined): { drawing: number; shape: number } {
		let view = viewOf(this.#data);
		const count = view.getUint32(20, true) - 1;
		let last = 0;
		let cluster = -1;
		for (let i = 0; i < count; i++) {
			const id = view.getUint32(32 + i * 8, true);
			last = Math.max(last, id);
			if (id === drawing && view.getUint32(36 + i * 8, true) < CLUSTER) cluster = i;
		}
		const id = drawing ?? last + 1;
		if (id > 0x0fff) refuse('drawing-limit');
		if (cluster < 0) {
			cluster = count;
			const at = 32 + count * 8;
			this.#data = new ByteWriter()
				.bytes(this.#data.subarray(0, at))
				.u32(id)
				// The first id of a drawing belongs to its root shape.
				.u32(drawing === undefined ? 1 : 0)
				.bytes(this.#data.subarray(at))
				.done();
			view = viewOf(this.#data);
			view.setUint32(4, view.getUint32(4, true) + 8, true);
			view.setUint32(12, view.getUint32(12, true) + 8, true);
			view.setUint32(20, count + 2, true);
			if (drawing === undefined) {
				view.setUint32(28, view.getUint32(28, true) + 1, true);
				this.count(1);
			}
		}
		const used = view.getUint32(36 + cluster * 8, true);
		view.setUint32(36 + cluster * 8, used + 1, true);
		const shape = (cluster + 1) * CLUSTER + used;
		view.setUint32(16, Math.max(view.getUint32(16, true), shape + 1), true);
		this.count(1);
		return { drawing: id, shape };
	}

	/** Change the number of saved shapes. */
	count(delta: number): void {
		const view = viewOf(this.#data);
		view.setUint32(24, Math.max(0, view.getUint32(24, true) + delta), true);
	}

	write(): void {
		const parts: XlsRec[] = [];
		for (let at = 0; at < this.#data.length; at += MAX_RECORD_DATA) {
			// Two records of this type, then continuations (MS-XLS 2.1.7.20.3).
			const op = parts.length < 2 ? MSODRAWINGGROUP : CONTINUE;
			parts.push(rec(op, this.#data.slice(at, at + MAX_RECORD_DATA)));
		}
		let inside = false;
		let at = -1;
		const kept: XlsRec[] = [];
		for (const record of this.#globals) {
			inside = record.op === MSODRAWINGGROUP || (inside && record.op === CONTINUE);
			if (!inside) kept.push(record);
			else if (at < 0) at = kept.length;
		}
		if (at < 0) at = kept.findIndex((record) => record.op === SST);
		if (at < 0) at = kept.length - 1;
		kept.splice(at, 0, ...parts);
		this.#globals.splice(0, this.#globals.length, ...kept);
	}
}

/** An OfficeArt record header. */
const art = (out: ByteWriter, version: number, type: number, length: number): ByteWriter =>
	out.u16(version).u16(type).u32(length);

/** A drawing group without drawings, with Excel's default shape properties. */
export function emptyGroup(): Uint8Array {
	const out = art(new ByteWriter(), 0x0f, DGG_CONTAINER, 74);
	art(out, 0, FDGG, 16).u32(CLUSTER).u32(1).u32(0).u32(0);
	art(out, 0x33, 0xf00b, 18)
		.u16(0x00bf)
		.u32(0x00080008)
		.u16(0x0181)
		.u32(0x08000041)
		.u16(0x01c0)
		.u32(0x08000040);
	return art(out, 0x40, 0xf11e, 16)
		.u32(0x0800000d)
		.u32(0x0800000c)
		.u32(0x08000017)
		.u32(0x100000f7)
		.done();
}

/** The shape Excel draws for a comment, up to the client data its `OBJ` record holds. */
function noteShape(shape: number, row: number, col: number, visible: boolean): Uint8Array {
	const out = art(new ByteWriter(), 0x0f, 0xf004, 150);
	// Text box with an anchor and a shape type.
	art(out, 0x0ca2, 0xf00a, 8).u32(shape).u32(0x0a00);
	const properties: [number, number][] = [
		[0x0080, shape],
		[0x008b, 2],
		[0x00bf, 0x00080008],
		[0x0158, 0],
		[0x0181, 0x08000050],
		[0x0183, 0x08000050],
		[0x0185, 0x100000f4],
		[0x01bf, 0x00110010],
		[0x01c0, 0x08000051],
		[0x01c3, 0x100000f4],
		[0x0201, 0x08000051],
		[0x0203, 0x100000f4],
		[0x023f, 0x00030001],
		[0x03bf, visible ? 0x00020000 : 0x00020002],
	];
	art(out, 0x0e3, 0xf00b, properties.length * 6);
	for (const [id, value] of properties) out.u16(id).u32(value);
	// Two columns wide and four rows high, next to the cell and inside the sheet.
	const left = Math.min(col + 1, 253);
	const top = Math.min(Math.max(row - 1, 0), 65531);
	art(out, 0, 0xf010, 18).u16(3);
	out.u16(left).u16(0xa0).u16(top).u16(0x12);
	out.u16(left + 2).u16(0x14b).u16(top + 4).u16(0x4f);
	return art(out, 0, 0xf011, 0).done();
}

function check(input: XlsCommentInput): XlsCommentInput {
	const { text, author, visible } = input;
	if (typeof text !== 'string' || text.length > 32767 || text.includes('\u0000'))
		refuse('invalid-comment');
	if (author !== undefined && (typeof author !== 'string' || author.length > 54))
		refuse('invalid-comment');
	if (visible !== undefined && typeof visible !== 'boolean') refuse('invalid-comment');
	return { text: text.replace(/\r\n?/g, '\n'), author, visible };
}

/** Create the comment of a cell or change the existing one, keeping its shape and font. */
export function setComment(
	editor: XlsWorkbookEditor,
	tab: number,
	row: number,
	col: number,
	input: XlsCommentInput,
): void {
	checkCell(row, col);
	const { text, author, visible } = check(input);
	const drawing = new Drawing(editor, tab);
	const note = findNote(editor, tab, row, col);
	if (note) changeComment(drawing, note, text, author, visible);
	else addComment(editor, tab, drawing, row, col, { text, author, visible });
}

function objectIndex(drawing: Drawing, id: number): number {
	const at = drawing.records.findIndex((record) => objectId(record) === id);
	return at < 0 ? refuse('comment-object-not-found') : at;
}

/** Index of the `TXO` of an object, before the next object starts. */
function textIndex(drawing: Drawing, object: number): number {
	const { records } = drawing;
	for (let i = object + 1; i < records.length; i++) {
		const { op } = records[i]!;
		if (op === TXO) return i;
		if (op !== MSODRAWING && op !== CONTINUE) break;
	}
	return refuse('comment-object-not-found');
}

function changeComment(
	drawing: Drawing,
	note: Note,
	text: string,
	author: string | undefined,
	visible: boolean | undefined,
): void {
	const { records } = drawing;
	const object = objectIndex(drawing, note.id);
	const at = textIndex(drawing, object);
	const old = records[at]!;
	const span = recordSpan(records, at);
	if (old.data.length < 14) refuse('malformed-records');
	const hasRuns = viewOf(old.data).getUint16(12, true) >= 8 && span > 2;
	const runs = hasRuns ? records[at + span - 1]!.data : undefined;
	const font = runs && runs.length >= 4 ? viewOf(runs).getUint16(2, true) : 0;
	records.splice(at, span, ...textRecords(old.data, text, font));

	const { data } = note.record;
	const view = viewOf(data);
	const shown = visible ?? (view.getUint16(4, true) & 0x02) !== 0;
	const wide = (data[10]! & 1) !== 0;
	let name = '';
	for (let i = 0; i < view.getUint16(8, true); i++) {
		const position = 11 + i * (wide ? 2 : 1);
		if (position + (wide ? 2 : 1) > data.length) refuse('malformed-records');
		name += String.fromCharCode(wide ? view.getUint16(position, true) : data[position]!);
	}
	const next = noteRecord(
		view.getUint16(0, true),
		view.getUint16(2, true),
		shown,
		note.id,
		author ?? name,
	);
	// Hidden rows and columns are recorded in further flags.
	viewOf(next).setUint16(4, (view.getUint16(4, true) & ~0x02) | (shown ? 0x02 : 0), true);
	note.record.data = next;
	if (visible !== undefined) showShape(drawing, object, visible);
}

/** Set the shape's own hidden property to match the `NOTE`. */
function showShape(drawing: Drawing, object: number, visible: boolean): void {
	const part = partBefore(drawing, object);
	const [start] = drawing.shapeAt(part.end);
	const data = drawing.bytes.slice(part.start, part.end);
	const view = viewOf(data);
	for (let at = start + 8 - part.start; at >= 0 && at + 8 <= data.length; ) {
		const size = view.getUint32(at + 4, true);
		if (view.getUint16(at + 2, true) === 0xf00b) {
			const count = view.getUint16(at, true) >>> 4;
			for (let i = 0; i < count && at + 14 + i * 6 <= data.length; i++) {
				const property = at + 8 + i * 6;
				if (view.getUint16(property, true) !== 0x03bf) continue;
				const value = view.getUint32(property + 2, true);
				view.setUint32(property + 2, ((value & ~0x02) | 0x00020000 | (visible ? 0 : 2)) >>> 0, true);
				drawing.replace(part.record, data);
				return;
			}
		}
		at += 8 + size;
	}
}

/** The `MSODRAWING` run that introduces an object. */
function partBefore(drawing: Drawing, object: number): Drawing['parts'][number] {
	const { records, parts } = drawing;
	let at = object - 1;
	while (at > 0 && records[at]!.op === CONTINUE) at--;
	return parts.find((part) => part.record === records[at]) ?? refuse('drawing-layout-not-supported');
}

function addComment(
	editor: XlsWorkbookEditor,
	tab: number,
	drawing: Drawing,
	row: number,
	col: number,
	{ text, author = '', visible = false }: XlsCommentInput,
): void {
	const { records } = drawing;
	const objects = editor.records(tab, OBJ).map((record) => {
		if (record.data.length < 8) refuse('malformed-records');
		return viewOf(record.data).getUint16(6, true);
	});
	const id = Math.max(0, ...objects) + 1;
	if (id > 0xffff) refuse('object-limit');
	const font = editor.styles.font(0, {
		name: 'Tahoma',
		size: 9,
		bold: false,
		italic: false,
		underline: 'none',
		strike: false,
		color: { index: 81 },
	}).index;
	const group = new DrawingGroup(editor);
	const isNew = drawing.parts.length === 0;
	const ids = group.allocate(isNew ? undefined : drawing.id);
	const shape = noteShape(ids.shape, row, col, visible);
	const size = shape.length + 8;
	const at = drawing.end();
	let lead = shape;
	if (isNew) {
		const root = art(new ByteWriter(), 0x0f, DG_CONTAINER, 24 + 48 + size);
		art(root, ids.drawing << 4, FDG, 8).u32(2).u32(ids.shape);
		art(root, 0x0f, SPGR_CONTAINER, 48 + size);
		art(root, 0x0f, 0xf004, 40);
		art(root, 1, 0xf009, 16).bytes(new Uint8Array(16));
		art(root, 2, 0xf00a, 8).u32(ids.shape - 1).u32(5);
		lead = root.bytes(shape).done();
	} else {
		drawing.grow(size, ids.shape);
	}
	// A stable id for the note: the drawing, shape and cell it belongs to.
	const guid = new ByteWriter().u32(ids.shape).u16(ids.drawing).u16(0x4000).u16(0x0080 | col);
	const object = new ByteWriter()
		.u16(0x15)
		.u16(0x12)
		.u16(NOTE_OBJECT)
		.u16(id)
		.u16(0x4011)
		.bytes(new Uint8Array(12))
		.u16(0x0d)
		.u16(0x16)
		.bytes(guid.u32(row).u16(id).done())
		.bytes(new Uint8Array(6))
		.u32(0)
		.done();
	const textBox = art(new ByteWriter(), 0, 0xf00d, 0).done();
	const head = new ByteWriter().u16(0x0212).bytes(new Uint8Array(16)).done();
	records.splice(
		at,
		0,
		rec(MSODRAWING, lead),
		rec(OBJ, object),
		rec(MSODRAWING, textBox),
		...textRecords(head, text, font),
	);
	const notes = editor.records(tab, NOTE);
	const after = notes.length ? records.indexOf(notes.at(-1)!) + 1 : new Drawing(editor, tab).end();
	records.splice(after, 0, rec(NOTE, noteRecord(row, col, visible, id, author)));
	group.write();
}

/** Remove the comment of a cell with its shape. */
export function removeComment(
	editor: XlsWorkbookEditor,
	tab: number,
	row: number,
	col: number,
): void {
	const note = findNote(editor, tab, row, col);
	if (!note) refuse('comment-not-found');
	const drawing = new Drawing(editor, tab);
	const { records, parts } = drawing;
	const object = objectIndex(drawing, note.id);
	const text = textIndex(drawing, object);
	// The shape spans the part before its object and the part before its text.
	const own = [partBefore(drawing, object), partBefore(drawing, text)];
	const [start, end] = drawing.shapeAt(own[0]!.end);
	const dropped = new Set<XlsRec>([records[object]!, note.record]);
	for (let i = 0; i < recordSpan(records, text); i++) dropped.add(records[text + i]!);
	for (const record of editor.records(tab, MSODRAWINGSELECTION)) dropped.add(record);
	let carried: Uint8Array = new Uint8Array();
	for (const part of parts) {
		const kept = new ByteWriter()
			.bytes(carried)
			.bytes(drawing.bytes.subarray(part.start, clamp(start, part)))
			.bytes(drawing.bytes.subarray(clamp(end, part), part.end))
			.done();
		carried = new Uint8Array();
		// Without an object after it, the rest of a part leads into the next one.
		if (own.includes(part) && part !== parts.at(-1)) {
			carried = kept;
			drawing.replace(part.record, new Uint8Array());
		} else if (own.includes(part) || kept.length !== part.end - part.start) {
			drawing.replace(part.record, kept);
		}
	}
	records.splice(0, records.length, ...records.filter((record) => !dropped.has(record)));
	const first = editor.records(tab, MSODRAWING)[0];
	if (!first || first.data.length < 32) refuse('drawing-layout-not-supported');
	resizeContainers(first.data = first.data.slice(), start - end, -1);
	const group = new DrawingGroup(editor);
	group.count(-1);
	group.write();
}

const clamp = (offset: number, part: { start: number; end: number }): number =>
	Math.min(part.end, Math.max(part.start, offset));

/** Change the lengths of the drawing's outer containers and its shape count. */
function resizeContainers(head: Uint8Array, delta: number, shapes: number): void {
	const view = viewOf(head);
	view.setUint32(4, view.getUint32(4, true) + delta, true);
	view.setUint32(28, view.getUint32(28, true) + delta, true);
	view.setUint32(16, view.getUint32(16, true) + shapes, true);
}
