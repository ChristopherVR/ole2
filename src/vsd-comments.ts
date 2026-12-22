/** Comments on a page and its shapes, and the people who wrote them. */
import { storeVsdFormulaText } from './vsd-cell-edit.js';
import { readVsdStoredCell } from './vsd-cell-values.js';
import { vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdListIds,
	type VsdChunk,
} from './vsd-chunks.js';
import { vsdPlaceOf } from './vsd-connections.js';
import { firstVsdString } from './vsd-format.js';
import { countVsdList } from './vsd-geometry-edit.js';
import { VsdError } from './vsd-reader.js';
import { changeVsdRecordLinks, f64, joinBytes, u32, vsdFormula, vsdFormulaCode as code, vsdList } from './vsd-records.js';
import { editVsdSheets, newVsdRecord, type VsdPageSheets } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const LIST = 0x75;
const COMMENT = 0xc6;
const REVIEWERS = 0x74;
const REVIEWER = 0xc5;
const SECTION = 0xf6;
const SHAPE_AT = 39;
const REVIEWER_AT = 18;
const NUMBER_AT = 22;
const DATE_AT = 24;
const NEXT_NUMBER_AT = 16;
const HEAD = 57;
const NO_TEXT = 0xfffffffd;
const NO_SHAPE = 0xffffffff;
const UNIT_DATE = 0x28;
const DAY = 86_400_000;
/** Days between the start of Visio's calendar and that of JavaScript. */
const EPOCH = 25_569;
const MAX_COMMENTS = 10_000;

export interface VsdComment {
	/** Position in `page.comments`. */
	readonly index: number;
	readonly text: string;
	readonly author: string;
	readonly initials: string;
	/** When it was written or last changed. */
	readonly date: Date;
	/** The shape it is about; absent for a comment on the page. */
	readonly shapeId?: number;
	/** Place of the marker on the page. */
	readonly x: number;
	readonly y: number;
}

export interface VsdNewComment {
	readonly text: string;
	readonly author: string;
	/** Taken from the name when left out. */
	readonly initials?: string;
	readonly date?: Date;
	readonly shapeId?: number;
}
export type VsdCommentChanges = Partial<Pick<VsdNewComment, 'text' | 'date'>>;

interface Stored {
	readonly chunk: VsdChunk;
	readonly data: Uint8Array;
}

/** Records of a list in order. */
function records(sheet: VsdSheet, listType: number, type: number, size: number): Stored[] {
	const list = sheet.first(listType);
	if (!list) return [];
	const { bytes } = sheet.block;
	const rows = sheet.children(list).filter((chunk) => chunk.type === type);
	return readVsdListIds(bytes, list).ids.flatMap((id) => {
		const chunk = rows.find((item) => item.id === id);
		const data = chunk && vsdChunkData(bytes, chunk);
		if (data && data.length < size) throw new VsdError('cell-bounds');
		return chunk && data ? [{ chunk, data }] : [];
	});
}

const comments = (sheet: VsdSheet): Stored[] => records(sheet, LIST, COMMENT, HEAD);
const reviewers = (sheet: VsdSheet): Stored[] => records(sheet, REVIEWERS, REVIEWER, 20);
const reviewerId = (data: Uint8Array): number => dataView(data).getUint32(12, true);

function textIn(sheet: VsdSheet, type: number, data: Uint8Array, cell: number): string {
	const constant = firstVsdString(type, data, cell);
	if (constant !== undefined || type === REVIEWER) return constant ?? '';
	const { value } = readVsdStoredCell(type, data, cell, (index) => sheet.textAt(index));
	return value.kind === 'text' ? value.value : '';
}

export function readVsdComments(sheets: VsdPageSheets): readonly VsdComment[] {
	if (!sheets.page.sheetRecord) return Object.freeze([]);
	const page = sheets.get(0);
	const found = comments(page);
	const people = found.length ? reviewers(sheets.document()) : [];
	return Object.freeze(
		found.map(({ data }, index) => {
			const view = dataView(data);
			const person = people.find((item) => reviewerId(item.data) === view.getUint32(REVIEWER_AT, true))?.data;
			const name = (cell: number): string => (person ? textIn(page, REVIEWER, person, cell) : '');
			const shapeId = view.getUint32(SHAPE_AT, true);
			return Object.freeze({
				index,
				text: textIn(page, COMMENT, data, 5),
				author: name(0),
				initials: name(1),
				date: new Date(Math.round(((view.getFloat64(DATE_AT + 1, true) - EPOCH) * DAY) / 1000) * 1000),
				...(shapeId === NO_SHAPE ? {} : { shapeId }),
				x: view.getFloat64(1, true),
				y: view.getFloat64(10, true),
			});
		}),
	);
}

function checkText(value: unknown, reason = 'invalid-comment'): string {
	if (typeof value !== 'string' || /[\u0000\ufffc-\uffff]|\p{Surrogate}/u.test(value)) throw new VsdError(reason);
	return value;
}

/** Visio keeps whole seconds. */
function serial(date: unknown): number {
	const time = date instanceof Date ? date.getTime() : NaN;
	const days = Math.round(time / 1000) / 86_400 + EPOCH;
	if (!(days >= 0 && days < 2_958_466)) throw new VsdError('invalid-comment');
	return days;
}

/** `DATETIME(…)` in the cell of a date. */
const dateFormula = (days: number): Uint8Array =>
	vsdFormula(4, Uint8Array.of(UNIT_DATE), f64(days), Uint8Array.of(0x81, 1, 0, 0, 0, 0x8e, 0, 0, 0x40));

/** Add a record to a list of a sheet, and the list itself when it is missing. */
function append(sheet: VsdSheet, listType: number, type: number, data: Uint8Array): void {
	const { bytes } = sheet.block;
	const { header } = sheet;
	const list = sheet.first(listType);
	if (list) {
		const { ids } = readVsdListIds(bytes, list);
		if (ids.length >= MAX_COMMENTS) throw new VsdError('row-budget');
		sheet.splice(replaceVsdListIds(bytes, list, [...ids, list.list], list.list + 1), {
			offset: sheet.children(list).at(-1)?.end ?? list.end,
			remove: 0,
			insert: newVsdRecord(type, list.list, data, list.level + 1),
		});
		return;
	}
	const level = header.level + 1;
	sheet.splice(countVsdList(bytes, header), {
		offset: sheet.chunks.at(-1)?.end ?? header.end,
		remove: 0,
		insert: joinBytes([vsdList(listType, header.list, level, [0], 1), newVsdRecord(type, 0, data, level + 1)]),
	});
}

/** The writer's id and the next number of a comment, entering a new writer. */
function enterReviewer(sheets: VsdPageSheets, author: string, initials: string) {
	const sheet = sheets.document();
	const people = reviewers(sheet);
	const known = people.find(({ data }) => textIn(sheet, REVIEWER, data, 0) === author);
	if (known) {
		const next = new Uint8Array(known.data);
		const view = dataView(next);
		const number = view.getUint32(NEXT_NUMBER_AT, true);
		view.setUint32(NEXT_NUMBER_AT, number + 1, true);
		sheet.replace(known.chunk, next);
		return { id: reviewerId(next), number };
	}
	const id = Math.max(0, ...people.map(({ data }) => reviewerId(data))) + 1;
	const color = { red: 255, green: 0, blue: 0 };
	const word = (value: number): Uint8Array => Uint8Array.of(0x62, value, 0);
	append(
		sheet,
		REVIEWERS,
		REVIEWER,
		joinBytes([
			u32(NO_TEXT, NO_TEXT),
			Uint8Array.of(sheets.colorIndex(color), 255, 0, 0),
			u32(id, 2),
			new Uint8Array(14),
			Uint8Array.of(1, 0x18, 0, 0),
			vsdFormula(0, code.text(author)),
			vsdFormula(1, code.text(initials)),
			vsdFormula(2, word(255), word(0), word(0), Uint8Array.of(0x7a, 0x83, 0, 0, 0x40)),
		]),
	);
	return { id, number: 1 };
}

/** Where Visio puts a marker: the corner of the shape, or a corner of the page. */
function place(sheets: VsdPageSheets, shapeId: number | undefined, count: number): readonly [number, number] {
	const step = 0.25 * count;
	if (shapeId === undefined) return [0.25, 0.5 + step];
	const { width, height, toPage } = vsdPlaceOf(sheets, sheets.get(shapeId), false);
	const corner = toPage(width, height);
	return [corner.x + step, corner.y - step];
}

function commentData(
	[x, y]: readonly [number, number],
	reviewer: { readonly id: number; readonly number: number },
	days: number,
	shapeId: number | undefined,
	text: string,
): Uint8Array {
	const head = new Uint8Array(HEAD);
	const view = dataView(head);
	head.set(joinBytes([Uint8Array.of(0x40), f64(x), Uint8Array.of(0x40), f64(y), u32(reviewer.id)]));
	view.setUint16(NUMBER_AT, reviewer.number, true);
	head.set(joinBytes([Uint8Array.of(UNIT_DATE), f64(days), u32(NO_TEXT), Uint8Array.of(9, 4)]), DATE_AT);
	view.setUint32(SHAPE_AT, shapeId ?? NO_SHAPE, true);
	return joinBytes([
		head,
		Uint8Array.of(1, 0xcf, 0, 0),
		vsdFormula(5, code.text(text)),
		dateFormula(days),
	]);
}

/** A text with quotation marks is kept among the page's texts as well. */
function settleText(input: Uint8Array, pageId: number, index: number, text: string): Uint8Array {
	if (!text.includes('"')) return input;
	return editVsdSheets(input, pageId, (sheets) => {
		const address = { section: SECTION, row: index, cell: 5 };
		storeVsdFormulaText(sheets, sheets.get(0), address, `"${text.replaceAll('"', '""')}"`);
	});
}

export function addVsdComment(
	input: Uint8Array,
	pageId: number,
	comment: VsdNewComment,
): { bytes: Uint8Array; id: number } {
	const text = checkText(comment.text);
	const author = checkText(comment.author);
	if (!author.trim() || author.length > 255) throw new VsdError('invalid-comment');
	const { shapeId, date = new Date() } = comment;
	const letters = author.split(/\s+/).map((word) => word.slice(0, 1)).join('');
	const initials = checkText(comment.initials ?? letters);
	const days = serial(date);
	let index = 0;
	const bytes = editVsdSheets(input, pageId, (sheets) => {
		const page = sheets.get(0);
		if (shapeId !== undefined) sheets.get(shapeId);
		const found = comments(page);
		index = found.length;
		const about = shapeId ?? NO_SHAPE;
		const same = found.filter(({ data }) => dataView(data).getUint32(SHAPE_AT, true) === about);
		const at = place(sheets, shapeId, same.length);
		const reviewer = enterReviewer(sheets, author, initials);
		append(page, LIST, COMMENT, commentData(at, reviewer, days, shapeId, text));
	});
	return { bytes: settleText(bytes, pageId, index, text), id: index };
}

export function editVsdComment(
	input: Uint8Array,
	pageId: number,
	index: number,
	changes: VsdCommentChanges,
): Uint8Array {
	const text = changes.text === undefined ? undefined : checkText(changes.text);
	const days = serial(changes.date ?? new Date());
	const bytes = editVsdSheets(input, pageId, (sheets) => {
		const page = sheets.get(0);
		const found = comments(page)[index];
		if (!found) throw new VsdError('missing-comment');
		const next = changeVsdRecordLinks(COMMENT, found.data, {
			formula: ({ cell, bytes: formula }) =>
				cell === 4 || (cell === 5 && text !== undefined) ? undefined : formula,
		});
		dataView(next).setFloat64(DATE_AT + 1, days, true);
		if (text !== undefined) dataView(next).setUint32(33, NO_TEXT, true);
		page.replace(
			found.chunk,
			joinBytes([next, ...(text === undefined ? [] : [vsdFormula(5, code.text(text))]), dateFormula(days)]),
		);
	});
	return text === undefined ? bytes : settleText(bytes, pageId, index, text);
}

function remove(page: VsdSheet, gone: readonly VsdChunk[]): void {
	const list = page.first(LIST);
	if (!list || !gone.length) return;
	const { bytes } = page.block;
	const ids = new Set(gone.map((chunk) => chunk.id));
	page.splice(
		replaceVsdListIds(bytes, list, readVsdListIds(bytes, list).ids.filter((id) => !ids.has(id))),
		...gone.map(removeVsdChunk),
	);
}

export function deleteVsdComment(input: Uint8Array, pageId: number, index: number): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		const page = sheets.get(0);
		const found = comments(page)[index];
		if (!found) throw new VsdError('missing-comment');
		remove(page, [found.chunk]);
	});
}

/** Delete the comments on shapes that go. */
export function deleteVsdShapeComments(input: Uint8Array, pageId: number, shapes: ReadonlySet<number>): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		if (!sheets.page.sheetRecord) return;
		const page = sheets.get(0);
		const about = ({ data }: Stored): boolean => shapes.has(dataView(data).getUint32(SHAPE_AT, true));
		remove(page, comments(page).filter(about).map(({ chunk }) => chunk));
	});
}

/** Give copied shapes the comments of the originals. */
export function copyVsdShapeComments(
	input: Uint8Array,
	pageId: number,
	copies: ReadonlyMap<number, number>,
): Uint8Array {
	let bytes = input;
	editVsdSheets(input, pageId, (sheets) => {
		for (const comment of readVsdComments(sheets)) {
			const { shapeId, author, text, initials, date } = comment;
			const copy = shapeId === undefined ? undefined : copies.get(shapeId);
			if (copy === undefined || !author) continue;
			({ bytes } = addVsdComment(bytes, pageId, { shapeId: copy, author, text, initials, date }));
		}
	});
	return bytes;
}

/** Whether anyone commented on a shape. */
export function hasVsdComments(sheets: VsdPageSheets, shapeId: number): boolean {
	return !!sheets.page.sheetRecord && comments(sheets.get(0)).some(({ data }) => dataView(data).getUint32(SHAPE_AT, true) === shapeId);
}

/** Take comments along with shapes that were moved, turned or resized. */
export function moveVsdComments(sheets: VsdPageSheets): void {
	if (!sheets.page.sheetRecord) return;
	const page = sheets.get(0);
	if (!page.first(LIST)) return;
	for (const { chunk, data } of comments(page)) {
		const id = dataView(data).getUint32(SHAPE_AT, true);
		const shape = sheets.shapes.find((item) => item.id === id);
		if (!shape?.transform) continue;
		const corner = (stored: boolean) => {
			const { width, height, toPage } = vsdPlaceOf(sheets, sheets.get(id), stored);
			return toPage(width, height);
		};
		const [from, to] = [corner(true), corner(false)];
		const [dx, dy] = [to.x - from.x, to.y - from.y];
		if (Math.abs(dx) < 1e-9 && Math.abs(dy) < 1e-9) continue;
		const next = new Uint8Array(data);
		const view = dataView(next);
		view.setFloat64(1, view.getFloat64(1, true) + dx, true);
		view.setFloat64(10, view.getFloat64(10, true) + dy, true);
		page.replace(chunk, next);
	}
}
