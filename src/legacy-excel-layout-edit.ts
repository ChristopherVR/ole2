/**
 * Worksheet layout edits over an `XlsWorkbookEditor`: merged ranges, row and
 * column sizes, visibility and formats.
 *
 * @module legacy-excel-layout-edit
 */
import { inRange } from './legacy-excel-cell-table.js';
import {
	ByteWriter,
	rec,
	recordSpan,
	refuse,
	viewOf,
	type XlsRec,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { checkRange, overlaps, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

const MERGEDCELLS = 0x00e5;
const COLINFO = 0x007d;
const DEFCOLWIDTH = 0x0055;
const DIMENSIONS = 0x0200;
/** `MERGEDCELLS` holds at most 1026 ranges (MS-XLS 2.4.168). */
const MERGES_PER_RECORD = 1026;

/** Order of the records that follow the cell table (MS-XLS 2.1.7.20.5). */
const TAIL_ORDER: readonly (readonly number[])[] = [
	[0x023e, 0x088b, 0x00a0, 0x0041, 0x001d],
	[0x01aa, 0x01ab],
	[0x0090, 0x0895],
	[0x0099],
	[MERGEDCELLS],
	[0x015f],
	[0x01ad, 0x01b9, 0x0802, 0x0803, 0x0804, 0x0805, 0x0806, 0x0807, 0x0808],
	[0x00ef],
	[0x01b0, 0x01b1, 0x0879, 0x087a, 0x087b],
	[0x01b8, 0x0800],
	[0x01b2, 0x01be],
	[0x01ba],
	[0x0801],
	[0x086c],
	[0x0862],
	[0x0867, 0x0868],
];

const LISTS: ReadonlySet<number> = new Set([0x0871, 0x0872, 0x0878]);

/** Insert records where the worksheet grammar expects a record of type `op`. */
export function insertTail(sheet: XlsSubstream, op: number, added: readonly XlsRec[]): void {
	const rank = TAIL_ORDER.findIndex((group) => group.includes(op));
	const before = new Set(TAIL_ORDER.slice(0, rank + 1).flat());
	const { records } = sheet;
	let depth = 0;
	let at = -1;
	for (let i = 0; i < records.length; i++) {
		if (records[i]!.op === 0x0809) depth++;
		if (records[i]!.op === 0x000a) depth--;
		// A list has its own SORTDATA after it.
		if (depth === 1 && LISTS.has(records[i]!.op)) break;
		if (depth === 1 && before.has(records[i]!.op)) at = i + recordSpan(records, i);
	}
	if (at < 0) refuse('malformed-records');
	records.splice(at, 0, ...added);
}

/** Replace the top-level records of the given types; new ones go where the first old one was. */
export function replaceTail(
	sheet: XlsSubstream,
	ops: readonly number[],
	added: readonly XlsRec[],
): void {
	const { records } = sheet;
	let depth = 0;
	let first = -1;
	for (let i = 0; i < records.length; i++) {
		if (records[i]!.op === 0x0809) depth++;
		if (records[i]!.op === 0x000a) depth--;
		if (depth !== 1 || !ops.includes(records[i]!.op)) continue;
		if (first < 0) first = i;
		records.splice(i, recordSpan(records, i));
		i--;
	}
	if (!added.length) return;
	if (first >= 0) records.splice(first, 0, ...added);
	else insertTail(sheet, ops[0]!, added);
}

export function writeMerges(editor: XlsWorkbookEditor, tab: number, merges: readonly XlsRange[]): void {
	const records: XlsRec[] = [];
	for (let at = 0; at < merges.length; at += MERGES_PER_RECORD) {
		const part = merges.slice(at, at + MERGES_PER_RECORD);
		const out = new ByteWriter().u16(part.length);
		for (const { firstRow, lastRow, firstCol, lastCol } of part)
			out.u16(firstRow).u16(lastRow).u16(firstCol).u16(lastCol);
		records.push(rec(MERGEDCELLS, out.done()));
	}
	replaceTail(editor.sheet(tab), [MERGEDCELLS], records);
	editor.mergesChanged(tab);
}

/** Replace the merged ranges of a sheet; the caller looks after the cells. */
export function mergeRanges(editor: XlsWorkbookEditor, tab: number, change: (merges: readonly XlsRange[]) => readonly XlsRange[]): void {
	const old = editor.merges(tab);
	const next = change(old);
	if (next.length !== old.length) writeMerges(editor, tab, next);
}

/**
 * Merge a range. Only its top-left cell stays visible, so other cells with
 * content are refused unless `discard` blanks them (Excel always does).
 */
export function mergeCells(
	editor: XlsWorkbookEditor,
	tab: number,
	range: XlsRange,
	discard: boolean,
): void {
	const area = checkRange(range);
	const { firstRow, lastRow, firstCol, lastCol } = area;
	if (firstRow === lastRow && firstCol === lastCol) refuse('invalid-range');
	const merges = editor.merges(tab);
	if (merges.some((merge) => overlaps(merge, area))) refuse('merge-overlap');
	const table = editor.table(tab);
	for (const item of [...table.items()]) {
		if (item.row < firstRow || item.row > lastRow) continue;
		const { op } = item.records[0]!;
		if (op === 0x0201 || op === 0x00be) continue;
		for (let col = Math.max(item.first, firstCol); col <= Math.min(item.last, lastCol); col++) {
			if (item.row === firstRow && col === firstCol) {
				if (item.records.some((record) => record.op === 0x0221)) refuse('array-formula-range');
				continue;
			}
			if (!discard) refuse('merge-would-discard-cells');
			editor.setCell(tab, item.row, col, { value: null });
		}
	}
	writeMerges(editor, tab, [...merges, area]);
}

/** Remove one merged range, given exactly or by any cell inside it. */
export function unmergeCells(
	editor: XlsWorkbookEditor,
	tab: number,
	at: { row: number; col: number },
): void {
	const merges = editor.merges(tab);
	const next = merges.filter((merge) => !inRange(merge, at.row, at.col));
	if (next.length === merges.length) refuse('merge-not-found');
	writeMerges(editor, tab, next);
}

export interface XlsRowPatch {
	/** Height in points (0 to 409.5); `null` returns to the automatic default height. */
	height?: number | null;
	hidden?: boolean;
	/** 0 to 7. */
	outlineLevel?: number;
	/** Cell format for the row's empty cells; `null` removes it. */
	xf?: number | null;
}

export function setRow(
	editor: XlsWorkbookEditor,
	tab: number,
	row: number,
	patch: XlsRowPatch,
): void {
	if (!Number.isInteger(row) || row < 0 || row > 65535) refuse('invalid-cell-coordinate');
	const record = editor.table(tab).rowRecord(row);
	const data = record.data.slice();
	const view = viewOf(data);
	let flags = view.getUint16(12, true);
	const { height, hidden, outlineLevel, xf } = patch;
	if (height === null) {
		const defaults = editor.records(tab, 0x0225)[0]?.data;
		view.setUint16(6, defaults && defaults.length >= 4 ? viewOf(defaults).getUint16(2, true) : 255, true);
		flags &= ~0x40;
	} else if (height !== undefined) {
		if (!Number.isFinite(height) || height < 0 || height > 409.5) refuse('invalid-row-height');
		view.setUint16(6, Math.round(height * 20), true);
		flags |= 0x40;
	}
	if (hidden !== undefined) flags = (flags & ~0x20) | (hidden ? 0x20 : 0);
	if (outlineLevel !== undefined) {
		flags = (flags & ~0x07) | checkOutline(outlineLevel);
		growGutter(editor, tab, 'row', outlineLevel);
	}
	if (xf !== undefined) {
		const format = xf ?? editor.styles.defaultFormat();
		if (!editor.styles.isCellFormat(format)) refuse('cell-format-not-found');
		view.setUint16(14, (view.getUint16(14, true) & 0xf000) | format, true);
		flags = (flags & ~0x80) | (xf === null ? 0 : 0x80);
	}
	view.setUint16(12, flags, true);
	record.data = data;
}

export interface XlsColumnPatch {
	/** Width in characters (0 to 255); `null` returns to the sheet's default width. */
	width?: number | null;
	hidden?: boolean;
	/** 0 to 7. */
	outlineLevel?: number;
	/** Cell format for the columns' empty cells; `null` removes it. */
	xf?: number | null;
}

interface Column {
	width: number;
	xf: number;
	flags: number;
	tail: number;
}

function checkOutline(level: number): number {
	if (!Number.isInteger(level) || level < 0 || level > 7) refuse('invalid-outline-level');
	return level;
}

/** `GUTS` records how many outline levels the sheet shows. */
function growGutter(editor: XlsWorkbookEditor, tab: number, axis: 'row' | 'col', level: number): void {
	const record = editor.records(tab, 0x0080)[0];
	if (!record || record.data.length !== 8 || level === 0) return;
	const at = axis === 'row' ? 4 : 6;
	const data = record.data.slice();
	const view = viewOf(data);
	view.setUint16(at, Math.max(view.getUint16(at, true), level + 1), true);
	record.data = data;
}

/** Default column width in 1/256 characters, including Excel's cell padding. */
function defaultWidth(editor: XlsWorkbookEditor, tab: number): number {
	const standard = editor.records(tab, 0x0099)[0]?.data;
	if (standard && standard.length >= 2) return viewOf(standard).getUint16(0, true);
	const characters = editor.records(tab, DEFCOLWIDTH)[0]?.data;
	return ((characters && characters.length >= 2 ? viewOf(characters).getUint16(0, true) : 8) * 256) + 182;
}

export function setColumns(
	editor: XlsWorkbookEditor,
	tab: number,
	firstCol: number,
	lastCol: number,
	patch: XlsColumnPatch,
): void {
	checkRange({ firstRow: 0, lastRow: 0, firstCol, lastCol });
	const sheet = editor.sheet(tab);
	const columns: (Column | undefined)[] = Array.from({ length: 256 }, () => undefined);
	const existing = editor.records(tab, COLINFO);
	for (const { data } of existing) {
		if (data.length < 10) refuse('malformed-records');
		const view = viewOf(data);
		const first = view.getUint16(0, true);
		const last = Math.min(view.getUint16(2, true), 255);
		for (let col = first; col <= last; col++) {
			if (columns[col]) refuse('malformed-records');
			columns[col] = {
				width: view.getUint16(4, true),
				xf: view.getUint16(6, true),
				flags: view.getUint16(8, true),
				tail: data.length >= 12 ? view.getUint16(10, true) : 0,
			};
		}
	}
	const { width, hidden, outlineLevel, xf } = patch;
	if (width !== undefined && width !== null && !(width >= 0 && width <= 255))
		refuse('invalid-column-width');
	if (outlineLevel !== undefined) checkOutline(outlineLevel);
	if (xf !== undefined && xf !== null && !editor.styles.isCellFormat(xf))
		refuse('cell-format-not-found');
	for (let col = firstCol; col <= lastCol; col++) {
		const column = { ...(columns[col] ?? newColumn(editor, tab)) };
		if (width === null) {
			column.width = defaultWidth(editor, tab);
			column.flags &= ~0x06;
		} else if (width !== undefined) {
			column.width = Math.round(width * 256);
			column.flags = (column.flags & ~0x04) | 0x02;
		}
		if (hidden !== undefined) column.flags = (column.flags & ~1) | (hidden ? 1 : 0);
		if (outlineLevel !== undefined) column.flags = (column.flags & ~0x0700) | (outlineLevel << 8);
		if (xf !== undefined) column.xf = xf ?? editor.styles.defaultFormat();
		columns[col] = column;
	}
	if (outlineLevel !== undefined) growGutter(editor, tab, 'col', outlineLevel);
	const records: XlsRec[] = [];
	for (let col = 0; col < 256; col++) {
		const column = columns[col];
		if (!column) continue;
		let last = col;
		while (last < 255 && sameColumn(columns[last + 1], column)) last++;
		records.push(
			rec(
				COLINFO,
				new ByteWriter()
					.u16(col)
					.u16(last)
					.u16(column.width)
					.u16(column.xf)
					.u16(column.flags)
					.u16(column.tail)
					.done(),
			),
		);
		col = last;
	}
	const kept = sheet.records.filter((record) => !existing.includes(record));
	let at = kept.findIndex((record) => record.op === DEFCOLWIDTH) + 1;
	if (at === 0) at = kept.findIndex((record) => record.op === DIMENSIONS);
	if (at < 0) refuse('malformed-records');
	kept.splice(at, 0, ...records);
	sheet.records.splice(0, sheet.records.length, ...kept);
}

function newColumn(editor: XlsWorkbookEditor, tab: number): Column {
	return { width: defaultWidth(editor, tab), xf: editor.styles.defaultFormat(), flags: 0, tail: 0 };
}

function sameColumn(a: Column | undefined, b: Column): boolean {
	return a !== undefined && a.width === b.width && a.xf === b.xf && a.flags === b.flags && a.tail === b.tail;
}
