/**
 * Inserting and deleting cells, so that the cells below or beside them move, as Excel does when
 * a query returns more or fewer rows. Formulas, names, charts, rules, links, comments, drawing
 * objects, lists and pivot tables follow. What cannot be divided stops the edit, as in Excel.
 *
 * @module legacy-excel-cell-shift
 */
import { readAnchor, SheetGrid, writeAnchor, type XlsAnchor } from './legacy-excel-anchor.js';
import { removeComment } from './legacy-excel-comment-edit.js';
import { isControl } from './legacy-excel-control-read.js';
import { objectId, objectType, XlsDrawing } from './legacy-excel-drawing.js';
import { writeMerges } from './legacy-excel-layout-edit.js';
import { readList, writeList } from './legacy-excel-list-codec.js';
import { isListRecord, joinList, listSpan, splitList } from './legacy-excel-list-record.js';
import { sourceSheet } from './legacy-excel-pivot-names.js';
import { formulaSpans, ptgTokens, visitFormulas, type PtgToken } from './legacy-excel-ptg-rewrite.js';
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { removeObject } from './legacy-excel-shape-edit.js';
import { alongOf, inLane, isCut, joinRanges, MAX_INDEX, moveCell, movePieces, moveReference, moveWith, slide, type ShiftStep } from './legacy-excel-shift.js';
import { refillRules } from './legacy-excel-query-rules.js';
import { readRefs, refsBytes, resizeRules, RULE_RECORDS, shiftRules } from './legacy-excel-shift-rules.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCell, XlsRange, XlsSheet, XlsWorkbook } from './legacy-excel-workbook-types.js';
import { childOf } from './ppt/edit/record-node.js';
import { OA } from './ppt/record-types.js';

const FORMULA = 0x0006;
const NAME = 0x0018;
const NOTE = 0x001c;
const VERTICAL_BREAKS = 0x001a;
const CONSOLIDATED = 0x0051;
const COLUMN_INFO = 0x007d;
const PIVOT_VIEW = 0x00b0;
const PHONETIC = 0x00ef;
const NOTE_OBJECT = 0x19;
const LINK = 0x01b8;
const LINK_TIP = 0x0800;
const ARRAY = 0x0221;
const TABLE = 0x0236;
const SHARED = 0x04bc;
const FEATURE = 0x0868;
const FILTER_12 = new Set([0x087e, 0x087f]);
const SORT = 0x0895;
/** Scenarios, label ranges and published ranges: parts with cells of their own that stay unread. */
const FIXED_PARTS: Readonly<Record<number, string>> = { 0x00af: 'scenarios', 0x015f: 'label-ranges', 0x0801: 'published-ranges' };
const BOF = 0x0809;
const EOF = 0x000a;

/** Why Excel, or this package, does not move the cells; undefined when it does. */
function obstacle(editor: XlsWorkbookEditor, workbook: XlsWorkbook, tab: number, step: ShiftStep): string | undefined {
	const sheet = workbook.sheets[tab]!;
	const hit = (range: XlsRange | undefined): boolean =>
		range !== undefined && (isCut(step, range) || (inLane(step, range) && splits(step, range)));
	for (const { range, table } of editor.arrays(tab)) if (hit(range)) return table ? 'data-table-range' : 'array-formula-range';
	if (sheet.pivotTables?.some(({ range }) => hit(range))) return 'pivot-table-overlap';
	const { autoFilter } = sheet;
	if (autoFilter && (hit(autoFilter.range) || (moves(step, autoFilter.range) && autoFilter.columns.some(({ filter }) => filter)))) return 'filter-overlap';
	// The rows that a filter hides stay where they are.
	if (sheet.lists?.some(({ range, fields }) => moves(step, range) && fields?.some(({ filter }) => filter))) return 'filter-overlap';
	return undefined;
}

/** Whether the cut goes through a range, so that it would grow or shrink. */
function splits(step: ShiftStep, range: XlsRange): boolean {
	const [first, last] = alongOf(step.axis, range);
	const moved = slide([first, last], step.cells, MAX_INDEX[step.axis]);
	return !moved || moved[1] - moved[0] !== last - first;
}

const moves = (step: ShiftStep, range: XlsRange): boolean => inLane(step, range) && alongOf(step.axis, range)[1] >= step.cells.at;

/** Move the cells of a sheet, and everything that belongs to them or refers to them. */
export function shiftCells(editor: XlsWorkbookEditor, workbook: XlsWorkbook, tab: number, step: ShiftStep, own?: { list?: string }): void {
	if (!step.cells.count) {
		if (!step.whole) return;
		unshare(editor, tab);
		shiftFormulas(editor, tab, step);
		resizeRules(step, editor.sheet(tab).records);
		editor.recalculate();
		return;
	}
	const sheet = editor.sheet(tab);
	const { records } = sheet;
	const reason = obstacle(editor, workbook, tab, step);
	if (reason) refuse(reason);
	for (const { op } of records) if (FIXED_PARTS[op]) refuse(`${FIXED_PARTS[op]!}-not-movable`);
	const max = MAX_INDEX[step.axis];
	for (const { row, col, value, formula } of workbook.sheets[tab]!.cells)
		if (step.cells.count > 0 && (value !== null || formula !== undefined) && !moveCell(step, row, col)) refuse('cells-pushed-off-sheet');
	// Comments of deleted cells go before positions change.
	for (const { row, col } of [...workbook.sheets[tab]!.comments])
		if (!moveWith(step, cellRange(row, col), step.references)) removeComment(editor, tab, row, col);

	unshare(editor, tab);
	shiftFormulas(editor, tab, step);
	const { refilled } = step;
	const refill = (): void => refilled && refillRules(records, refilled.next, refilled.row, step.lane);
	if (step.cells.count < 0) refill();
	shiftRules(step, records);
	if (step.cells.count > 0) refill();
	moveMerges(editor, tab, step);
	removeObjects(editor, tab, step);
	moveObjects(editor, tab, step);
	moveLists(records, step, own?.list);
	records.forEach((record) => moveRecord(record, step));
	for (let i = records.length - 1; i >= 0; i--) if ([LINK, LINK_TIP].includes(records[i]!.op) && !records[i]!.data.length) records.splice(i, 1);
	if (step.axis === 'col') moveColumns(records, step, max);
	for (const { op, data } of editor.stream.globals.concat(editor.stream.substreams.flatMap((item) => item.records)))
		if (op === CONSOLIDATED && data.length >= 9) moveSource(editor, tab, step, { op, data });
	moveCells(editor, tab, step);
	editor.recalculate();
}

const cellRange = (row: number, col: number): XlsRange => ({ firstRow: row, lastRow: row, firstCol: col, lastCol: col });

/**
 * A row can have a format for the cells that are not stored. Those move too, so they are stored
 * first; the cells that take their place get the format of the column.
 */
function moveCells(editor: XlsWorkbookEditor, tab: number, step: ShiftStep): void {
	const table = editor.table(tab);
	const formatted = step.axis === 'row' ? [...table.rows].flatMap(([row, { record }]) => (record && viewOf(record.data).getUint16(12, true) & 0x80 ? [row] : [])) : [];
	const lane = Array.from({ length: step.lane[1] - step.lane[0] + 1 }, (_, i) => step.lane[0] + i);
	const inside = formatted.filter((row) => row >= step.cells.at);
	for (const row of inside)
		if (moveCell(step, row, step.lane[0])) for (const col of lane) if (!table.find(row, col)) editor.setFormat(tab, row, col, editor.cellFormat(tab, row, col));
	table.relocate((row, col) => moveCell(step, row, col));
	const columns = (col: number): number => {
		const info = editor.records(tab, COLUMN_INFO).find(({ data }) => data.length >= 10 && col >= viewOf(data).getUint16(0, true) && col <= viewOf(data).getUint16(2, true));
		const xf = info && viewOf(info.data).getUint16(6, true);
		return xf !== undefined && editor.styles.isCellFormat(xf) ? xf : editor.styles.defaultFormat();
	};
	for (const row of inside) for (const col of lane) if (!table.find(row, col)) editor.setFormat(tab, row, col, columns(col));
}

function unshare(editor: XlsWorkbookEditor, tab: number): void {
	editor.bounds().forEach((bound, index) => {
		const sheet = editor.stream.bounds.get(bound);
		if (sheet?.kind !== 0x10) return;
		const shared = sheet.records.filter(({ op }) => op === SHARED);
		const outside = (record: XlsRec): boolean =>
			formulaSpans(record).some(({ start, length }) => ptgTokens(record.data.subarray(start, start + length)).some(({ base }) => base === 0x3a || base === 0x3b));
		if (shared.length && (index === tab || shared.some(outside))) editor.unshareAll(index);
	});
}

/** Let the references of every formula of the workbook follow. */
function shiftFormulas(editor: XlsWorkbookEditor, tab: number, step: ShiftStep): void {
	const { stream, references } = editor;
	const self = references.selfXtis();
	const targets = new Set(references.xtis().flatMap(({ first, last }, i) => (self.has(i) && first === tab && last === tab ? [i] : [])));
	const own = editor.sheet(tab).records;
	const visitor = (local: boolean) => (token: PtgToken, view: DataView, record: XlsRec): void => {
		if (local && RULE_RECORDS.has(record.op)) return;
		const { at, base } = token;
		if (local && (base === 0x01 || base === 0x02)) {
			const next = moveCell(step, view.getUint16(at + 1, true), view.getUint16(at + 3, true));
			if (!next) refuse('array-formula-range');
			view.setUint16(at + 1, next.row, true);
			view.setUint16(at + 3, next.col, true);
			return;
		}
		const near = base === 0x24 || base === 0x25 || base === 0x2c || base === 0x2d;
		const far = base === 0x3a || base === 0x3b;
		if (near ? !local : !far || !targets.has(view.getUint16(at + 1, true))) return;
		// A relative name, or a formula for every row of a list, has no fixed place.
		moveToken(step, token, view, far ? 3 : 1, record.op === NAME || base === 0x2c || base === 0x2d);
	};
	let complete = visitFormulas(stream.globals, visitor(false));
	for (const { records } of stream.substreams) complete = visitFormulas(records, visitor(records === own)) && complete;
	if (!complete) refuse('object-formulas-not-supported');
	for (const record of stream.globals) if (record.op === NAME) moveMemory(record, step);
	for (const record of editor.table(tab).items()) for (const item of record.records) moveMemory(item, step);
	for (const item of editor.table(tab).items()) for (const record of item.records) if (record.op === TABLE) moveInputs(record, step);
}

function moveToken(step: ShiftStep, { at, ptg, base }: PtgToken, view: DataView, skip: number, floating: boolean): void {
	const area = base === 0x25 || base === 0x2d || base === 0x3b;
	const rows = area ? [at + skip, at + skip + 2] : [at + skip];
	const cols = area ? [at + skip + 4, at + skip + 6] : [at + skip + 2];
	const flags = cols.map((place) => view.getUint16(place, true) & 0xc000);
	if (floating && flags.some((flag) => flag !== 0)) return;
	const range = {
		firstRow: view.getUint16(rows[0]!, true), lastRow: view.getUint16(rows.at(-1)!, true),
		firstCol: view.getUint16(cols[0]!, true) & 0xff, lastCol: view.getUint16(cols.at(-1)!, true) & 0xff,
	};
	const next = moveReference(step, range, area);
	if (!next) {
		view.setUint8(at, base >= 0x3a ? ptg + 2 : (ptg & 0x60) | (area ? 0x0b : 0x0a));
		return;
	}
	[next.firstRow, next.lastRow].slice(0, rows.length).forEach((row, i) => view.setUint16(rows[i]!, row, true));
	[next.firstCol, next.lastCol].slice(0, cols.length).forEach((col, i) => view.setUint16(cols[i]!, flags[i]! | col, true));
}

/** The areas that `PtgMemArea` keeps behind the tokens (MS-XLS 2.5.198.63). */
function moveMemory(record: XlsRec, step: ShiftStep): void {
	if (![FORMULA, ARRAY, NAME].includes(record.op)) return;
	const [span] = formulaSpans(record);
	if (!span) return;
	const { data } = record;
	const tokens = ptgTokens(data.subarray(span.start, span.start + span.length));
	if (!tokens.some(({ base }) => base === 0x26)) return;
	const view = viewOf(data);
	const out = new ByteWriter();
	let at = span.start + span.length;
	out.bytes(data.subarray(0, at));
	try {
		for (const { base } of tokens) {
			const from = at;
			if (base === 0x18) at += 4;
			else if (base === 0x20) {
				const count = (view.getUint8(at) + 1) * (view.getUint16(at + 1, true) + 1);
				at += 3;
				for (let i = 0; i < count; i++)
					at += view.getUint8(at) === 2 ? 4 + view.getUint16(at + 1, true) * (view.getUint8(at + 3) & 1 ? 2 : 1) : 9;
			} else if (base === 0x26) {
				const count = view.getUint16(at, true);
				const ranges = readRefs(data, at + 2, count).flatMap((range) => moveReference(step, range) ?? []);
				at += 2 + count * 8;
				out.u16(ranges.length).bytes(refsBytes(ranges));
				continue;
			} else continue;
			if (at > data.length) refuse('malformed-records');
			out.bytes(data.subarray(from, at));
		}
	} catch (error) {
		if (error instanceof RangeError) refuse('malformed-records');
		throw error;
	}
	record.data = out.bytes(data.subarray(at)).done();
}

/** The input cells of a data table (MS-XLS 2.4.313). */
function moveInputs(record: XlsRec, step: ShiftStep): void {
	if (record.data.length < 16) refuse('malformed-records');
	const data = record.data.slice();
	const view = viewOf(data);
	const flags = view.getUint16(6, true);
	const two = (flags & 0x08) !== 0;
	for (const [at, lost] of two ? ([[8, 0x10], [12, 0x20]] as const) : ([[8, 0x10]] as const)) {
		if (flags & lost) continue;
		const next = moveReference(step, cellRange(view.getUint16(at, true), view.getUint16(at + 2, true)));
		if (!next) refuse('data-table-range');
		view.setUint16(at, next.firstRow, true);
		view.setUint16(at + 2, next.firstCol, true);
	}
	record.data = data;
}

function moveMerges(editor: XlsWorkbookEditor, tab: number, step: ShiftStep): void {
	const merges = editor.merges(tab);
	// Excel takes every moved merge apart when one of them cannot be moved as a whole.
	const broken = step.axis === 'row' && merges.some((range) => isCut(step, range));
	const touched = (range: XlsRange): boolean => isCut(step, range) || moves(step, range);
	const next = merges.flatMap((range) => (broken && touched(range) ? [] : (moveWith(step, range, step.cells) ?? [])));
	if (JSON.stringify(next) !== JSON.stringify(merges)) writeMerges(editor, tab, next);
}

/** Excel deletes what moves and sizes with cells that are all deleted. */
function removeObjects(editor: XlsWorkbookEditor, tab: number, step: ShiftStep): void {
	const { axis, lane, references: cut } = step;
	if (cut.count >= 0) return;
	const gone = (at: number): boolean => at >= cut.at && at < cut.at - cut.count;
	for (const { node, grouped, obj, owner } of new XlsDrawing(editor.sheet(tab).records).shapes()) {
		const anchor = !grouped && obj && readAnchor((childOf(node, OA.ClientAnchor) ?? childOf(owner, OA.ClientAnchor))?.data);
		if (!anchor || anchor.placement !== 'moveAndSize' || objectType(obj) === NOTE_OBJECT) continue;
		const side = axis === 'row' ? anchor.from.col : anchor.from.row;
		if (side < lane[0] || side > lane[1] || !gone(anchor.from[axis]) || !gone(anchor.to[axis])) continue;
		// A control can hold values in cells or a file of its own.
		removeObject(editor, tab, objectId(obj), (shape) => !isControl(shape) || refuse('control-in-deleted-cells'));
	}
}

/** Objects follow the cell of their top left corner; comments that of their note. */
function moveObjects(editor: XlsWorkbookEditor, tab: number, step: ShiftStep): void {
	const { records } = editor.sheet(tab);
	const drawing = new XlsDrawing(records);
	const notes = new Map<number, number>();
	const along = step.axis;
	for (const note of editor.records(tab, NOTE)) {
		if (note.data.length < 8) refuse('malformed-records');
		const data = note.data.slice();
		const view = viewOf(data);
		const old = cellRange(view.getUint16(0, true), view.getUint16(2, true));
		const next = moveWith(step, old, step.references) ?? refuse('comment-not-found');
		view.setUint16(0, next.firstRow, true);
		view.setUint16(2, next.firstCol, true);
		note.data = data;
		notes.set(view.getUint16(6, true), alongOf(along, next)[0] - alongOf(along, old)[0]);
	}
	let changed = false;
	const grid = new SheetGrid(editor.stream.globals, records, editor.dpi);
	for (const { node, grouped, obj, owner } of drawing.shapes()) {
		if (grouped) continue;
		const atom = childOf(node, OA.ClientAnchor) ?? childOf(owner, OA.ClientAnchor);
		const anchor = readAnchor(atom?.data);
		if (!atom || !anchor) continue;
		const note = obj && notes.get(objectId(obj));
		const next = note === undefined ? moveAnchor(anchor, step, grid) : carried(anchor, note, along);
		if (next === anchor) continue;
		const bytes = writeAnchor(next);
		bytes.set(atom.data!.subarray(0, 2));
		atom.data = bytes;
		changed = true;
	}
	if (changed) drawing.write();
}

/** The same place in cells further down or to the right. */
function carried(anchor: XlsAnchor, by: number, axis: ShiftStep['axis']): XlsAnchor {
	if (!by) return anchor;
	const moved = (value: number): number => Math.min(MAX_INDEX[axis], Math.max(0, value + by));
	return { ...anchor, from: { ...anchor.from, [axis]: moved(anchor.from[axis]) }, to: { ...anchor.to, [axis]: moved(anchor.to[axis]) } };
}

function moveAnchor(anchor: XlsAnchor, step: ShiftStep, grid: SheetGrid): XlsAnchor {
	const { from, to, placement } = anchor;
	const { axis, references: cut } = step;
	const side = axis === 'row' ? from.col : from.row;
	if (placement === 'free' || side < step.lane[0] || side > step.lane[1]) return anchor;
	const offset = axis === 'row' ? 'y' : 'x';
	const gone = (at: number): boolean => cut.count < 0 && at >= cut.at && at < cut.at - cut.count;
	const point = (corner: XlsAnchor['from']): XlsAnchor['from'] => {
		if (gone(corner[axis])) return { ...corner, [axis]: cut.at, [offset]: 0 };
		const next = corner[axis] >= cut.at ? corner[axis] + cut.count : corner[axis];
		return next > MAX_INDEX[axis] ? refuse('object-outside-sheet') : { ...corner, [axis]: next };
	};
	const start = point(from);
	if (placement === 'moveAndSize') {
		return { from: start, to: point(to), placement };
	}
	if (start[axis] === from[axis] && start[offset] === from[offset]) return anchor;
	const size = grid.bounds(anchor);
	const place = grid.bounds({ from: start, to: start, placement });
	return { ...grid.locate({ ...size, left: place.left, top: place.top }, placement), from: start };
}

/** Lists move as a whole; Excel divides none. */
function moveLists(records: XlsRec[], step: ShiftStep, own: string | undefined): void {
	for (let i = 0; i < records.length; i++) {
		if (!isListRecord(records[i]!.op)) continue;
		const list = readList(joinList(records, i));
		const range = list?.range ?? refuse('list-not-supported');
		// The list of the query itself grows with it.
		const mine = own !== undefined && list!.name.toLowerCase() === own.toLowerCase();
		if (!mine && (isCut(step, range) || (inLane(step, range) && splits(step, range)))) refuse('list-overlap');
		const next = moveWith(step, range, mine ? step.references : step.cells) ?? refuse('list-overlap');
		if (JSON.stringify(next) === JSON.stringify(range)) continue;
		list!.range = next;
		const joined = writeList(list!);
		const parts = splitList(joined.op, joined.data);
		records.splice(i, listSpan(records, i), ...parts);
		i += parts.length - 1;
	}
}

/** Records with one or more ranges and nothing else that moves. */
function moveRecord(record: XlsRec, step: ShiftStep): void {
	const { op, data } = record;
	const patch = (at: number, change: (range: XlsRange) => XlsRange | undefined): void => {
		const [range] = readRefs(data, at, 1);
		const next = change(range!);
		if (!next) {
			record.data = new Uint8Array();
			return;
		}
		record.data = data.slice();
		record.data.set(refsBytes([next]), at);
	};
	if (op === LINK || op === LINK_TIP) patch(op === LINK ? 0 : 2, (range) => moveWith(step, range, step.cells));
	else if (FILTER_12.has(op)) patch(4, (range) => moveWith(step, range, step.cells) ?? refuse('filter-overlap'));
	else if (op === FEATURE || op === PHONETIC) {
		const [countAt, at] = op === FEATURE ? [19, 27] : [4, 6];
		if (data.length < at) refuse('malformed-records');
		const count = viewOf(data).getUint16(countAt, true);
		const ranges = readRefs(data, at, count);
		const next = joinRanges(ranges.flatMap((range) => movePieces(step, range, op === FEATURE ? step.references : step.cells)));
		if (JSON.stringify(ranges) === JSON.stringify(next)) return;
		// A protected range without cells protects nothing; the first of its cells keeps the record valid.
		if (!next.length) refuse('protected-range-in-deleted-cells');
		const out = new ByteWriter().bytes(data.subarray(0, at)).bytes(refsBytes(next)).bytes(data.subarray(at + count * 8)).done();
		viewOf(out).setUint16(countAt, next.length, true);
		record.data = out;
	} else if (op === PIVOT_VIEW) {
		if (data.length < 14) refuse('malformed-records');
		const [range] = readRefs(data, 0, 1);
		const next = moveWith(step, range!, step.cells) ?? refuse('pivot-table-overlap');
		const by = alongOf(step.axis, next)[0] - alongOf(step.axis, range!)[0];
		if (!by) return;
		record.data = data.slice();
		const view = viewOf(record.data);
		record.data.set(refsBytes([next]), 0);
		for (const place of step.axis === 'row' ? [8, 10] : [12]) view.setUint16(place, view.getUint16(place, true) + by, true);
	} else if (op === SORT) moveSort(record, step);
}

/** `SortData`: its range and that of each condition, with 32 bits for each number. */
function moveSort(record: XlsRec, step: ShiftStep): void {
	const data = record.data.slice();
	const view = viewOf(data);
	const patch = (at: number): void => {
		const [firstRow, lastRow, firstCol, lastCol] = [0, 4, 8, 12].map((offset) => view.getUint32(at + offset, true)) as [number, number, number, number];
		const next = moveWith(step, { firstRow, lastRow, firstCol, lastCol }, step.cells) ?? refuse('sorting-not-movable');
		[next.firstRow, next.lastRow, next.firstCol, next.lastCol].forEach((value, i) => view.setUint32(at + i * 4, value, true));
	};
	try {
		patch(14);
		const count = view.getUint32(30, true);
		let at = 38;
		for (let i = 0; i < count; i++) {
			patch(at + 2);
			const length = view.getUint32(at + 26, true);
			at += 30 + (length ? 1 + length * (view.getUint8(at + 30) & 1 ? 2 : 1) : 0);
		}
	} catch (error) {
		if (error instanceof RangeError) refuse('sorting-not-movable');
		throw error;
	}
	record.data = data;
}

/** A pivot table or consolidation that takes its data from the sheet. */
function moveSource(editor: XlsWorkbookEditor, tab: number, step: ShiftStep, { op, data }: XlsRec): void {
	const sheet = sourceSheet({ op, data });
	if (sheet === undefined || sheet.toLowerCase() !== boundSheetName(editor.bounds()[tab]!).toLowerCase()) return;
	const view = viewOf(data);
	const range = { firstRow: view.getUint16(0, true), lastRow: view.getUint16(2, true), firstCol: data[4]!, lastCol: data[5]! };
	const next = moveReference(step, range) ?? refuse('pivot-source-in-deleted-cells');
	view.setUint16(0, next.firstRow, true);
	view.setUint16(2, next.lastRow, true);
	view.setUint8(4, next.firstCol);
	view.setUint8(5, next.lastCol);
}

/** Widths and page breaks of whole columns that move. */
function moveColumns(records: XlsRec[], step: ShiftStep, max: number): void {
	let depth = 0;
	for (let i = 0; i < records.length; i++) {
		const { op, data } = records[i]!;
		if (op === BOF) depth++;
		if (op === EOF) depth--;
		if (depth !== 1 || (op !== COLUMN_INFO && op !== VERTICAL_BREAKS)) continue;
		const copy = data.slice();
		const view = viewOf(copy);
		if (op === COLUMN_INFO) {
			// Column 256 stands for the ones behind the last.
			const last = Math.min(view.getUint16(2, true), max);
			const next = slide([view.getUint16(0, true), last], step.cells, max);
			if (!next) {
				records.splice(i--, 1);
				continue;
			}
			view.setUint16(0, next[0], true);
			view.setUint16(2, next[1], true);
		} else
			for (let at = 2; at + 6 <= copy.length; at += 6) {
				const next = slide([view.getUint16(at, true), view.getUint16(at, true)], step.cells, max);
				if (next) view.setUint16(at, next[0], true);
			}
		records[i] = rec(op, copy);
	}
}

/** Whether every cell came through with its value and format, and no other one changed. */
export function keptCells(before: XlsSheet, after: XlsSheet, step: ShiftStep): boolean {
	const key = (row: number, col: number): number => row * 256 + col;
	const found = new Map(after.cells.map((cell) => [key(cell.row, cell.col), cell]));
	let count = 0;
	const same = (a: XlsCell, b: XlsCell | undefined): boolean =>
		b !== undefined && a.xf === b.xf && JSON.stringify([a.value, a.richText, a.phonetic]) === JSON.stringify([b.value, b.richText, b.phonetic]) && (a.formula === undefined) === (b.formula === undefined);
	for (const cell of before.cells) {
		const place = moveCell(step, cell.row, cell.col);
		if (!place) continue;
		if (!same(cell, found.get(key(place.row, place.col)))) return false;
		count++;
	}
	// Only blank cells with the format of a row can be new.
	const contents = (cells: readonly XlsCell[]): number => cells.filter(({ value, formula }) => value !== null || formula !== undefined).length;
	return count <= after.cells.length && contents(before.cells.filter(({ row, col }) => moveCell(step, row, col))) === contents(after.cells);
}

