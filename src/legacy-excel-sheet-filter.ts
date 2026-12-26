/**
 * Changes the `AutoFilter` of a sheet: `AUTOFILTERINFO`, one `AUTOFILTER` for each filtered column,
 * the arrows over the columns, and the hidden name that holds the range (MS-XLS 2.1.7.20.4).
 *
 * @module legacy-excel-sheet-filter
 */
import {
	AUTO_FILTER_12, AUTO_FILTER_CRITERIA, encodeFilter, extendedRecords, readExtendedFilter, readFilterBody, type XlsFilter,
} from './legacy-excel-auto-filter.js';
import { XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { addDropDown } from './legacy-excel-drop-down.js';
import { applyFilters, filterCells, filterContext } from './legacy-excel-filter-rows.js';
import { AUTO_FILTER, FILTER_INFO, FILTER_MODE, filterRange, NAME, SHEET_FILTER_OPS } from './legacy-excel-sheet-filter-read.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { checkRange, overlaps, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsName, XlsRange, XlsWorkbook } from './legacy-excel-workbook-types.js';

export { filterRange, readSheetFilter, SHEET_FILTER_OPS, type XlsSheetFilter, type XlsSheetFilterColumn } from './legacy-excel-sheet-filter-read.js';

const DROP_DOWN = 0x14;
const FILTER_KIND = 3;


export interface XlsSheetFilterInput {
	/** Filters by column of the sheet, counted from 0. */
	filters?: Readonly<Record<number, XlsFilter>>;
	/** The time that filters such as `today` work with; the present unless given. */
	now?: Date;
}

/** Whether an object is the arrow of a filter. */
function isArrow(obj: XlsRec | undefined): boolean {
	if (!obj || obj.data.length < 6 || viewOf(obj.data).getUint16(4, true) !== DROP_DOWN) return false;
	const view = viewOf(obj.data);
	for (let at = 0; at + 4 <= obj.data.length; at += 4 + view.getUint16(at + 2, true))
		if (view.getUint16(at, true) === 0x13) return obj.data[at + 11] === FILTER_KIND;
	return false;
}

function removeFilter(editor: XlsWorkbookEditor, workbook: XlsWorkbook, tab: number): boolean {
	const { records } = editor.sheet(tab);
	if (!records.some(({ op }) => op === FILTER_INFO)) return false;
	const range = filterRange(workbook.names, tab) ?? refuse('filter-not-supported');
	const listed = new Set<XlsRec>();
	records.forEach((record, index) => {
		if (record.op !== AUTO_FILTER_12) return;
		const found = readExtendedFilter(records, index);
		if (!found) refuse('filter-not-supported');
		if (found.list !== undefined) for (const item of records.slice(index, index + found.span)) listed.add(item);
	});
	const filtered = records.some(({ op }) => op === FILTER_MODE);
	const kept = records.filter((record) => !SHEET_FILTER_OPS.has(record.op) || listed.has(record));
	records.splice(0, records.length, ...kept);
	const drawing = new XlsDrawing(records);
	const arrows = drawing.shapes().filter(({ obj }) => isArrow(obj));
	if (arrows.length) {
		const group = new XlsDrawingGroup(editor.stream.globals);
		for (const arrow of arrows) group.forget(drawing.remove(arrow).length);
		drawing.write();
		group.write();
	}
	if (filtered) applyFilters(editor, workbook, tab, { ...range, firstRow: range.firstRow + 1 }, new Map(), filterContext(editor, workbook, new Date()));
	const { references } = editor;
	const entry = references.names().find(({ sheet, name }) => sheet === tab && name === NAME);
	if (entry) references.removeEntries([entry]);
	return true;
}

/** Give the sheet a filter in place of the one it has, or with `null` none. */
export function setSheetFilter(editor: XlsWorkbookEditor, workbook: XlsWorkbook, tab: number, range: XlsRange | null, input: XlsSheetFilterInput): void {
	const had = removeFilter(editor, workbook, tab);
	if (!range) return had ? undefined : refuse('filter-not-found');
	const area = checkRange(range);
	if (area.lastRow === area.firstRow) refuse('invalid-range');
	const sheet = workbook.sheets[tab]!;
	if (sheet.lists?.some((list) => overlaps(list.range, area))) refuse('list-overlap');
	if (sheet.pivotTables?.some((table) => overlaps(table.range, area))) refuse('pivot-table-overlap');
	const context = filterContext(editor, workbook, input.now ?? new Date());
	const data = { ...area, firstRow: area.firstRow + 1 };
	const filters = new Map<number, XlsFilter>();
	for (const [key, filter] of Object.entries(input.filters ?? {})) {
		const col = Number(key);
		if (!Number.isInteger(col) || col < area.firstCol || col > area.lastCol) refuse('invalid-filter');
		filters.set(col, filter);
	}
	const added: XlsRec[] = [];
	if (filters.size) added.push(rec(FILTER_MODE, new Uint8Array()));
	added.push(rec(FILTER_INFO, new ByteWriter().u16(area.lastCol - area.firstCol + 1).done()));
	for (const [col, filter] of [...filters].sort(([a], [b]) => a - b)) {
		const column = col - area.firstCol;
		const { body, extended } = encodeFilter(filter, filterCells(workbook, tab, data, col), context);
		added.push(rec(AUTO_FILTER, new ByteWriter().u16(column).bytes(body).done()));
		if (extended) added.push(...extendedRecords(extended, column, area, undefined, false));
	}
	const { records } = editor.sheet(tab);
	const at = records.findIndex(({ op }) => op === 0x0200);
	if (at < 0) refuse('malformed-records');
	records.splice(at, 0, ...added);
	for (let col = area.firstCol; col <= area.lastCol; col++)
		addDropDown(editor, tab, area.firstRow, col, { kind: FILTER_KIND, filtered: filters.has(col) });
	if (filters.size) applyFilters(editor, workbook, tab, data, filters, context);
	editor.references.define(NAME, absoluteRange(sheet.name, area), { sheet: tab, hidden: true });
}

function absoluteRange(sheet: string, { firstRow, lastRow, firstCol, lastCol }: XlsRange): string {
	const column = (col: number): string => (col < 26 ? '' : String.fromCharCode(64 + Math.floor(col / 26))) + String.fromCharCode(65 + (col % 26));
	return `'${sheet.replaceAll("'", "''")}'!$${column(firstCol)}$${firstRow + 1}:$${column(lastCol)}$${lastRow + 1}`;
}
