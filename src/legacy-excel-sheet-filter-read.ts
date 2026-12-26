/**
 * Reads the `AutoFilter` of a sheet (MS-XLS 2.1.7.20.4).
 *
 * @module legacy-excel-sheet-filter-read
 */
import { AUTO_FILTER_12, AUTO_FILTER_CRITERIA, readExtendedFilter, readFilterBody, type XlsFilter } from './legacy-excel-auto-filter.js';
import { parseFormula } from './legacy-excel-formula-parse.js';
import { viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsName, XlsRange } from './legacy-excel-workbook-types.js';

export const FILTER_MODE = 0x009b;
export const FILTER_INFO = 0x009d;
export const AUTO_FILTER = 0x009e;
export const SHEET_FILTER_OPS: ReadonlySet<number> = new Set([FILTER_MODE, FILTER_INFO, AUTO_FILTER, AUTO_FILTER_12, AUTO_FILTER_CRITERIA]);
export const NAME = '_FilterDatabase';
export interface XlsSheetFilterColumn {
	/** Column of the sheet, from 0. */
	col: number;
	/** False when the column has no button. */
	filterButton: boolean;
	filter?: XlsFilter;
}

/** The filter of a sheet, with one entry for every column of its range. */
export interface XlsSheetFilter {
	/** With the header row. */
	range: XlsRange;
	columns: XlsSheetFilterColumn[];
}

/** The range of a sheet's filter, from its hidden name. */
export function filterRange(names: readonly XlsName[], tab: number): XlsRange | undefined {
	const known = names.find(({ localSheet, name }) => localSheet === tab && name.toLowerCase().endsWith(NAME.toLowerCase()));
	if (!known?.formula) return undefined;
	try {
		const node = parseFormula(known.formula);
		if (node.type !== 'ref') return undefined;
		const { first, last = first } = node;
		return { firstRow: first.row, lastRow: last.row, firstCol: first.col, lastCol: last.col };
	} catch {
		return undefined;
	}
}

/** Read the filter from the records of a sheet outside its charts. */
export function readSheetFilter(records: readonly XlsRec[], names: readonly XlsName[], tab: number): XlsSheetFilter | undefined {
	const info = records.find(({ op }) => op === FILTER_INFO);
	const range = info && filterRange(names, tab);
	if (!range || info.data.length < 2) return undefined;
	const count = Math.min(viewOf(info.data).getUint16(0, true), range.lastCol - range.firstCol + 1);
	const columns = Array.from({ length: count }, (_, i): XlsSheetFilterColumn => ({ col: range.firstCol + i, filterButton: true }));
	records.forEach(({ op, data }, index) => {
		if (op === AUTO_FILTER && data.length >= 24) {
			const column = columns[viewOf(data).getUint16(0, true)];
			let filter: XlsFilter | undefined;
			try {
				filter = readFilterBody(data.subarray(2));
			} catch (error) {
				if (!(error instanceof RangeError)) throw error;
			}
			if (column && filter) column.filter = filter;
		}
		if (op !== AUTO_FILTER_12) return;
		const found = readExtendedFilter(records, index);
		const column = found && found.list === undefined ? columns[found.column] : undefined;
		if (!column) return;
		if (found!.filter) column.filter = found!.filter;
		if (found!.hidden) column.filterButton = false;
	});
	return { range, columns };
}
