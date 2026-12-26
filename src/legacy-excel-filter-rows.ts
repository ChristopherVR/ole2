/**
 * Cells as filters see them, and the rows that filters hide.
 *
 * @module legacy-excel-filter-rows
 */
import { filterTest, type FilterCell, type FilterContext, type XlsFilter } from './legacy-excel-auto-filter.js';
import { serialToDate, serialToTime } from './legacy-excel-calc-dates.js';
import { iconFinder } from './legacy-excel-condition-icons.js';
import { ruleCalculator } from './legacy-excel-calculate.js';
import { formatValue } from './legacy-excel-calc-format.js';
import { generalText, XlsUncalculated } from './legacy-excel-calc-values.js';
import { viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCell, XlsRange, XlsWorkbook } from './legacy-excel-workbook-types.js';

const HIDDEN = 0x20;
const EMPTY: FilterCell = { value: null, text: '' };

/** The text a cell shows, without the effect of its column width. */
export function shownText(workbook: Pick<XlsWorkbook, 'xfs' | 'date1904'>, cell: Pick<XlsCell, 'value' | 'xf'> | undefined): string {
	const value = cell?.value ?? null;
	if (value === null) return '';
	if (typeof value === 'object') return value.error;
	if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE';
	try {
		return formatValue(value, workbook.xfs[cell!.xf]?.numFmt ?? 'General', workbook.date1904);
	} catch (error) {
		if (!(error instanceof XlsUncalculated)) throw error;
		return typeof value === 'string' ? value : generalText(value);
	}
}

/** Whether a number format shows a day, month or year. */
export const showsDate = (code: string): boolean =>
	/[dy]|m(?!m?:)/i.test(code.replace(/"[^"]*"|\\.|_.|\*.|\[[^\]]*\]/g, '').replace(/general|e[+-]|:m+/gi, ''));

function dateOf(serial: number, date1904: boolean): number[] | undefined {
	const date = serialToDate(serial, date1904);
	if (!date) return undefined;
	const { hours, minutes, seconds } = serialToTime(serial);
	return [date.year, date.month, date.day, hours, minutes, seconds];
}

/** Cells of a column of `range`; only a filter by icon needs their icons. */
export function filterCells(
	workbook: XlsWorkbook,
	tab: number,
	range: XlsRange,
	col: number,
	/** With the filter and the means to calculate the rules that decide about icons. */
	icons?: { filter: XlsFilter; editor: XlsWorkbookEditor; now: Date },
): FilterCell[] {
	const icon = icons?.filter.type === 'icon'
		? iconFinder(workbook.sheets[tab]!, { ...range, firstCol: col, lastCol: col }, ruleCalculator(icons.editor, workbook, tab, icons.now))
		: undefined;
	const out: FilterCell[] = Array.from({ length: range.lastRow - range.firstRow + 1 }, () => EMPTY);
	for (const cell of workbook.sheets[tab]!.cells) {
		if (cell.col !== col || cell.row < range.firstRow || cell.row > range.lastRow) continue;
		const xf = workbook.xfs[cell.xf];
		const fill = xf?.fill.pattern === 'solid' ? xf.fill.fg?.rgb : undefined;
		const date = typeof cell.value === 'number' && xf && showsDate(xf.numFmt) ? dateOf(cell.value, workbook.date1904) : undefined;
		const shown = icon?.(cell.row, cell.col, cell.value);
		const color = xf && (xf.fontColor ?? workbook.fonts[xf.font]?.color);
		out[cell.row - range.firstRow] = {
			value: cell.value,
			text: shownText(workbook, cell),
			...(fill ? { fill } : {}),
			...(color?.rgb && !color.auto ? { font: color.rgb } : {}),
			...(date ? { date } : {}),
			...(shown ? { icon: shown } : {}),
		};
	}
	return out;
}

export function filterContext(editor: XlsWorkbookEditor, workbook: XlsWorkbook, now: Date): FilterContext {
	return { now, date1904: workbook.date1904, paletteIndex: (rgb) => editor.styles.color({ rgb }, 64).index };
}

/** Hide the rows of `range`, which has only data, that a filter of `filters` (by column) excludes, and show the others. */
export function applyFilters(
	editor: XlsWorkbookEditor,
	workbook: XlsWorkbook,
	tab: number,
	range: XlsRange,
	filters: ReadonlyMap<number, XlsFilter>,
	context: FilterContext,
): void {
	if (range.lastRow < range.firstRow) return;
	const tests = [...filters].map(([col, filter]) => {
		const cells = filterCells(workbook, tab, range, col, { filter, editor, now: context.now });
		return { cells, test: filterTest(filter, cells, context) };
	});
	const table = editor.table(tab);
	for (let row = range.firstRow; row <= range.lastRow; row++) {
		const at = row - range.firstRow;
		const hide = tests.some(({ cells, test }) => !test(cells[at]!));
		if (!hide && !table.rows.get(row)?.record) continue;
		const record = table.rowRecord(row);
		const flags = viewOf(record.data).getUint16(12, true);
		if (((flags & HIDDEN) !== 0) === hide) continue;
		record.data = record.data.slice();
		viewOf(record.data).setUint16(12, hide ? flags | HIDDEN : flags & ~HIDDEN, true);
	}
}
