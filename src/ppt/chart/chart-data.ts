/**
 * The cells a chart refers to.
 *
 * @module ppt/chart/chart-data
 */

import { formatValue } from '../../legacy-excel-calc-format.js';
import type { XlsChart, XlsChartData } from '../../legacy-excel-chart-read.js';
import type { XlsCellValue } from '../../legacy-excel-workbook-types.js';
import type { XlsCellInput, XlsDocument } from '../../xls-document.js';
import { refuse } from '../edit/text-body.js';
import type { ChartSource } from './chart-render.js';

export interface SheetRange {
	sheet: string;
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}
const MAX_POINTS = 32000;

export function columnName(col: number): string {
	return (col > 25 ? String.fromCharCode(64 + Math.floor(col / 26)) : '') + String.fromCharCode(65 + (col % 26));
}
export const cellName = (row: number, col: number): string => `$${columnName(col)}$${row + 1}`;
export const quoteSheet = (name: string): string => (/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replaceAll("'", "''")}'`);

/** Ranges of a chart reference; undefined for names and other formulas. */
export function parseReference(formula: string): SheetRange[] | undefined {
	const text = formula.replace(/^=/, '').replace(/^\((.*)\)$/s, '$1');
	const part = /(?:'((?:[^']|'')+)'|([^'!,()]+))!\$?([A-Z]{1,3})\$?(\d{1,7})(?::\$?([A-Z]{1,3})\$?(\d{1,7}))?(?:,|$)/gy;
	const out: SheetRange[] = [];
	const column = (letters: string): number => [...letters].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0) - 1;
	while (part.lastIndex < text.length) {
		const match = part.exec(text);
		if (!match || out.length > 255) return undefined;
		const [, quoted, plain, col, row, endCol, endRow] = match;
		const [a, b] = [column(col!), column(endCol ?? col!)];
		const [c, d] = [Number(row) - 1, Number(endRow ?? row) - 1];
		out.push({ sheet: quoted?.replaceAll("''", "'") ?? plain!, firstRow: Math.min(c, d), lastRow: Math.max(c, d), firstCol: Math.min(a, b), lastCol: Math.max(a, b) });
	}
	return out.length ? out : undefined;
}

/** What the renderer needs to know about a chart in a workbook. */
export function chartSource(workbook: XlsDocument, chart: XlsChart): ChartSource {
	const { palette, date1904, sheets, xfs } = workbook.workbook;
	const tabs = new Map(sheets.map((sheet, i) => [sheet.name.toLowerCase(), i]));
	const ranges = (data: XlsChartData | undefined): [number, SheetRange][] | undefined => {
		const found = data?.formula === undefined ? undefined : parseReference(data.formula);
		const list = found?.map((range): [number | undefined, SheetRange] => [tabs.get(range.sheet.toLowerCase()), range]);
		return list?.every((item): item is [number, SheetRange] => item[0] !== undefined) ? list : undefined;
	};
	return {
		chart,
		palette,
		values: (data) => {
			const out: XlsCellValue[] = [];
			const list = ranges(data);
			if (!list) return data?.cache ?? [];
			for (const [tab, range] of list) {
				if ((range.lastRow - range.firstRow + 1) * (range.lastCol - range.firstCol + 1) > MAX_POINTS) return data?.cache ?? [];
				out.push(...workbook.rangeValues(tab, range));
			}
			return out;
		},
		format: (value, format) => {
			try {
				return formatValue(value, format ?? 'General', date1904);
			} catch {
				return String(value);
			}
		},
		formatOf: (data) => {
			const first = ranges(data)?.[0];
			if (!first) return undefined;
			const [tab, { firstRow, firstCol }] = first;
			const cell = sheets[tab]!.cells.find((item) => item.row === firstRow && item.col === firstCol);
			return cell && xfs[cell.xf]?.numFmt;
		},
	};
}

/** Data of a chart as a table: categories down the first column, one column for every series. */
export interface PptChartData {
	/** Labels, or the horizontal values of a scatter chart. */
	readonly categories?: readonly XlsCellValue[];
	readonly series: readonly { readonly name?: string; readonly values: readonly (number | null)[] }[];
}
export interface ChartTable {
	cells: XlsCellInput[];
	rows: number;
	columns: number;
	series: { name?: { formula: string }; values: string; categories?: string }[];
}
/** Lay chart data out from the first cell of a sheet; `across` puts every series in a row. */
export function chartTable(data: PptChartData, sheet: string, across = false): ChartTable {
	const { categories, series } = data;
	if (!Array.isArray(series) || !series.length || series.length > 254) refuse('A chart needs 1 to 254 series');
	const points = Math.max(1, ...series.map((item) => item.values.length));
	if (points > 3999 || (across && points > 254)) refuse('A chart takes at most 3999 points');
	if (categories && categories.length > points) refuse('A chart has more categories than values');
	const place = (point: number, column: number): { row: number; col: number } => (across ? { row: column, col: point } : { row: point, col: column });
	const cells: XlsCellInput[] = [];
	const put = (point: number, column: number, value: XlsCellValue | undefined): void => {
		if (value !== null && value !== undefined) cells.push({ ...place(point, column), value });
	};
	categories?.forEach((value, i) => put(i + 1, 0, value));
	const tab = quoteSheet(sheet);
	const at = (point: number, column: number): string => {
		const { row, col } = place(point, column);
		return cellName(row, col);
	};
	const line = (column: number): string => `${tab}!${at(1, column)}:${at(points, column)}`;
	return {
		cells,
		rows: across ? series.length + 1 : points + 1,
		columns: across ? points + 1 : series.length + 1,
		series: series.map(({ name, values }, i) => {
			put(0, i + 1, name);
			values.forEach((value: number | null, point: number) => {
				if (value !== null && !Number.isFinite(value)) refuse('Chart values must be finite numbers or null');
				put(point + 1, i + 1, value);
			});
			return { ...(name ? { name: { formula: `${tab}!${at(0, i + 1)}` } } : {}), values: line(i + 1), ...(categories ? { categories: line(0) } : {}) };
		}),
	};
}
