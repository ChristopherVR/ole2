/**
 * The table of cells under a chart that this package creates or fills.
 *
 * @module ppt/chart/chart-data
 */

import { cellName, quoteSheet } from '../../chart-picture/references.js';
import type { XlsCellValue } from '../../legacy-excel-workbook-types.js';
import type { XlsCellInput } from '../../xls-document.js';
import { refuse } from '../edit/text-body.js';

/** Data of a chart as a table: categories down the first column, one column for every series. */
export interface PptChartData {
	/** Labels, or the horizontal values of a scatter or bubble chart. */
	readonly categories?: readonly XlsCellValue[];
	readonly series: readonly {
		readonly name?: string;
		readonly values: readonly (number | null)[];
		/** Bubble charts; the bubbles are of one size without them. */
		readonly sizes?: readonly (number | null)[];
	}[];
}
export interface ChartTable {
	cells: XlsCellInput[];
	rows: number;
	columns: number;
	series: { name?: { formula: string }; values: string; categories?: string; bubbleSizes?: string }[];
}
/** Lay chart data out from the first cell of a sheet; `across` puts every series in a row. */
export function chartTable(data: PptChartData, sheet: string, across = false): ChartTable {
	const { categories, series } = data;
	if (!Array.isArray(series) || !series.length || series.length > 254) refuse('A chart needs 1 to 254 series');
	// Bubble sizes stand next to the values of their series.
	let last = 0;
	const columns = series.map(({ sizes }) => {
		const column = last + 1;
		last = column + (sizes ? 1 : 0);
		return column;
	});
	if (last > 254) refuse('A chart needs 1 to 254 series, or 127 with bubble sizes');
	const points = Math.max(1, ...series.map((item) => item.values.length));
	if (points > 3999 || (across && points > 254)) refuse('A chart takes at most 3999 points');
	if (categories && categories.length > points) refuse('A chart has more categories than values');
	if (series.some(({ sizes, values }) => sizes && sizes.length > values.length)) refuse('A series has more bubble sizes than values');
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
		rows: across ? last + 1 : points + 1,
		columns: across ? points + 1 : last + 1,
		series: series.map(({ name, values, sizes }, i) => {
			const column = columns[i]!;
			put(0, column, name);
			const fill = (to: number, numbers: readonly (number | null)[]): void =>
				numbers.forEach((value, point) => {
					if (value !== null && !Number.isFinite(value)) refuse('Chart values must be finite numbers or null');
					put(point + 1, to, value);
				});
			fill(column, values);
			if (sizes) fill(column + 1, sizes);
			return {
				...(name ? { name: { formula: `${tab}!${at(0, column)}` } } : {}),
				values: line(column),
				...(categories ? { categories: line(0) } : {}),
				...(sizes ? { bubbleSizes: line(column + 1) } : {}),
			};
		}),
	};
}
