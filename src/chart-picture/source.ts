/**
 * What the renderer reads from the workbook behind a chart.
 *
 * @module chart-picture/source
 */

import { formatValue } from '../legacy-excel-calc-format.js';
import type { XlsChart, XlsChartData } from '../legacy-excel-chart-read.js';
import type { XlsCellValue } from '../legacy-excel-workbook-types.js';
import type { XlsDocument } from '../xls-document.js';
import { parseReference, type SheetRange } from './references.js';

const MAX_POINTS = 32000;

/** A chart with the cells it refers to. */
export interface ChartSource {
	chart: XlsChart;
	/** Whether the chart fills a sheet of its own, which Excel prints with a margin. */
	sheet?: boolean;
	/** 64 colours, `RRGGBB`. */
	palette: readonly string[];
	/** Current values of a reference, or the ones stored with the chart. */
	values: (data: XlsChartData | undefined) => readonly XlsCellValue[];
	format: (value: number | string, format: string | undefined) => string;
	/** Number format of the first cell of a reference. */
	formatOf: (data: XlsChartData | undefined) => string | undefined;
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
		sheet: chart.id === 0 && chart.anchor === undefined,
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
