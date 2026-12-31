/**
 * What the renderer reads from the workbook behind a chart.
 *
 * @module chart-picture/source
 */

import { formatValue } from '../legacy-excel-calc-format.js';
import type { XlsChart, XlsChartData } from '../legacy-excel-chart-read.js';
import type { XlsCellValue } from '../legacy-excel-workbook-types.js';
import type { XlsDocument } from '../xls-document.js';
import { datasheetOf } from './graph-datasheet.js';
import { parseReference, type SheetRange } from './references.js';

const MAX_POINTS = 32000;

/** A chart with the cells it refers to. */
export interface ChartSource {
	chart: XlsChart;
	/** Whether the chart fills a sheet of its own, which Excel prints with a margin. */
	sheet?: boolean;
	/** Whether Microsoft Graph made the chart, which has a few rules of its own. */
	graph?: boolean;
	/** Resolution of the screen, 96 if it is left out. Charts that Excel 2007 or later never saved are laid out in its pixels. */
	dpi?: number;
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
	const graph = datasheetOf(workbook);
	const lineOf = (data: XlsChartData | undefined): number | undefined => {
		const range = ranges(data)?.[0]?.[1];
		return range && (graph?.inRows ? range.firstRow : range.firstCol);
	};
	const shown = graph && {
		series: (index: number | undefined) => index === undefined || (graph.inRows ? graph.row : graph.col)(index),
		point: (i: number) => (graph.inRows ? graph.col : graph.row)(i + 1),
	};
	return {
		chart: shown ? { ...chart, series: chart.series.filter(({ values }) => shown.series(lineOf(values))) } : chart,
		sheet: !graph && chart.id === 0 && chart.anchor === undefined,
		...(graph ? { graph: true } : {}),
		dpi: workbook.screenDpi,
		palette,
		values: (data) => {
			const out: XlsCellValue[] = [];
			const list = ranges(data);
			if (!list) return data?.cache ?? [];
			for (const [tab, range] of list) {
				if ((range.lastRow - range.firstRow + 1) * (range.lastCol - range.firstCol + 1) > MAX_POINTS) return data?.cache ?? [];
				out.push(...workbook.rangeValues(tab, range));
			}
			return shown ? out.filter((_, i) => shown.point(i)) : out;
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
