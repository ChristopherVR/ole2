/**
 * Pivot charts follow the results of their table.
 *
 * @module legacy-excel-pivot-charts
 */
import { ChartPartsEditor } from './legacy-excel-chart-parts-edit.js';
import { chartRecords, parseChart } from './legacy-excel-chart-records.js';
import { eachPivotChart, unlinkPivotCharts } from './legacy-excel-pivot-names.js';
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { refuse } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCellValue } from './legacy-excel-workbook-types.js';

export interface PivotChartData {
	categories: string[];
	series: { name: string; values: XlsCellValue[] }[];
}

/** Give the pivot charts of a table its new results. */
export function updatePivotCharts(editor: XlsWorkbookEditor, tab: number, table: string, data: () => PivotChartData): void {
	const sheet = boundSheetName(editor.bounds()[tab]!);
	let current: PivotChartData | undefined;
	eachPivotChart(editor, sheet, table, (records) => {
		current ??= data();
		const chart = new ChartPartsEditor(editor, parseChart(records), () => refuse('pivot-chart'));
		chart.follow(current.categories, current.series);
		return chartRecords(chart.finish());
	});
}

/** Turn the pivot charts of a table that goes away into plain charts with what they show. */
export function detachPivotCharts(
	editor: XlsWorkbookEditor,
	tab: number,
	table: string,
	{ totals, field }: { totals: number; field?: string | undefined },
): void {
	const sheet = boundSheetName(editor.bounds()[tab]!);
	eachPivotChart(editor, sheet, table, (records) => {
		const chart = new ChartPartsEditor(editor, parseChart(records), () => refuse('pivot-chart'));
		chart.leaveTable(totals, field);
		return chartRecords(chart.finish());
	});
	unlinkPivotCharts(editor, sheet, table);
}
