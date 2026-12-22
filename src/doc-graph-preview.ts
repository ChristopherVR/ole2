/**
 * Draws the picture that stands in the text for a Microsoft Graph chart.
 *
 * @module doc-graph-preview
 */
import { GR, openGraph, readData } from './doc-graph.js';
import { formatValue } from './legacy-excel-calc-format.js';
import { readChart } from './legacy-excel-chart-read.js';
import type { XlsChart, XlsChartData } from './legacy-excel-chart-read.js';
import { chartRecords, field } from './legacy-excel-chart-records.js';
import { DEFAULT_XLS_PALETTE, parseFont, parseFormat, parsePalette, XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';
import { canRender, renderChart } from './ppt/chart/chart-render.js';

const FONT = 0x0031, FORMAT = 0x041e, PALETTE = 0x0092;

/** An enhanced metafile of the chart, or undefined for a chart that cannot be drawn. */
export function graphPreview(bytes: Uint8Array, widthTwips: number, heightTwips: number): Uint8Array | undefined {
	try {
		const graph = openGraph(bytes);
		const { categories, series } = readData(graph);
		const formats = new Map(graph.globals.filter((r) => r.op === FORMAT).map((r) => parseFormat(r.data)).map((f) => [f.id, f.code]));
		const colors = graph.globals.find((r) => r.op === PALETTE);
		const palette = colors ? parsePalette(colors.data) : DEFAULT_XLS_PALETTE;
		// The values are in the data sheet; Graph has no cells to refer to.
		const none = () => undefined;
		const read = readChart(chartRecords(graph.root), {
			formulas: { sheetPrefix: none, name: none, externName: none }, numberFormats: formats, palette,
			fonts: graph.globals.filter((r) => r.op === FONT).map((r) => parseFont(r.data, palette)),
			budget: { points: 0, work: 0 },
		});
		if (!read || read.series.length > series.length) return undefined;
		const chart: XlsChart = {
			...read, id: 0, hidden: false, grouped: false,
			series: read.series.map((item, i) => ({
				...item, name: { text: series[i]!.name },
				values: { cache: series[i]!.values.map((v) => v ?? null) }, categories: { cache: [...categories] },
			})),
		};
		if (!canRender(chart)) return undefined;
		// All numbers take the format of the first one, as the axis of Graph does.
		const first = graph.sheet.children?.find((n) => n.rec.op === GR.number);
		const numeric = new Set(chart.series.map((s) => s.values));
		const own = first && (formats.get(field(first, 5)) ?? XLS_BUILTIN_FORMATS[field(first, 5)]);
		return renderChart({
			chart, palette,
			values: (data: XlsChartData | undefined) => data?.cache ?? [],
			formatOf: (data: XlsChartData | undefined) => (data && numeric.has(data) ? own : undefined),
			format: (value, format) => {
				try {
					return formatValue(value, format ?? 'General', false);
				} catch {
					return String(value);
				}
			},
		}, widthTwips / 20, heightTwips / 20);
	} catch {
		return undefined;
	}
}
