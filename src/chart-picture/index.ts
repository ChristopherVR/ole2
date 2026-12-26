/**
 * Draws charts of Excel and Microsoft Graph as metafiles, for the picture an
 * embedded chart shows until someone opens it. The aim is a faithful picture
 * of the data, not a copy of what Excel would draw to the pixel.
 *
 * For the documents that hold such charts:
 *
 * ```ts
 * const emf = drawWorkbookChart(new XlsDocument(embedded), { width: 360, height: 240 });
 * const emf = drawGraphChart(workbookStreamOfTheObject, { width: 360, height: 240 });
 * ```
 *
 * @module chart-picture
 */

import type { XlsChart } from '../legacy-excel-chart-read.js';
import type { XlsChartNode } from '../xls-charts.js';
import type { XlsDocument, XlsSheetNode } from '../xls-document.js';
import { EmfCanvas } from './emf-canvas.js';
import { graphToWorkbook } from './graph-workbook.js';
import { paintChart } from './paint-chart.js';
import { refuse } from './references.js';
import { chartSource, type ChartSource } from './source.js';

export { paintChart } from './paint-chart.js';
export type { ChartSource } from './source.js';

export interface ChartPictureSize {
	/** Size at which the picture is shown, in points. Text and lines are laid out for it. */
	width: number;
	height: number;
	/**
	 * Size the metafile states, when the object is shown scaled. Give the size
	 * of the picture it had: programs resize an object whose new picture states
	 * another size.
	 */
	natural?: { width: number; height: number } | undefined;
}

/** The chart an embedded workbook shows: that of the active sheet, or the first one. */
export function shownChart(workbook: XlsDocument): { sheet: XlsSheetNode; chart: XlsChartNode } | undefined {
	const { sheets } = workbook;
	for (const sheet of [sheets[workbook.workbook.activeSheet], ...sheets]) {
		const chart = sheet?.charts[0];
		if (sheet && chart) return { sheet, chart };
	}
	return undefined;
}

/**
 * Draw a chart of an Excel workbook as an enhanced metafile (EMF), with the
 * current values of its cells. Without `chart`, the one the workbook shows.
 * Throws `UnsupportedOle2EditError` when the workbook has no chart.
 */
export function drawWorkbookChart(workbook: XlsDocument, { width, height, natural }: ChartPictureSize, chart?: XlsChartNode): Uint8Array {
	const own = chart ?? shownChart(workbook)?.chart ?? refuse('Workbook holds no chart that can be decoded');
	const scale = natural ? natural.width / width : 1;
	return renderChart(chartSource(workbook, own.snapshot as XlsChart), width, natural ? natural.height / scale : height, scale);
}

/** Draw a Microsoft Graph chart, from the `Workbook` stream of its object, as an enhanced metafile (EMF). */
export function drawGraphChart(stream: Uint8Array, size: ChartPictureSize): Uint8Array {
	return drawWorkbookChart(graphToWorkbook(stream), size);
}

/** Draw a chart whose values come from `source`. `scale` enlarges the picture without changing its layout. */
export function renderChart(source: ChartSource, width: number, height: number, scale = 1): Uint8Array {
	const [w, h] = [Math.max(20, width), Math.max(20, height)];
	// Texts keep their size in relation to that of the chart, as programs scale the whole picture.
	const own = source.chart.size;
	const zoom = own ? Math.max(0.01, Math.min(w / own.width, h / own.height)) : Math.max(0.6, Math.min(1.2, w / 360, h / 220));
	const canvas = new EmfCanvas(w / zoom, h / zoom, scale * zoom);
	paintChart(canvas, source, w / zoom, h / zoom);
	return canvas.toBytes();
}
