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
import { ascent, heightOf, keyWidth, layOut, titleHeight, wrap, type LegendEntry, type LegendLayout, type TextLook } from './layout.js';
import { ChartPainter, isPie, type Drawn } from './painter.js';
import { drawPlotArea } from './plot-area.js';
import { refuse } from './references.js';
import { drawPie, drawRadar } from './round-plots.js';
import { chartSource, type ChartSource } from './source.js';
import { bandFill, bandNames, drawSpace, isSpatial } from './space-plots.js';
import { trendName } from './trend.js';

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

/** Draw a chart as a part of a picture, from the zero point on. */
export function paintChart(target: EmfCanvas, source: ChartSource, width: number, height: number): void {
	const p = new ChartPainter(source, Math.max(20, width), Math.max(20, height), target);
	const { canvas, chart, frame } = p;
	const { chartArea, groups, legend } = chart;
	canvas.rect(frame.x, frame.y, frame.w, frame.h, p.fill(chartArea.fill, 'FFFFFF'), p.stroke(chartArea.line, undefined));
	const heading = chart.title?.text ?? (chart.automaticTitle && chart.series[0]?.name ? p.series[0]?.title : undefined);
	const look = p.look(chart.titleFont, true);
	if (!chart.titleFont) look.size *= 1.2;
	const lines = heading ? heading.split(/\r\n|[\r\n]/).slice(0, 5).flatMap((line) => wrap(line, frame.w * 0.8, look) ?? [p.clip(line, frame.w * 0.8, look)]).slice(0, 8) : [];
	const wide = Math.max(0, ...lines.map((line) => p.textWidth(line, look)));
	const entries = legend ? legendEntries(p).slice(0, 200) : [];
	const side = legend && (legend.position === 'manual' ? legend.side : legend.position);
	const legendLook = p.look(legend?.font);
	if (reversesLegend(p) && side !== 'top' && side !== 'bottom') entries.reverse();
	const layout = layOut(frame, lines.length ? { width: wide + 6, height: titleHeight(look, lines.length), place: chart.titlePlace } : undefined, legend && { entries, look: legendLook, side, place: legend.place });
	const { title } = layout;
	if (title) lines.forEach((line, i) => canvas.text(line, title.x + 3 + wide / 2, title.y + 1.5 + ascent(look) + i * heightOf(look), { ...look, align: 'center' }));
	const box = layout.plot;
	if (box.w > 10 && box.h > 10) {
		const [first] = groups;
		if (first && groups.length === 1 && isSpatial(first)) drawSpace(p, box, first);
		else {
			drawPlotArea(p, box);
			const webs = p.series.filter((series) => ['radar', 'filledRadar'].includes(p.groupOf(series).type));
			if (webs.length) drawRadar(p, box, webs);
			groups.forEach((group, index) => {
				if (isPie(group)) drawPie(p, box, group, p.series.filter((series) => series.group === index));
			});
		}
	}
	if (legend && layout.legend) drawLegend(p, layout.legend, entries, legendLook);
	p.finish();
}

interface Entry extends LegendEntry {
	key: (x: number, middle: number, width: number) => void;
}
/** Beside the plot area, the entries of clustered bars and of stacked columns and areas follow the order in which they lie there. */
function reversesLegend(p: ChartPainter): boolean {
	const [group] = p.chart.groups;
	if (!group || p.chart.groups.length > 1) return false;
	const { type, grouping } = group;
	return type === 'bar' ? grouping === 'standard' : (type === 'column' || type === 'area') && grouping !== 'standard';
}
function legendEntries(p: ChartPainter): Entry[] {
	const { groups } = p.chart;
	const [group] = groups;
	const [first] = p.series;
	if (!group || !first) return [];
	if (group.type === 'surface')
		return bandNames(p)
			.map((text, i): Entry => ({ text, line: false, key: (x, middle, width) => p.canvas.rect(x, middle - width / 2, width, width, bandFill(p, i)) }))
			.reverse();
	const points = groups.length === 1 && (isPie(group) || (p.series.length === 1 && group.varyColors && ['column', 'bar', 'bubble'].includes(group.type)));
	if (points) return first.numbers.slice(0, 200).map((_, i): Entry => ({ text: p.category(first, i), line: false, key: (x, middle, width) => p.key(first, x, middle, width, group.varyColors ? i : -1) }));
	const entry = (series: Drawn): Entry => {
		const line = p.isLine(series);
		// Samples of areas keep their size next to those of lines.
		return { text: series.title, line, key: (x, middle, width) => p.key(series, line ? x : x + (width - Math.min(width, areaKey)) / 2, middle, line ? width : Math.min(width, areaKey)) };
	};
	const areaKey = keyWidth(p.look(p.chart.legend?.font), false);
	const trends = p.series.flatMap((series) =>
		(series.trendlines ?? []).map((line): Entry => ({
			text: trendName(line, series.title),
			line: true,
			key: (x, middle, width) => {
				const stroke = p.stroke(line.line, { rgb: '000000', width: 1.5 });
				if (stroke) p.canvas.polyline([[x, middle], [x + width, middle]], stroke);
			},
		})),
	);
	return [...p.series.map(entry), ...trends];
}
function drawLegend(p: ChartPainter, { box, places, key, row, texts }: LegendLayout, entries: readonly Entry[], look: TextLook): void {
	const { legend } = p.chart;
	p.canvas.rect(box.x, box.y, box.w, box.h, p.fill(legend!.fill, undefined), p.stroke(legend!.line, undefined));
	const pad = 4.6;
	texts.forEach((text, i) => {
		const [x, y] = [box.x + pad + places[i]![0], box.y + places[i]![1] + row / 2];
		entries[i]!.key(x, y, key);
		p.canvas.text(text, x + key + heightOf(look) * 0.21, y - heightOf(look) / 2 + ascent(look), look);
	});
}
