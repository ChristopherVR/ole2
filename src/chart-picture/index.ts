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
import { EmfCanvas, type Point } from './emf-canvas.js';
import { graphToWorkbook } from './graph-workbook.js';
import { ChartPainter, isPie, type Box, type Drawn } from './painter.js';
import { drawPlotArea } from './plot-area.js';
import { refuse } from './references.js';
import { drawPie, drawRadar } from './round-plots.js';
import { chartSource, type ChartSource } from './source.js';
import { bandNames, drawSpace, isSpatial } from './space-plots.js';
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
	const canvas = new EmfCanvas(w, h, scale);
	paintChart(canvas, source, w, h);
	return canvas.toBytes();
}

/** Draw a chart as a part of a picture, from the zero point on. */
export function paintChart(target: EmfCanvas, source: ChartSource, width: number, height: number): void {
	const p = new ChartPainter(source, Math.max(20, width), Math.max(20, height), target);
	const { canvas, chart, size } = p;
	const { chartArea, title, groups } = chart;
	canvas.rect(0, 0, p.width, p.height, p.fill(chartArea.fill, 'FFFFFF'), p.stroke(chartArea.line, undefined));
	const gap = size * 0.7;
	const box: Box = { x: gap, y: gap, w: p.width - gap * 2, h: p.height - gap * 2 };
	if (title?.text) {
		const look = p.look(chart.titleFont, 1.4, true);
		for (const line of title.text.split(/\r\n|[\r\n]/).slice(0, 5)) {
			canvas.text(p.clip(line, box.w, look), p.width / 2, box.y + look.size * 0.85, { ...look, align: 'center' });
			box.y += look.size * 1.25;
			box.h -= look.size * 1.25;
		}
	}
	drawLegend(p, box);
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
	p.finish();
}

interface Entry {
	text: string;
	key: (x: number, middle: number, width: number) => void;
}
function legendEntries(p: ChartPainter): Entry[] {
	const { groups } = p.chart;
	const [group] = groups;
	const [first] = p.series;
	if (!group || !first) return [];
	const swatch = (rgb: string) => (x: number, middle: number, width: number): void => p.canvas.rect(x + width * 0.3, middle - width * 0.2, width * 0.4, width * 0.4, rgb, { rgb: '000000', width: 0.5 });
	if (group.type === 'surface') return bandNames(p).map((text, i) => ({ text, key: swatch(p.auto(i, false)) })).reverse();
	const points = groups.length === 1 && (isPie(group) || (p.series.length === 1 && group.varyColors && ['column', 'bar', 'bubble'].includes(group.type)));
	if (points) return first.numbers.slice(0, 60).map((_, i) => ({ text: p.category(first, i), key: (x, middle, width) => p.key(first, x, middle, width, group.varyColors ? i : -1) }));
	const entry = (series: Drawn): Entry => ({ text: series.title, key: (x, middle, width) => p.key(series, x, middle, width) });
	const trends = p.series.flatMap((series) =>
		(series.trendlines ?? []).map((line): Entry => ({
			text: trendName(line, series.title),
			key: (x, middle, width) => {
				const stroke = p.stroke(line.line, { rgb: '000000', width: 1.5 });
				if (stroke) p.canvas.polyline([[x, middle], [x + width, middle]], stroke);
			},
		})),
	);
	return [...p.series.map(entry), ...trends];
}
/** Draws the legend and takes its space from `box`. */
function drawLegend(p: ChartPainter, box: Box): void {
	const { legend } = p.chart;
	if (!legend) return;
	const look = p.look(legend.font);
	const { size } = look;
	const key = size * 1.6;
	const row = size * 1.4;
	const { position } = legend;
	const horizontal = position === 'bottom' || position === 'top';
	const room = horizontal ? box.w : box.w * 0.4;
	const shown = legendEntries(p).slice(0, 60).map((entry) => ({ ...entry, text: p.clip(entry.text, room - key - size, look) }));
	if (!shown.length) return;
	const widths = shown.map((entry) => key + size * 1.2 + p.textWidth(entry.text, look));
	const place: Point[] = [];
	let [w, h] = [0, 0];
	if (horizontal) {
		let [x, y] = [0, 0];
		for (const width of widths) {
			if (x && x + width > room) {
				x = 0;
				y += row;
			}
			place.push([x, y]);
			x += width;
			w = Math.max(w, x);
		}
		h = Math.min(y + row, box.h / 2);
	} else {
		w = Math.max(...widths);
		h = Math.min(shown.length * row, box.h);
		shown.forEach((_, i) => place.push([0, i * row]));
	}
	const left = horizontal ? box.x + (box.w - w) / 2 : position === 'left' ? box.x : box.x + box.w - w;
	const top = position === 'bottom' ? box.y + box.h - h : position === 'top' || position === 'corner' ? box.y : box.y + (box.h - h) / 2;
	shown.forEach((entry, i) => {
		const [x, y] = [left + place[i]![0], top + place[i]![1]];
		if (place[i]![1] + row > h + 0.1) return;
		const middle = y + row / 2;
		entry.key(x, middle, key);
		p.canvas.text(entry.text, x + key + size * 0.4, middle + size * 0.35, look);
	});
	if (horizontal) {
		box.h -= h + size * 0.5;
		if (position === 'top') box.y += h + size * 0.5;
	} else {
		box.w -= w + size * 0.6;
		if (position === 'left') box.x += w + size * 0.6;
	}
}
