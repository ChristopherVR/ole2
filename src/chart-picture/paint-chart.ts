/**
 * Draws the parts of a chart: its area, title, plot and legend.
 *
 * @module chart-picture/paint-chart
 */

import type { EmfCanvas } from './emf-canvas.js';
import { earlierLegend, fold, keyAt, titleLines, titleRoom, without } from './earlier-layout.js';
import { ascent, heightOf, KEY_GAP, keyWidth, layOut, PAD, placed, titleHeight, wrap, type Box, type ChartLayout, type LegendEntry, type LegendLayout, type TextLook } from './layout.js';
import { isStyled, plain } from './paint.js';
import { ChartPainter, isPie, type Drawn } from './painter.js';
import { drawPlotArea } from './plot-area.js';
import { drawPie, drawRadar } from './round-plots.js';
import type { ChartSource } from './source.js';
import { bandFill, bandNames, drawSpace, isSpatial } from './space-plots.js';
import { trendName } from './trend.js';

/** Where the plot area is, without and with the labels and titles of its axes. */
export interface ChartBoxes {
	inner: Box;
	outer: Box;
}

/** An axis that was deleted leaves its gridlines only. */
function withoutHiddenAxes(source: ChartSource): ChartSource {
	const all = Object.entries(source.chart.axes);
	if (!all.some(([, axis]) => axis?.hidden)) return source;
	const axes = Object.fromEntries(all.map(([name, axis]) => [name, axis?.hidden ? { ...axis, line: false, labels: 'none' as const, majorTicks: 'none' as const, minorTicks: 'none' as const } : axis]));
	return { ...source, chart: { ...source.chart, axes } };
}

/** Draw a chart as a part of a picture, from the zero point on. */
export function paintChart(target: EmfCanvas, source: ChartSource, width: number, height: number): ChartBoxes {
	const p = new ChartPainter(withoutHiddenAxes(source), Math.max(20, width), Math.max(20, height), target);
	const { canvas, chart, frame } = p;
	const { chartArea, groups, legend } = chart;
	// A shadow of the chart itself falls outside the picture.
	const { shadow: _, glow: __, ...rest } = chartArea.effects ?? {};
	const back = p.fill(chartArea.fill, 'FFFFFF', Object.keys(rest).length ? rest : undefined);
	// What one could see through the chart is not known; it lies on white, like cells.
	if (back !== undefined && isStyled(back)) canvas.rect(frame.x, frame.y, frame.w, frame.h, 'FFFFFF');
	canvas.rect(frame.x, frame.y, frame.w, frame.h, back, p.border({ ...chartArea, effects: undefined }));
	const old = canvas.ground;
	if (back !== undefined) canvas.ground = plain(back);
	const heading = chart.title?.text ?? (chart.automaticTitle && chart.series[0]?.name ? p.series[0]?.title : chart.placeholderTitle ? 'Chart Title' : undefined);
	const look = p.look(chart.titleFont, true);
	if (!chart.titleFont) look.size *= 1.2;
	const lines = !heading ? [] : chart.earlierLayout ? heading.split(/\r\n|[\r\n]/).slice(0, 5).flatMap((line) => fold(line, frame.w * 0.8, look, 8)).slice(0, 8) : heading.split(/\r\n|[\r\n]/).slice(0, 5).flatMap((line) => wrap(line, frame.w * 0.8, look) ?? [p.clip(line, frame.w * 0.8, look)]).slice(0, 8);
	const wide = Math.max(0, ...lines.map((line) => p.textWidth(line, look)));
	const entries = legend ? legendEntries(p).slice(0, 200) : [];
	const side = legend && (legend.position === 'manual' ? legend.side : legend.position);
	const legendLook = p.look(legend?.font);
	if (reversesLegend(p) && side !== 'top' && side !== 'bottom') entries.reverse();
	const heads = lines.length ? { width: wide + 6, height: titleHeight(look, lines.length), place: chart.titlePlace, overlay: chart.titleOverlay } : undefined;
	const sample = legend && { entries, look: legendLook, side, place: legend.place, overlay: legend.overlay };
	const layout = chart.earlierLayout ? layOutEarlier(frame, look, look.counted ? titleLines(heading ?? '', look, frame.w) : lines.length, heads, sample, groups.length > 0 && groups.every(isPie)) : layOut(frame, heads, sample);
	const { title } = layout;
	if (title && chart.titleFormat) p.area(chart.titleFormat, { x: title.x, y: title.y, w: heads!.width, h: heads!.height });
	if (title) lines.forEach((line, i) => canvas.text(line, title.x + 3 + wide / 2, title.y + 1.5 + ascent(look) + i * heightOf(look), { ...look, align: 'center' }));
	// A plot area placed with its labels gets that room instead of what the title and the legend leave.
	const box = p.placed && !chart.plotArea.place?.inner ? p.placed : layout.plot;
	// Graph draws the smallest plot areas too.
	const least = look.graph ? 2 : 10;
	if (box.w > least && box.h > least) {
		const [first] = groups;
		if (first && groups.length === 1 && isSpatial(first)) drawSpace(p, box, first);
		else {
			drawPlotArea(p, box, layout.spare);
			const webs = p.series.filter((series) => ['radar', 'filledRadar'].includes(p.groupOf(series).type));
			if (webs.length) drawRadar(p, box, webs);
			groups.forEach((group, index) => {
				if (isPie(group)) drawPie(p, box, group, p.series.filter((series) => series.group === index));
			});
		}
	}
	if (legendLook.graph && layout.legend && !legend?.place && p.plot !== frame) {
		// Graph centres its legend on the axes.
		const { box: own } = layout.legend;
		if (side === 'top' || side === 'bottom') own.x = Math.max(frame.x, Math.min(p.plot.x + (p.plot.w - own.w) / 2, frame.x + frame.w - own.w));
		else if (side !== 'corner') own.y = Math.max(frame.y + 2, Math.min(p.plot.y + (p.plot.h - own.h) / 2, frame.y + frame.h - 5 - own.h));
	}
	if (legend && layout.legend) drawLegend(p, layout.legend, entries, legendLook);
	p.finish();
	canvas.ground = old;
	return { inner: p.plot, outer: box };
}

/** The same for a chart that Excel lays out with its earlier rules. */
function layOutEarlier(frame: Box, look: TextLook, lines: number, title: Parameters<typeof layOut>[1], legend: Parameters<typeof layOut>[2], round: boolean): ChartLayout {
	const out: ChartLayout = { plot: { ...frame } };
	let top = frame.y;
	if (title) {
		out.title = placed({ x: frame.x + (frame.w - title.width) / 2, y: frame.y + 4.1 + frame.h * 0.02 }, title.place, frame);
		top += title.height + 1.3 + frame.h * 0.02;
		out.plot = without(out.plot, { left: 0, top: titleRoom(look, lines, frame.h), right: 0, bottom: 0 });
	}
	if (look.graph) top = out.plot.y;
	if (legend?.entries.length) {
		const own = earlierLegend(legend.entries, legend.look, legend.side ?? 'right', frame, top);
		Object.assign(own.box, placed(own.box, legend.place, frame));
		out.legend = own;
		// A pie keeps half of the height, and a taller legend covers it.
		const { top: above, bottom: below } = own.takes;
		out.plot = without(out.plot, round && !look.graph ? { ...own.takes, top: Math.min(above, frame.h * 0.51), bottom: Math.min(below, frame.h * 0.51) } : own.takes);
		if (legend.side === 'corner') out.spare = own.takes.top;
	}
	return out;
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
		const line = p.isLine(series) && !(p.chart.earlierLayout && !p.lineOf(series));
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
	// Series of one type stand together, in the order in which their types are drawn.
	return [...[...p.series].sort((a, b) => a.group - b.group).map(entry), ...trends];
}
function drawLegend(p: ChartPainter, { box, places, key, row, texts, lines, pitch = 0, textAt, look: own }: LegendLayout, entries: readonly Entry[], font: TextLook): void {
	const { legend } = p.chart;
	const look = own ?? font;
	p.area(legend!, box);
	texts.forEach((text, i) => {
		const [x, y] = [box.x + places[i]![0], box.y + places[i]![1] + row / 2];
		const from = textAt === undefined ? PAD : keyAt(textAt, key, look);
		entries[i]!.key(x + from, y, key);
		const start = x + (textAt ?? PAD + key + heightOf(look) * KEY_GAP);
		if (!lines) p.canvas.text(text, start, y - heightOf(look) / 2 + ascent(look), look);
		else lines[i]!.forEach((part, n) => p.canvas.text(part, start, y - (pitch * lines[i]!.length) / 2 + n * pitch * 1.04 + look.size * 0.87, look));
	});
}
