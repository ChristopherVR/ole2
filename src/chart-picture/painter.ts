/**
 * Colours, lines, markers and texts shared by all chart types.
 *
 * @module chart-picture/painter
 */

import type {
	XlsChart,
	XlsChartAreaFormat,
	XlsChartAxis,
	XlsChartFill,
	XlsChartFont,
	XlsChartGroup,
	XlsChartLabels,
	XlsChartLine,
	XlsChartMarker,
	XlsChartPoint,
	XlsChartSeries,
} from '../legacy-excel-chart-read.js';
import type { XlsChartEffects } from '../legacy-excel-chart-effects.js';
import type { XlsCellValue } from '../legacy-excel-workbook-types.js';
import { averageColor, bitmapFile } from './bitmap.js';
import { readMetafile } from './metafile.js';
import type { EmfCanvas, Fill, Point, Stroke } from './emf-canvas.js';
import { isGradient, styled, type PlainFill } from './paint.js';
import { ascent, clip, heightOf, keyWidth, widthOf, type Box, type TextLook } from './layout.js';
import type { ChartSource } from './source.js';

export { shaded } from './paint.js';
export type { Box, TextLook } from './layout.js';

export const MAX_POINTS = 4000;
const LINE_WIDTH = { hairline: 0.25, thin: 0.75, medium: 2, thick: 3 } as const;
const DASHES: Partial<Record<XlsChartLine['style'], readonly number[]>> = {
	dash: [6, 3],
	dot: [1.5, 2],
	dashDot: [6, 2.5, 1.5, 2.5],
	dashDotDot: [6, 2.5, 1.5, 2.5, 1.5, 2.5],
};
/** Dashes and gaps of DrawingML in widths of the line. */
const PRESET_DASHES: Readonly<Record<string, readonly number[]>> = {
	dot: [1, 3],
	dash: [4, 3],
	lgDash: [8, 3],
	dashDot: [4, 3, 1, 3],
	lgDashDot: [8, 3, 1, 3],
	lgDashDotDot: [8, 3, 1, 3, 1, 3],
	sysDash: [3, 1],
	sysDot: [1, 1],
	sysDashDot: [3, 1, 1, 1],
	sysDashDotDot: [3, 1, 1, 1, 1, 1],
};
/** Automatic axes, gridlines and frames. */
export const HAIRLINE: Stroke = { rgb: '000000', width: 0.25 };
/** Automatic border of a series. */
const BORDER: Stroke = { rgb: '000000', width: 1 };
export const THIN: Stroke = { rgb: '000000', width: 0.5 };
export type Drawn = XlsChartSeries & {
	index: number;
	numbers: (number | undefined)[];
	categoryNames: readonly XlsCellValue[];
	title: string;
	formats: ReadonlyMap<number, XlsChartPoint>;
};
/** Where a text lies in relation to its point. */
export type Side = 'center' | 'above' | 'below' | 'left' | 'right';
/** What a label can show besides the value of its point. */
export interface LabelFacts {
	/** Share of the whole, from 0 to 1. */
	share?: number;
	/** Horizontal value of a scatter or bubble chart. */
	across?: number | undefined;
	bubble?: number | undefined;
	name?: string;
}

export const numberOf = (value: XlsCellValue | undefined): number | undefined =>
	typeof value === 'number' && Number.isFinite(value) ? value : typeof value === 'boolean' ? Number(value) : undefined;
const textOf = (value: XlsCellValue | undefined): string =>
	value === null || value === undefined ? '' : typeof value === 'object' ? value.error : String(value);
export const isPie = ({ type }: Pick<XlsChartGroup, 'type'>): boolean =>
	type === 'pie' || type === 'doughnut' || type === 'pieOfPie' || type === 'barOfPie';
export class ChartPainter {
	readonly chart: XlsChart;
	readonly series: Drawn[];
	/** Text size of the axes in points. */
	readonly size: number;
	/** The chart area. A chart sheet leaves a small margin around it. */
	readonly frame: Box;
	/** The plot area without the labels of its axes, once it is known. */
	plot: Box;
	readonly #images = new Map<XlsChartFill, PlainFill>();
	readonly #late: (() => void)[] = [];

	constructor(
		readonly source: ChartSource,
		readonly width: number,
		readonly height: number,
		readonly canvas: EmfCanvas,
	) {
		const { chart } = source;
		canvas.needsLight = true;
		this.chart = chart;
		this.size = this.look((chart.axes.value ?? chart.axes.category)?.labelFont).size;
		const margin = source.sheet ? 4 : 0;
		this.frame = { x: margin, y: margin, w: width - margin * 2, h: height - margin * 2 };
		this.plot = this.frame;
		this.series = chart.series.map((series, index) => ({
			...series,
			index,
			numbers: source.values(series.values).slice(0, MAX_POINTS).map(numberOf),
			categoryNames: source.values(series.categories).slice(0, MAX_POINTS),
			title: series.name?.text ?? `Series${index + 1}`,
			formats: new Map(series.points?.map((point) => [point.index, point])),
		}));
		this.series.sort((a, b) => a.order - b.order);
	}
	/** Where the file puts the plot area. `inner` of the place tells whether the labels of its axes stand outside. */
	get placed(): Box | undefined {
		const { frame } = this;
		const place = this.chart.plotArea.place;
		return place?.width && place.height ? { x: frame.x + place.x * frame.w, y: frame.y + place.y * frame.h, w: place.width * frame.w, h: place.height * frame.h } : undefined;
	}
	groupOf(series: Drawn): XlsChartGroup {
		return this.chart.groups[series.group]!;
	}

	/** Something to draw on top of all data, such as a label. */
	later(draw: () => void): void {
		if (!this.canvas.behind) this.#late.push(draw);
	}
	/** Draw the data; shadows and glow of all series lie behind every one of them. */
	data(draw: () => void, limits?: Box): void {
		const some = this.series.some(({ effects, markerEffects, points }) => effects || markerEffects || points?.some((point) => point.effects || point.markerEffects));
		if (some) this.canvas.layered(draw, limits);
		else draw();
	}
	finish(): void {
		for (const draw of this.#late) draw();
	}

	// --- formatting -------------------------------------------------------------

	auto(index: number, line: boolean): string {
		const { palette } = this.source;
		const slot = index % 56;
		// Automatic fills use entries 24-31, lines 32-39, and then the rest of the palette; Graph's fills go on with the colours of lines.
		const at = slot < 8 ? (line ? 32 : 24) + slot : 8 + ((slot + (line ? 32 : this.source.graph ? 16 : 24)) % 56);
		return palette[at] ?? '808080';
	}
	fill(fill: XlsChartFill | undefined, fallback: string | undefined, effects?: XlsChartEffects): Fill | undefined {
		const base = this.#plainFill(fill, fallback);
		if (base === undefined) return undefined;
		const clear = isGradient(base) && base.stops.some(({ transparency }) => transparency);
		return clear ? { base, opacity: 1, ...(effects ? { effects } : {}) } : styled(base, 1 - (fill?.transparency ?? 0), effects);
	}
	#plainFill(fill: XlsChartFill | undefined, fallback: string | undefined): PlainFill | undefined {
		if (!fill) return fallback;
		if (fill.type === 'none') return undefined;
		const { gradient, pattern, picture, backRgb = 'FFFFFF' } = fill;
		const rgb = fill.rgb ?? fallback ?? 'C0C0C0';
		if (gradient) return gradient;
		if (pattern) return { rows: pattern, rgb, back: backRgb };
		if (!picture) return rgb;
		let found = this.#images.get(fill);
		if (!found) {
			const image = bitmapFile(picture.data);
			const drawing = image ? undefined : readMetafile(picture.data);
			found = image ? { image, tile: picture.tile, rgb: averageColor(image) } : drawing ? { drawing, tile: picture.tile, rgb: drawing.rgb } : rgb;
			this.#images.set(fill, found);
		}
		return found;
	}
	stroke(line: XlsChartLine | undefined, fallback: Stroke | undefined, effects?: XlsChartEffects): Stroke | undefined {
		if (!line) return fallback && effects ? { ...fallback, effects } : fallback;
		if (line.style === 'none') return undefined;
		const gray = { darkGray: '404040', mediumGray: '808080', lightGray: 'C0C0C0' }[line.style as string];
		const width = line.width ?? LINE_WIDTH[line.weight];
		const preset = line.dash !== undefined && Object.hasOwn(PRESET_DASHES, line.dash) ? PRESET_DASHES[line.dash] : undefined;
		const dash = preset?.map((length) => length * width) ?? DASHES[line.style];
		return { rgb: line.rgb ?? gray ?? fallback?.rgb ?? '000000', width, ...(dash ? { dash } : {}), ...(line.transparency ? { opacity: 1 - line.transparency } : {}), ...(effects ? { effects } : {}) };
	}
	/** The frame of an element: its fill, border and effects. */
	area(format: XlsChartAreaFormat, { x, y, w, h }: Box, fallback?: string): void {
		const fill = this.fill(format.fill, fallback, format.effects);
		const draw = (): void => this.canvas.rect(x, y, w, h, fill, this.border(fill === undefined ? format : { ...format, effects: undefined }));
		if (format.effects) this.canvas.layered(draw);
		else draw();
	}
	/** Border of the chart, its plot area or its legend. */
	border({ line, automaticLine, effects }: Omit<XlsChartAreaFormat, 'effects'> & { effects?: XlsChartEffects | undefined }): Stroke | undefined {
		return this.stroke(line, automaticLine && HAIRLINE, effects);
	}
	isLine(series: Drawn): boolean {
		const { type, view3d } = this.groupOf(series);
		return (type === 'line' && !view3d) || type === 'scatter' || type === 'radar';
	}
	lineOf(series: Drawn): Stroke | undefined {
		return this.stroke(series.line, { rgb: this.auto(series.index, true), width: this.chart.earlierLayout ? 1 : 1.5 }, series.effects);
	}
	/** Effects of a point; 3-D charts have no glow and no soft edges, and their shadow falls on the floor. */
	effectsOf(series: Drawn, point: number): XlsChartEffects | undefined {
		return series.formats.get(point)?.effects ?? series.effects;
	}
	#flatEffects(series: Drawn, point: number): XlsChartEffects | undefined {
		return this.groupOf(series).view3d ? undefined : this.effectsOf(series, point);
	}
	/** Fill of a point; `vary` gives every point an automatic colour of its own. */
	pointFill(series: Drawn, point: number, vary: boolean): Fill | undefined {
		const own = series.formats.get(point);
		return this.fill(own?.fill ?? series.fill, this.auto(vary ? point : series.index, false), this.#flatEffects(series, point));
	}
	edge(series: Drawn, point = -1): Stroke | undefined {
		const own = series.formats.get(point);
		const hollow = (own?.fill ?? series.fill)?.type === 'none';
		return this.stroke(own?.line ?? series.line, BORDER, hollow ? this.#flatEffects(series, point) : undefined);
	}
	marker(series: Drawn, marker: XlsChartMarker | undefined, x: number, y: number, effects: XlsChartEffects | undefined = series.markerEffects): void {
		const automatic: XlsChartMarker = {
			type: (['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'shortBar', 'longBar'] as const)[series.index % 9]!,
			size: 5,
			rgb: this.auto(series.index, true),
			borderRgb: this.auto(series.index, true),
		};
		const { type, size, rgb, borderRgb } = marker ?? automatic;
		if (type === 'none') return;
		const r = size / 2;
		const rim = borderRgb ?? rgb ?? '000000';
		const open = rgb === undefined || ['x', 'star', 'plus', 'shortBar', 'longBar'].includes(type);
		const stroke: Stroke = { rgb: rim, width: 0.75, ...(effects && open ? { effects } : {}) };
		const inside = rgb === undefined ? undefined : styled(rgb, 1, effects);
		const { canvas } = this;
		const lines = (...parts: readonly (readonly [number, number, number, number])[]): void => {
			for (const [a, b, c, d] of parts)
				canvas.polyline(
					[
						[x + a * r, y + b * r],
						[x + c * r, y + d * r],
					],
					stroke,
				);
		};
		const shape = (...points: readonly Point[]): void => canvas.polygon(points.map(([a, b]): Point => [x + a * r, y + b * r]), inside, stroke);
		if (type === 'square') shape([-1, -1], [1, -1], [1, 1], [-1, 1]);
		else if (type === 'diamond') shape([0, -1], [1, 0], [0, 1], [-1, 0]);
		else if (type === 'triangle') shape([0, -1], [1, 1], [-1, 1]);
		else if (type === 'circle') canvas.ellipse(x, y, r, r, inside, stroke);
		else if (type === 'shortBar') lines([0, 0, 1, 0]);
		else if (type === 'longBar') lines([-1, 0, 1, 0]);
		else {
			if (type !== 'plus') lines([-1, -1, 1, 1], [-1, 1, 1, -1]);
			if (type !== 'x') lines([0, -1, 0, 1]);
			if (type === 'plus') lines([-1, 0, 1, 0]);
		}
	}
	/** Sample of a series, as in the legend, `width` wide; that of an area is as high. */
	key(series: Drawn, x: number, middle: number, width: number, point = -1): void {
		this.canvas.unshaded(() => this.#key(series, x, middle, width, point));
	}
	#key(series: Drawn, x: number, middle: number, width: number, point: number): void {
		if (this.isLine(series)) {
			const stroke = this.lineOf(series);
			if (stroke)
				this.canvas.polyline(
					[
						[x, middle],
						[x + width, middle],
					],
					stroke,
				);
			const { marker } = series;
			const most = heightOf(this.look(this.chart.legend?.font)) * 0.6;
			this.marker(series, marker && marker.size > most ? { ...marker, size: most } : marker, x + width / 2, middle);
			return;
		}
		const at = Math.max(0, point);
		const own = series.formats.get(at);
		// Samples of 3-D charts show what lights and bevels do to flat shapes.
		const fill = this.fill(own?.fill ?? series.fill, this.auto(point >= 0 ? at : series.index, false), this.effectsOf(series, at));
		if (this.groupOf(series).type === 'bubble') this.canvas.ellipse(x + width / 2, middle, width / 2, width / 2, fill, this.edge(series));
		else this.canvas.rect(x, middle - width / 2, width, width, fill, this.edge(series));
	}

	// --- text -------------------------------------------------------------------

	/** Whether the layout follows the rules measured on a screen of 96 dpi; those of other resolutions were measured at 192. */
	get counted(): boolean {
		return this.chart.earlierLayout === true && !this.source.graph && (this.source.dpi ?? 96) === 96;
	}
	/** How a text looks: its own font, or else that of the chart. */
	look(font: XlsChartFont | undefined, bold = false): TextLook {
		const own = font ?? this.chart.font;
		const graph = this.source.graph && this.chart.earlierLayout ? { graph: true as const } : this.counted ? { counted: true as const } : {};
		if (!own) return { size: 10, bold, ...graph };
		const { name, size, italic, rgb, effects } = own;
		return { size: Math.max(1, Math.min(200, size || 10)), bold: font ? font.bold : bold || own.bold, ...(italic ? { italic } : {}), ...(name ? { face: name } : {}), ...(rgb ? { rgb } : {}), ...(effects ? { effects } : {}), ...graph };
	}
	textWidth(text: string, look: TextLook): number {
		return widthOf(text, look);
	}
	clip(text: string, room: number, look: TextLook): string {
		return clip(text, room, look);
	}
	category(series: Drawn, index: number, axis: XlsChartAxis | undefined = this.chart.axes.category): string {
		const value = series.categoryNames[index];
		if (typeof value === 'number') return this.source.format(value, axis?.numFmt ?? this.source.formatOf(series.categories));
		return series.categoryNames.length ? textOf(value) : String(index + 1);
	}
	/** A number of a value axis. */
	number(value: number, axis: XlsChartAxis | undefined, percent: boolean, series: Drawn | undefined = this.series[0]): string {
		if (axis?.numFmt) return this.source.format(value, axis.numFmt);
		if (percent) return `${Math.round(value * 100)}%`;
		return this.source.format(value, this.source.formatOf(series?.values));
	}

	labelsOf(series: Drawn, point: number): XlsChartLabels | undefined {
		const labels = series.formats.get(point)?.labels ?? series.labels;
		return labels?.hidden ? undefined : labels;
	}
	labelLines(series: Drawn, point: number, labels: XlsChartLabels, facts: LabelFacts = {}): string[] {
		if (labels.text) return labels.text.text.split(/\r\n|[\r\n]/).slice(0, 10);
		const { format, formatOf } = this.source;
		const own = labels.numFmt;
		const parts: string[] = [];
		if (labels.seriesName) parts.push(series.title);
		if (labels.category) {
			const { across } = facts;
			parts.push(facts.name ?? (across === undefined ? this.category(series, point) : format(across, formatOf(series.categories))));
		}
		const value = series.numbers[point];
		if (labels.value && value !== undefined) parts.push(format(value, own ?? formatOf(series.values)));
		if (labels.percentage && facts.share !== undefined) parts.push(format(facts.share, labels.value ? '0%' : (own ?? '0%')));
		if (labels.bubbleSize && facts.bubble !== undefined) parts.push(format(facts.bubble, own ?? formatOf(series.bubbleSizes)));
		const separator = labels.separator ?? (isPie(this.groupOf(series)) ? '\n' : ', ');
		return parts.join(separator).split(/\r\n|[\r\n]/);
	}
	/** Draw the label of a point next to `at`, above everything else. */
	label(series: Drawn, point: number, at: Point, side: Side, facts?: LabelFacts): void {
		const labels = this.labelsOf(series, point);
		if (!labels) return;
		const lines = this.labelLines(series, point, labels, facts).map((line) => line.slice(0, 200));
		if (!lines.some(Boolean)) return;
		const { place } = labels;
		const moved: Point = place?.of === 'plotArea' ? [place.x * this.plot.w, place.y * this.plot.h] : place && !place.of ? [place.x * this.frame.w, place.y * this.frame.h] : [0, 0];
		this.note(lines, at, side, this.look(labels.font), labels.legendKey ? { series, point } : undefined, moved);
	}
	/** Lines of text on one side of a point, above everything else and inside the picture. */
	note(lines: readonly string[], [x, y]: Point, side: Side, look: TextLook, key?: { series: Drawn; point: number }, moved: Point = [0, 0]): void {
		const height = heightOf(look);
		const sample = key ? keyWidth(look, this.isLine(key.series)) : 0;
		const mark = key ? sample + height * 0.2 : 0;
		const w = Math.max(...lines.map((line) => this.textWidth(line, look))) + mark;
		const h = lines.length * height;
		const gap = height * 0.39;
		const keep = (value: number, half: number, room: number): number => (half * 2 > room ? room / 2 : Math.max(half, Math.min(room - half, value)));
		const cx = keep((side === 'left' ? x - gap - w / 2 : side === 'right' ? x + gap + w / 2 : x) + moved[0], w / 2, this.width);
		const cy = keep((side === 'above' ? y - gap - h / 2 : side === 'below' ? y + gap + h / 2 : y) + moved[1], h / 2, this.height);
		this.later(() => {
			if (key) {
				const vary = this.groupOf(key.series).varyColors && !this.isLine(key.series);
				this.key(key.series, cx - w / 2, cy, sample, vary ? key.point : -1);
			}
			lines.forEach((line, i) => this.canvas.text(line, cx + mark / 2, cy - h / 2 + ascent(look) + i * height, { ...look, align: 'center' }));
		});
	}
}
