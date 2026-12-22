/**
 * Draws a chart as a metafile, for the picture an embedded chart shows until
 * someone opens it. The aim is a faithful picture of the data, not a copy of
 * what Excel would draw to the pixel.
 *
 * @module ppt/chart/chart-render
 */

import type { XlsCellValue } from '../../legacy-excel-workbook-types.js';
import type {
	XlsChart,
	XlsChartAxis,
	XlsChartData,
	XlsChartFill,
	XlsChartLine,
	XlsChartMarker,
	XlsChartSeries,
} from '../../legacy-excel-chart-read.js';
import { EmfCanvas, textWidth, type Point, type Stroke } from './emf-canvas.js';

export interface ChartSource {
	chart: XlsChart;
	/** Current values of a reference; the values stored with the chart when it cannot be resolved. */
	values: (data: XlsChartData | undefined) => readonly XlsCellValue[];
	/** 64 colours, `RRGGBB`. */
	palette: readonly string[];
	format: (value: number | string, format: string | undefined) => string;
	/** Number format of the first cell of a reference. */
	formatOf: (data: XlsChartData | undefined) => string | undefined;
}

const MAX_POINTS = 4000;
const LINE_WIDTH = { hairline: 0.5, thin: 0.75, medium: 1.5, thick: 2.25 } as const;
const DASHES: Partial<Record<XlsChartLine['style'], readonly number[]>> = {
	dash: [6, 3],
	dot: [1.5, 2],
	dashDot: [6, 2.5, 1.5, 2.5],
	dashDotDot: [6, 2.5, 1.5, 2.5, 1.5, 2.5],
};
const GRID: Stroke = { rgb: '808080', width: 0.5 };
const AXIS: Stroke = { rgb: '404040', width: 0.75 };
type Box = { x: number; y: number; w: number; h: number };
type Drawn = XlsChartSeries & { index: number; numbers: (number | undefined)[]; categoryNames: readonly XlsCellValue[]; title: string };

const numberOf = (value: XlsCellValue | undefined): number | undefined =>
	typeof value === 'number' && Number.isFinite(value) ? value : typeof value === 'boolean' ? Number(value) : undefined;
const textOf = (value: XlsCellValue | undefined): string =>
	value === null || value === undefined ? '' : typeof value === 'object' ? value.error : String(value);

/** Whether this module can draw the chart. */
export const canRender = (chart: XlsChart): boolean => chart.groups.every((group) => group.type !== 'surface');

/** `scale` enlarges the picture without changing its layout. */
export function renderChart(source: ChartSource, width: number, height: number, scale = 1): Uint8Array {
	return new Renderer(source, Math.max(20, width), Math.max(20, height), scale).draw();
}

/** Round limits and a step for a scale that covers `low` to `high`. */
export function niceScale(low: number, high: number, axis: XlsChartAxis | undefined, room: number): { min: number; max: number; step: number } {
	let bottom = Math.min(low, high);
	let top = Math.max(low, high);
	if (!Number.isFinite(bottom) || !Number.isFinite(top)) [bottom, top] = [0, 1];
	if (axis?.logarithmic) {
		const power = (value: number, round: (x: number) => number): number => 10 ** round(Math.log10(value) - (round === Math.ceil ? 1e-9 : -1e-9));
		const min = axis.min && axis.min > 0 ? axis.min : power(bottom > 0 ? Math.min(bottom, 1) : 1, Math.floor);
		const max = axis.max && axis.max > min ? axis.max : Math.max(min * 10, power(Math.max(top, 1), Math.ceil));
		return { min, max, step: 10 };
	}
	// Bars start at zero unless all values are close together.
	if (bottom > 0 && top - bottom > top / 6) bottom = 0;
	if (top < 0 && top - bottom > -bottom / 6) top = 0;
	if (bottom === top) {
		if (top > 0) bottom = 0;
		else if (top < 0) top = 0;
		else top = 1;
	}
	const [first, last] = [axis?.min ?? bottom, axis?.max ?? top];
	const span = Math.max(Math.abs(last - first), Number.MIN_VALUE * 1e10);
	const raw = span / Math.max(2, Math.min(10, Math.floor(room / 24)));
	const power = 10 ** Math.floor(Math.log10(raw));
	const step = axis?.majorUnit ?? ([1, 2, 5, 10].find((factor) => factor * power >= raw * 0.999) ?? 10) * power;
	const pad = (last - first) * 0.05;
	const min = axis?.min ?? (first === 0 ? 0 : Math.floor((first - (first < 0 ? pad : 0)) / step) * step);
	const max = axis?.max ?? (last === 0 ? 0 : Math.ceil((last + pad) / step - 1e-9) * step);
	return { min, max: max > min ? max : min + step, step };
}

class Scale {
	readonly min: number;
	readonly max: number;
	readonly step: number;
	readonly #log: boolean;
	constructor(
		range: { min: number; max: number; step: number },
		readonly axis: XlsChartAxis | undefined,
	) {
		({ min: this.min, max: this.max, step: this.step } = range);
		this.#log = axis?.logarithmic === true;
	}
	/** Position from 0 to 1. */
	at(value: number): number {
		const map = (x: number): number => (this.#log ? Math.log10(Math.max(x, Number.MIN_VALUE)) : x);
		const share = (map(value) - map(this.min)) / (map(this.max) - map(this.min));
		const bounded = Math.max(0, Math.min(1, share || 0));
		return this.axis?.reversed ? 1 - bounded : bounded;
	}
	get crossing(): number {
		const at = this.axis?.crossesAt;
		return at === 'max' ? this.max : Math.max(this.min, Math.min(this.max, at ?? (this.#log ? this.min : 0)));
	}
	*ticks(step = this.step): Generator<number> {
		if (this.#log) {
			for (let value = this.min, i = 0; value <= this.max * 1.0001 && i < 400; value *= 10, i++) yield value;
			return;
		}
		for (let i = 0; i <= 200; i++) {
			const value = this.min + step * i;
			if (value > this.max + step * 1e-6) return;
			// Steps such as 0.1 do not add up exactly.
			yield Number(value.toPrecision(12));
		}
	}
}

class Renderer {
	readonly #canvas: EmfCanvas;
	readonly #chart: XlsChart;
	readonly #series: Drawn[];
	readonly #size: number;

	constructor(
		readonly source: ChartSource,
		readonly width: number,
		readonly height: number,
		scale: number,
	) {
		this.#canvas = new EmfCanvas(width, height, scale);
		this.#chart = source.chart;
		this.#size = Math.max(6, Math.min(12, Math.min(width / 36, height / 22)));
		this.#series = this.#chart.series.map((series, index) => ({
			...series,
			index,
			numbers: source.values(series.values).slice(0, MAX_POINTS).map(numberOf),
			categoryNames: source.values(series.categories).slice(0, MAX_POINTS),
			title: series.name?.text ?? `Series${index + 1}`,
		}));
		this.#series.sort((a, b) => a.order - b.order);
	}

	#auto(index: number, line: boolean): string {
		const { palette } = this.source;
		const slot = index % 56;
		// Automatic fills use entries 24-31, lines 32-39, and then the rest of the palette.
		const at = slot < 8 ? (line ? 32 : 24) + slot : 8 + ((slot + (line ? 32 : 24)) % 56);
		return palette[at] ?? '808080';
	}
	#fill(fill: XlsChartFill | undefined, fallback: string | undefined): string | undefined {
		if (!fill) return fallback;
		return fill.type === 'none' ? undefined : (fill.rgb ?? fallback ?? 'C0C0C0');
	}
	#stroke(line: XlsChartLine | undefined, fallback: Stroke | undefined): Stroke | undefined {
		if (!line) return fallback;
		if (line.style === 'none') return undefined;
		const gray = { darkGray: '404040', mediumGray: '808080', lightGray: 'C0C0C0' }[line.style as string];
		const dash = DASHES[line.style];
		return { rgb: line.rgb ?? gray ?? fallback?.rgb ?? '000000', width: LINE_WIDTH[line.weight], ...(dash ? { dash } : {}) };
	}
	#isLine(series: Drawn): boolean {
		return ['line', 'scatter', 'radar'].includes(this.#chart.groups[series.group]!.type);
	}
	#lineOf(series: Drawn): Stroke | undefined {
		return this.#stroke(series.line, { rgb: this.#auto(series.index, true), width: 1.5 });
	}
	#pointFill(series: Drawn, point: number, vary: boolean): string | undefined {
		const own = series.points?.find((item) => item.index === point)?.fill;
		return this.#fill(own ?? series.fill, this.#auto(vary ? point : series.index, false));
	}

	draw(): Uint8Array {
		const canvas = this.#canvas;
		const { chartArea, title } = this.#chart;
		canvas.rect(0, 0, this.width, this.height, this.#fill(chartArea.fill, 'FFFFFF'), this.#stroke(chartArea.line, undefined));
		const size = this.#size;
		const gap = size * 0.7;
		const box: Box = { x: gap, y: gap, w: this.width - gap * 2, h: this.height - gap * 2 };
		if (title?.text) {
			const big = size * 1.4;
			for (const line of title.text.split(/\r\n|[\r\n]/).slice(0, 5)) {
				canvas.text(this.#clip(line, box.w, big), this.width / 2, box.y + big * 0.85, { size: big, bold: true, align: 'center' });
				box.y += big * 1.25;
				box.h -= big * 1.25;
			}
		}
		this.#legend(box);
		const round = this.#chart.groups[0]!.type;
		if (box.w > 10 && box.h > 10) {
			if (round === 'pie' || round === 'doughnut' || round === 'pieOfPie' || round === 'barOfPie') this.#pie(box);
			else if (round === 'radar' || round === 'filledRadar') this.#radar(box);
			else this.#axes(box);
		}
		return canvas.toBytes();
	}
	#clip(text: string, room: number, size: number): string {
		if (textWidth(text, size) <= room) return text;
		let end = Math.min(text.length, 400);
		while (end > 1 && textWidth(`${text.slice(0, end)}...`, size) > room) end--;
		return `${text.slice(0, end)}...`;
	}

	/** Entries of the legend, and the space the legend takes from `box`. */
	#legend(box: Box): void {
		const { legend, groups } = this.#chart;
		if (!legend) return;
		const canvas = this.#canvas;
		const size = this.#size;
		const kind = groups[0]!.type;
		const round = kind === 'pie' || kind === 'doughnut' || kind === 'pieOfPie' || kind === 'barOfPie';
		const single = this.#series.length === 1 && groups[0]!.varyColors && !this.#isLine(this.#series[0]!);
		const first = this.#series[0];
		const entries =
			(round || single) && first
				? first.numbers.map((_, i) => ({ text: this.#category(first, i), series: first, point: i }))
				: this.#series.map((series) => ({ text: series.title, series, point: -1 }));
		const key = size * 1.6;
		const row = size * 1.4;
		const { position } = legend;
		const horizontal = position === 'bottom' || position === 'top';
		const room = horizontal ? box.w : box.w * 0.4;
		const shown = entries.slice(0, 60).map((entry) => ({ ...entry, text: this.#clip(entry.text, room - key - size, size) }));
		if (!shown.length) return;
		const widths = shown.map((entry) => key + size * 1.2 + textWidth(entry.text, size));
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
		shown.forEach(({ text, series, point }, i) => {
			const [x, y] = [left + place[i]![0], top + place[i]![1]];
			if (place[i]![1] + row > h + 0.1) return;
			const middle = y + row / 2;
			if (this.#isLine(series)) {
				const stroke = this.#lineOf(series);
				if (stroke)
					canvas.polyline(
						[
							[x, middle],
							[x + key, middle],
						],
						stroke,
					);
				this.#marker(series, series.marker, x + key / 2, middle);
			} else
				canvas.rect(x + key * 0.3, middle - size * 0.3, size * 0.6, size * 0.6, this.#pointFill(series, Math.max(0, point), point >= 0), this.#edge(series));
			canvas.text(text, x + key + size * 0.4, middle + size * 0.35, { size });
		});
		if (horizontal) {
			box.h -= h + size * 0.5;
			if (position === 'top') box.y += h + size * 0.5;
		} else {
			box.w -= w + size * 0.6;
			if (position === 'left') box.x += w + size * 0.6;
		}
	}
	#edge(series: Drawn, point = -1): Stroke | undefined {
		return this.#stroke(series.points?.find((item) => item.index === point)?.line ?? series.line, { rgb: '000000', width: 0.5 });
	}
	#category(series: Drawn, index: number): string {
		const value = series.categoryNames[index];
		if (typeof value === 'number') return this.source.format(value, this.#chart.axes.category?.numFmt ?? this.source.formatOf(series.categories));
		return series.categoryNames.length ? textOf(value) : String(index + 1);
	}
	#marker(series: Drawn, marker: XlsChartMarker | undefined, x: number, y: number): void {
		const automatic: XlsChartMarker = {
			type: (['diamond', 'square', 'triangle', 'x', 'star', 'circle', 'plus', 'shortBar', 'longBar'] as const)[series.index % 9]!,
			size: 5,
			rgb: this.#auto(series.index, true),
			borderRgb: this.#auto(series.index, true),
		};
		const { type, size, rgb, borderRgb } = marker ?? automatic;
		if (type === 'none') return;
		const r = size / 2;
		const rim = borderRgb ?? rgb ?? '000000';
		const stroke: Stroke = { rgb: rim, width: 0.75 };
		const canvas = this.#canvas;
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
		const shape = (...points: readonly Point[]): void => canvas.polygon(points.map(([a, b]): Point => [x + a * r, y + b * r]), rgb, stroke);
		if (type === 'square') shape([-1, -1], [1, -1], [1, 1], [-1, 1]);
		else if (type === 'diamond') shape([0, -1], [1, 0], [0, 1], [-1, 0]);
		else if (type === 'triangle') shape([0, -1], [1, 1], [-1, 1]);
		else if (type === 'circle') canvas.ellipse(x, y, r, r, rgb, stroke);
		else if (type === 'shortBar') lines([0, 0, 1, 0]);
		else if (type === 'longBar') lines([-1, 0, 1, 0]);
		else {
			if (type !== 'plus') lines([-1, -1, 1, 1], [-1, 1, 1, -1]);
			if (type !== 'x') lines([0, -1, 0, 1]);
			if (type === 'plus') lines([-1, 0, 1, 0]);
		}
	}

	#pie(box: Box): void {
		const canvas = this.#canvas;
		const group = this.#chart.groups[0]!;
		const rings = group.type === 'doughnut' ? this.#series : this.#series.slice(0, 1);
		const furthest = Math.max(0, ...rings.flatMap((series) => [series.explosion ?? 0, ...(series.points ?? []).map((point) => point.explosion ?? 0)]));
		const radius = (Math.min(box.w, box.h) / 2 - 2) / (1 + furthest / 100);
		const [cx, cy] = [box.x + box.w / 2, box.y + box.h / 2];
		const hole = group.type === 'doughnut' ? Math.max(0.1, Math.min(0.9, (group.holeSize || 50) / 100)) : 0;
		rings.forEach((series, ring) => {
			const total = series.numbers.reduce<number>((sum, value) => sum + Math.abs(value ?? 0), 0);
			if (!total) return;
			const inner = hole ? radius * (hole + ((1 - hole) * ring) / rings.length) : 0;
			const outer = hole ? radius * (hole + ((1 - hole) * (ring + 1)) / rings.length) : radius;
			let angle = ((group.firstSliceAngle ?? 0) * Math.PI) / 180;
			series.numbers.forEach((value, i) => {
				const sweep = (Math.abs(value ?? 0) / total) * Math.PI * 2;
				if (!sweep) return;
				const away = (((series.points?.find((point) => point.index === i)?.explosion ?? series.explosion ?? 0) as number) / 100) * radius;
				const middle = angle + sweep / 2;
				const [x, y] = [cx + Math.sin(middle) * away, cy - Math.cos(middle) * away];
				const steps = Math.max(2, Math.ceil(sweep / 0.06));
				const arc = (r: number): Point[] =>
					Array.from({ length: steps + 1 }, (_, step): Point => {
						const at = angle + (sweep * step) / steps;
						return [x + Math.sin(at) * r, y - Math.cos(at) * r];
					});
				const points = inner ? [...arc(outer), ...arc(inner).reverse()] : sweep > Math.PI * 1.9999 ? arc(outer) : [[x, y] as Point, ...arc(outer)];
				canvas.polygon(points, this.#pointFill(series, i, group.varyColors), this.#edge(series, i));
				angle += sweep;
			});
		});
	}

	#radar(box: Box): void {
		const canvas = this.#canvas;
		const size = this.#size;
		const count = Math.max(3, ...this.#series.map((series) => series.numbers.length));
		const radius = Math.max(5, Math.min(box.w, box.h) / 2 - size * 1.6);
		const [cx, cy] = [box.x + box.w / 2, box.y + box.h / 2];
		const all = this.#series.flatMap((series) => series.numbers.filter((value) => value !== undefined));
		const axis = this.#chart.axes.value;
		const scale = new Scale(niceScale(Math.min(...all, 0), Math.max(...all, 0), axis, radius), axis);
		const at = (index: number, share: number): Point => {
			const angle = (index / count) * Math.PI * 2;
			return [cx + Math.sin(angle) * share * radius, cy - Math.cos(angle) * share * radius];
		};
		const ring = (share: number): Point[] => Array.from({ length: count }, (_, i) => at(i, share));
		for (const tick of scale.ticks()) if (axis?.majorGridlines !== false) canvas.polygon(ring(scale.at(tick)), undefined, GRID);
		for (let i = 0; i < count; i++) {
			canvas.polyline([[cx, cy], at(i, 1)], GRID);
			const label = this.#series[0] ? this.#category(this.#series[0], i) : '';
			const [x, y] = at(i, 1 + size / radius);
			canvas.text(this.#clip(label, box.w / 3, size), x, y + size * 0.35, { size, align: 'center' });
		}
		for (const tick of scale.ticks()) canvas.text(this.#number(tick, axis, false), cx - 3, cy - scale.at(tick) * radius + size * 0.35, { size: size * 0.9, align: 'right' });
		for (const series of this.#series) {
			const points = Array.from({ length: count }, (_, i) => at(i, scale.at(series.numbers[i] ?? scale.min)));
			if (this.#chart.groups[series.group]!.type === 'filledRadar') canvas.polygon(points, this.#pointFill(series, 0, false), this.#edge(series));
			else {
				const stroke = this.#lineOf(series);
				if (stroke) canvas.polyline([...points, points[0]!], stroke);
				if (series.marker) for (const [x, y] of points) this.#marker(series, series.marker, x, y);
			}
		}
	}
	#number(value: number, axis: XlsChartAxis | undefined, percent: boolean): string {
		if (axis?.numFmt) return this.source.format(value, axis.numFmt);
		if (percent) return `${Math.round(value * 100)}%`;
		return this.source.format(value, this.source.formatOf(this.#series[0]?.values));
	}

	/** Lowest and highest value a set of groups reaches, with stacking applied. */
	#reach(members: readonly Drawn[]): [number, number] {
		let [low, high] = [Infinity, -Infinity];
		const see = (value: number): void => {
			low = Math.min(low, value);
			high = Math.max(high, value);
		};
		const groups = new Set(members.map((series) => series.group));
		for (const index of groups) {
			const own = members.filter((series) => series.group === index);
			for (const [, , to] of this.#stack(own, index)) for (const value of to) if (value !== undefined) see(value);
		}
		return [low, high];
	}
	/** Start and end of every point of every series, on top of the series below it where they are stacked. */
	#stack(members: readonly Drawn[], group: number): [Drawn, number[], (number | undefined)[]][] {
		const { grouping } = this.#chart.groups[group]!;
		const count = Math.max(0, ...members.map((series) => series.numbers.length));
		const totals = Array.from({ length: count }, (_, i) => members.reduce((sum, series) => sum + Math.abs(series.numbers[i] ?? 0), 0));
		const up = new Array<number>(count).fill(0);
		const down = new Array<number>(count).fill(0);
		return members.map((series) => {
			const from: number[] = [];
			const to = Array.from({ length: count }, (_, i) => {
				let value = series.numbers[i];
				from.push(0);
				if (value === undefined || grouping === 'standard') return value;
				if (grouping === 'percent') value = totals[i] ? value / totals[i]! : 0;
				const pile = value < 0 ? down : up;
				from[i] = pile[i]!;
				pile[i]! += value;
				return pile[i]!;
			});
			return [series, from, to];
		});
	}

	#axes(outer: Box): void {
		const canvas = this.#canvas;
		const { groups, axes, plotArea } = this.#chart;
		const size = this.#size;
		const type = groups[0]!.type;
		const flat = type === 'bar';
		const points = type === 'scatter' || type === 'bubble';
		const count = Math.max(1, ...this.#series.map((series) => series.numbers.length));
		const of = (secondary: boolean): Drawn[] => this.#series.filter((series) => groups[series.group]!.secondary === secondary);
		const main = of(false).length ? of(false) : this.#series;
		const second = of(true).length && of(true).length < this.#series.length ? of(true) : [];
		const box: Box = { ...outer };
		// Titles first, then room for the labels.
		const names = flat ? ({ left: 'category', bottom: 'value' } as const) : ({ left: 'value', bottom: 'category' } as const);
		const leftTitle = axes[names.left]?.title?.text;
		const bottomTitle = axes[names.bottom]?.title?.text;
		const rightTitle = second.length ? axes.secondaryValue?.title?.text : undefined;
		const titleRoom = size * 1.5;
		if (leftTitle) {
			box.x += titleRoom;
			box.w -= titleRoom;
		}
		if (bottomTitle) box.h -= titleRoom;
		if (rightTitle) box.w -= titleRoom;

		const percent = groups[main[0]?.group ?? 0]!.grouping === 'percent' && !points;
		const room = flat ? box.w / 2 : box.h;
		const scaleFor = (members: readonly Drawn[], axis: XlsChartAxis | undefined): Scale => new Scale(niceScale(...this.#reach(members), axis, room), axis);
		const value = scaleFor(main, axes.value);
		const other = second.length ? scaleFor(second, axes.secondaryValue ?? axes.value) : undefined;
		const across = points ? this.#across(box) : undefined;
		const shown = (axis: XlsChartAxis | undefined): boolean => axis !== undefined && axis.labels !== 'none';
		const valueText = (tick: number): string => this.#number(tick, axes.value, percent);
		const valueWidth = Math.max(0, ...[...value.ticks()].map((tick) => textWidth(valueText(tick), size)));
		const labels = Array.from({ length: Math.min(count, MAX_POINTS) }, (_, i) => (main[0] ? this.#category(main[0], i) : ''));
		const longest = Math.max(0, ...labels.map((label) => textWidth(label, size)));
		const under = size * 1.5;
		if (flat) {
			if (shown(axes.category)) {
				const wide = Math.min(longest, box.w * 0.4) + size * 0.6;
				box.x += wide;
				box.w -= wide;
			}
			if (shown(axes.value)) box.h -= under;
			box.w -= valueWidth / 2;
		} else {
			if (shown(axes.value)) {
				box.x += valueWidth + size * 0.6;
				box.w -= valueWidth + size * 0.6;
			}
			if (shown(axes.category)) box.h -= under;
			if (other && shown(axes.secondaryValue)) box.w -= Math.max(0, ...[...other.ticks()].map((tick) => textWidth(this.#number(tick, axes.secondaryValue, false), size))) + size * 0.6;
		}
		box.y += size * 0.4;
		box.h -= size * 0.4;
		if (box.w < 5 || box.h < 5) return;
		canvas.rect(box.x, box.y, box.w, box.h, this.#fill(plotArea.fill, undefined), this.#stroke(plotArea.line, undefined));

		const along = (share: number): number => (flat ? box.x + share * box.w : box.y + box.h - share * box.h);
		const between = !points && !(axes.category?.betweenCategories === false || (type === 'area' && axes.category?.betweenCategories !== true));
		const slot = (flat ? box.h : box.w) / Math.max(1, between ? count : count - 1);
		const place = (index: number): number => {
			const at = between ? (index + 0.5) * slot : count > 1 ? index * slot : (flat ? box.h : box.w) / 2;
			const turned = axes.category?.reversed ? (flat ? box.h : box.w) - at : at;
			return flat ? box.y + box.h - turned : box.x + turned;
		};
		const segment = (at: number, vertical: boolean, from: number, to: number, stroke: Stroke): void =>
			canvas.polyline(
				vertical
					? [
							[at, from],
							[at, to],
						]
					: [
							[from, at],
							[to, at],
						],
				stroke,
			);
		const grid = (scale: Scale, axis: XlsChartAxis | undefined, vertical: boolean, to: (share: number) => number): void => {
			const line = (tick: number, stroke: Stroke): void =>
				vertical ? segment(to(scale.at(tick)), true, box.y, box.y + box.h, stroke) : segment(to(scale.at(tick)), false, box.x, box.x + box.w, stroke);
			if (axis?.minorGridlines) for (const tick of scale.ticks(axis.minorUnit ?? scale.step / 5)) line(tick, { rgb: 'D0D0D0', width: 0.5 });
			if (axis?.majorGridlines) for (const tick of scale.ticks()) line(tick, GRID);
		};
		grid(value, axes.value, flat, along);
		if (across) grid(across, axes.category, true, (share) => box.x + share * box.w);
		else if (axes.category?.majorGridlines)
			for (let i = 0; i <= count; i++) {
				const at = (flat ? box.y : box.x) + Math.min(i * slot, flat ? box.h : box.w);
				if (flat) segment(at, false, box.x, box.x + box.w, GRID);
				else segment(at, true, box.y, box.y + box.h, GRID);
			}

		groups.forEach((group, index) => {
			const members = this.#series.filter((series) => series.group === index);
			if (!members.length) return;
			const scale = group.secondary && other ? other : value;
			const stacked = this.#stack(members, index);
			if (group.type === 'column' || group.type === 'bar') this.#bars(stacked, index, scale, slot, place, along, flat);
			else if (across && (group.type === 'scatter' || group.type === 'bubble')) this.#scatter(members, scale, across, box, group.type === 'bubble');
			else if (group.type === 'area') {
				// Without stacking the first series lies behind the others.
				for (const [series, from, to] of stacked) {
					const upper = to.map((end, i): Point => [place(i), along(scale.at(end ?? 0))]);
					const lower = from.map((start, i): Point => [place(i), along(scale.at(group.grouping === 'standard' ? scale.crossing : start))]).reverse();
					canvas.polygon([...upper, ...lower], this.#pointFill(series, -1, false), this.#edge(series));
				}
			} else
				for (const [series, , to] of stacked)
					this.#path(
						series,
						to.map((end, i): Point | undefined => (end === undefined ? undefined : [place(i), along(scale.at(end))])),
					);
		});
		this.#frame({ box, value, other, across, flat, labels, place, along, slot, valueText, segment, under });
		const middle = box.y + box.h / 2;
		if (leftTitle) canvas.text(leftTitle, outer.x + size, middle, { size, bold: true, align: 'center', vertical: true });
		if (rightTitle) canvas.text(rightTitle, outer.x + outer.w - size * 0.3, middle, { size, bold: true, align: 'center', vertical: true });
		if (bottomTitle) canvas.text(bottomTitle, box.x + box.w / 2, outer.y + outer.h - size * 0.2, { size, bold: true, align: 'center' });
	}
	#across(box: Box): Scale {
		const all = this.#series.flatMap((series) => this.#horizontal(series).filter((value) => value !== undefined));
		const { category } = this.#chart.axes;
		return new Scale(niceScale(Math.min(...all), Math.max(...all), category, box.w / 1.6), category);
	}
	#horizontal(series: Drawn): (number | undefined)[] {
		const own = series.categoryNames.map(numberOf);
		// Excel counts from one when the horizontal values are not numbers.
		return own.some((value) => value !== undefined) ? own : series.numbers.map((_, i) => i + 1);
	}

	#bars(
		stacked: [Drawn, number[], (number | undefined)[]][],
		index: number,
		scale: Scale,
		slot: number,
		place: (index: number) => number,
		along: (share: number) => number,
		flat: boolean,
	): void {
		const group = this.#chart.groups[index]!;
		const pile = group.grouping !== 'standard';
		const overlap = pile ? 1 : Math.max(-1, Math.min(1, (group.overlap ?? 0) / 100));
		const lanes = stacked.length;
		const thick = slot / (lanes - (lanes - 1) * overlap + (group.gap ?? 150) / 100);
		const spread = thick * (lanes - (lanes - 1) * overlap);
		const vary = group.varyColors && lanes === 1;
		stacked.forEach(([series, from, to], lane) => {
			to.forEach((end, i) => {
				if (end === undefined) return;
				const [a, b] = [along(scale.at(pile ? from[i]! : scale.crossing)), along(scale.at(end))];
				const offset = -spread / 2 + lane * thick * (1 - overlap);
				const start = place(i) + (flat ? -offset - thick : offset);
				const fill = this.#pointFill(series, i, vary);
				const edge = this.#edge(series, i);
				if (flat) this.#canvas.rect(Math.min(a, b), start, Math.abs(a - b), thick, fill, edge);
				else this.#canvas.rect(start, Math.min(a, b), thick, Math.abs(a - b), fill, edge);
			});
		});
	}
	/** A line with its markers; missing points leave a gap or are bridged. */
	#path(series: Drawn, points: readonly (Point | undefined)[]): void {
		const stroke = this.#lineOf(series);
		const parts: Point[][] = [[]];
		for (const point of points) {
			if (point) parts.at(-1)!.push(point);
			else if (this.#chart.emptyCells === 'gap') parts.push([]);
		}
		if (stroke) for (const part of parts) this.#canvas.polyline(series.smooth ? smoothed(part) : part, stroke);
		points.forEach((point, i) => {
			if (point) this.#marker(series, series.points?.find((item) => item.index === i)?.marker ?? series.marker, point[0], point[1]);
		});
	}
	#scatter(members: readonly Drawn[], scale: Scale, across: Scale, box: Box, bubble: boolean): void {
		const sizes = members.map((series) => this.source.values(series.bubbleSizes).map(numberOf));
		const largest = Math.max(1e-300, ...sizes.flat().map((value) => Math.abs(value ?? 0)));
		members.forEach((series, n) => {
			const horizontal = this.#horizontal(series);
			const points = series.numbers.map((y, i): Point | undefined => {
				const x = horizontal[i];
				return x === undefined || y === undefined ? undefined : [box.x + across.at(x) * box.w, box.y + box.h - scale.at(y) * box.h];
			});
			if (!bubble) {
				this.#path(series, points);
				return;
			}
			points.forEach((point, i) => {
				if (!point) return;
				const r = Math.sqrt(Math.abs(sizes[n]![i] ?? largest) / largest) * Math.min(box.w, box.h) * 0.125;
				this.#canvas.ellipse(point[0], point[1], r, r, this.#pointFill(series, i, false), this.#edge(series, i));
			});
		});
	}

	/** Axis lines, tick marks and labels, on top of the data. */
	#frame(view: {
		box: Box;
		value: Scale;
		other: Scale | undefined;
		across: Scale | undefined;
		flat: boolean;
		labels: readonly string[];
		place: (index: number) => number;
		along: (share: number) => number;
		slot: number;
		valueText: (tick: number) => string;
		segment: (at: number, vertical: boolean, from: number, to: number, stroke: Stroke) => void;
		under: number;
	}): void {
		const { box, value, other, across, flat, labels, place, along, slot, valueText, segment, under } = view;
		const canvas = this.#canvas;
		const size = this.#size;
		const { axes } = this.#chart;
		const reach = size * 0.3;
		const tick = (at: number, vertical: boolean, line: number, style: XlsChartAxis['majorTicks']): void => {
			if (style === 'none') return;
			// Outside is below or left of the axis line.
			const out = style === 'inside' ? 0 : reach;
			const back = style === 'outside' ? 0 : reach;
			if (vertical) segment(at, true, line - back, line + out, AXIS);
			else segment(at, false, line - out, line + back, AXIS);
		};
		const low = flat ? box.x : box.y + box.h;
		const zero = along(value.at(value.crossing));
		if (axes.category) {
			// The category axis runs where the value axis is crossed; its labels stay at the edge unless told otherwise.
			if (axes.category.line) {
				if (flat) segment(zero, true, box.y, box.y + box.h, AXIS);
				else segment(zero, false, box.x, box.x + box.w, AXIS);
			}
			const edge = axes.category.labels === 'low' ? low : axes.category.labels === 'high' ? (flat ? box.x + box.w : box.y) : zero;
			if (across) {
				for (const step of across.ticks()) {
					const x = box.x + across.at(step) * box.w;
					tick(x, true, zero, axes.category.majorTicks);
					if (axes.category.labels !== 'none') canvas.text(this.#number(step, axes.category, false), x, edge + under * 0.85, { size, align: 'center' });
				}
			} else {
				const widest = Math.max(size, ...labels.map((label) => Math.min(textWidth(label, size), slot * 4)));
				const need = flat ? size * 1.1 : Math.min(widest + size * 0.5, slot * 4);
				const every = Math.max(axes.category.labelInterval && axes.category.labelInterval > 1 ? axes.category.labelInterval : 1, Math.ceil(need / slot - 0.35));
				labels.forEach((label, i) => {
					if (i % Math.max(1, axes.category!.tickInterval ?? 1) === 0) {
						const at = (flat ? box.y : box.x) + Math.min(i * slot, flat ? box.h : box.w);
						tick(at, !flat, zero, axes.category!.majorTicks);
					}
					if (axes.category!.labels === 'none' || i % every) return;
					if (flat) canvas.text(this.#clip(label, this.width * 0.4, size), edge - size * 0.5, place(i) + size * 0.35, { size, align: 'right' });
					else canvas.text(this.#clip(label, slot * every, size), place(i), edge + under * 0.85, { size, align: 'center' });
				});
			}
		}
		const values = (scale: Scale, axis: XlsChartAxis | undefined, right: boolean, text: (step: number) => string): void => {
			if (!axis) return;
			const line = flat ? low : right ? box.x + box.w : box.x;
			const base = flat ? box.y + box.h : line;
			if (axis.line) {
				if (flat) segment(base, false, box.x, box.x + box.w, AXIS);
				else segment(line, true, box.y, box.y + box.h, AXIS);
			}
			for (const step of scale.ticks()) {
				const at = along(scale.at(step));
				tick(at, flat, base, axis.majorTicks);
				if (axis.labels === 'none') continue;
				if (flat) canvas.text(text(step), at, base + under * 0.85, { size, align: 'center' });
				else canvas.text(text(step), right ? line + size * 0.5 : line - size * 0.5, at + size * 0.35, { size, align: right ? 'left' : 'right' });
			}
		};
		values(value, axes.value, false, valueText);
		if (other) values(other, axes.secondaryValue, true, (step) => this.#number(step, axes.secondaryValue, false));
	}
}

/** A curve through the points (Catmull-Rom), cut into short lines. */
function smoothed(points: readonly Point[]): readonly Point[] {
	if (points.length < 3 || points.length > 1000) return points;
	const out: Point[] = [points[0]!];
	for (let i = 0; i + 1 < points.length; i++) {
		const [a, b, c, d] = [points[Math.max(0, i - 1)]!, points[i]!, points[i + 1]!, points[Math.min(points.length - 1, i + 2)]!];
		for (let step = 1; step <= 8; step++) {
			const t = step / 8;
			const mix = (at: 0 | 1): number =>
				0.5 * (2 * b[at] + (c[at] - a[at]) * t + (2 * a[at] - 5 * b[at] + 4 * c[at] - d[at]) * t * t + (3 * b[at] - a[at] - 3 * c[at] + d[at]) * t * t * t);
			out.push([mix(0), mix(1)]);
		}
	}
	return out;
}
