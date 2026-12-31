/**
 * Flat charts with axes: columns, bars, lines, areas, points and bubbles,
 * alone or combined, on the primary and secondary axes.
 *
 * @module chart-picture/plot-area
 */

import type { XlsChartAxis, XlsChartGroup } from '../legacy-excel-chart-read.js';
import type { XlsLabelPosition } from '../legacy-excel-chart-parts-read.js';
import { niceScale, Scale, type ScaleRoom } from './axis-scale.js';
import type { Point, Stroke } from './emf-canvas.js';
import { firstEnds, turnedEnds, type Ends } from './point-names.js';
import { PIXELS, pixelWidth } from './screen-widths.js';
import { barNames, type BarNames } from './bar-names.js';
import { axisTitleRoom, besideRoom, lastRoom, shareWidth, levelNames, levelRoom, plainRoom, riseRoom, sideNames, sideRoom, valueSpacing, type SideNames } from './earlier-layout.js';
import { ascent, heightOf, keyWidth, labelBase, labelGap, labelRise, labelRoom, titleHeight, wrap, type TextLook } from './layout.js';
import { HAIRLINE, isPie, MAX_POINTS, numberOf, THIN, type Box, type ChartPainter, type Drawn, type Side } from './painter.js';
import { errorRanges, fitTrend, type TrendCurve } from './trend.js';

/** Start and end of every point of a series; stacked series start where the one below ends. */
export interface Stacked {
	series: Drawn;
	from: number[];
	to: (number | undefined)[];
}
export function stackSeries(members: readonly Drawn[], grouping: XlsChartGroup['grouping']): Stacked[] {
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
		return { series, from, to };
	});
}
/** Lowest and highest of many numbers. */
export function reachOf(values: Iterable<number | undefined>): [number, number] {
	let [low, high] = [Infinity, -Infinity];
	for (const value of values) {
		if (value === undefined || !Number.isFinite(value)) continue;
		low = Math.min(low, value);
		high = Math.max(high, value);
	}
	return [low, high];
}

/** The groups that share a pair of axes. */
interface Frame {
	secondary: boolean;
	/** Bars: categories run upwards and values to the right. */
	flat: boolean;
	/** Scatter and bubble charts have numbers on both axes. */
	points: boolean;
	groups: number[];
	members: Drawn[];
	category: XlsChartAxis | undefined;
	values: XlsChartAxis | undefined;
	scale: Scale;
	across: Scale | undefined;
	percent: boolean;
	count: number;
	between: boolean;
}
type Edge = 'left' | 'right' | 'top' | 'bottom';
/** Text of the labels below or above a horizontal axis. */
interface Names {
	/** Degrees counter-clockwise. */
	angle: 0 | 45 | 90;
	/** Every how many categories a label is shown. */
	every: number;
	lines: readonly (readonly string[])[];
}

/** Length of a tick mark in points. */
const TICK = 3.5;

interface Series {
	xs: (number | undefined)[];
	trends: { curve: TrendCurve; index: number }[];
	up: ([number, number] | undefined)[] | undefined;
	across: ([number, number] | undefined)[] | undefined;
}

/** Labels below a flat plot area get this much more than below one in perspective. */
const STEP = 1.25;
class PlotArea {
	readonly #frames: Frame[] = [];
	readonly #extras = new Map<Drawn, Series>();
	#box: Box;
	/** How far labels reach to the left of the plot area. */
	#overhang = 0;
	readonly #names = new Map<Frame, Names>();
	readonly #sideNames = new Map<Frame, SideNames>();

	constructor(
		readonly p: ChartPainter,
		readonly outer: Box,
		readonly spare = 0,
	) {
		this.#box = { ...outer };
	}

	// --- numbers ----------------------------------------------------------------

	#horizontal(series: Drawn): (number | undefined)[] {
		const own = series.categoryNames.map(numberOf);
		// Excel counts from one when the horizontal values are not numbers.
		return own.some((value) => value !== undefined) ? own : series.numbers.map((_, i) => i + 1);
	}
	#measure(series: Drawn, points: boolean): Series {
		const lengths = (data: Drawn['values'] | undefined): (number | undefined)[] => (data ? this.p.source.values(data).slice(0, MAX_POINTS).map(numberOf) : []);
		const xs = points ? this.#horizontal(series) : series.numbers.map((_, i) => i + 1);
		const { x, y } = series.errorBars ?? {};
		const ranges = (bars: typeof x, numbers: readonly (number | undefined)[]) =>
			bars && errorRanges(bars, numbers, { plus: lengths(bars.plus), minus: lengths(bars.minus) });
		return {
			xs,
			trends: (series.trendlines ?? []).flatMap((line, index) => {
				const curve = fitTrend(line, xs, series.numbers);
				return curve ? [{ curve, index }] : [];
			}),
			up: ranges(y, series.numbers),
			across: points ? ranges(x, xs) : undefined,
		};
	}
	/** Values a set of groups reaches, with stacking, error bars and trend lines. */
	*#reach(groups: readonly number[]): Generator<number | undefined> {
		for (const index of groups) {
			const members = this.p.series.filter((series) => series.group === index);
			for (const { series, to } of stackSeries(members, this.p.chart.groups[index]!.grouping)) {
				yield* to;
				const { up, trends } = this.#extras.get(series)!;
				for (const [i, range] of (up ?? []).entries()) {
					const lift = (to[i] ?? 0) - (series.numbers[i] ?? 0);
					if (range) yield* [range[0] + lift, range[1] + lift];
				}
				for (const { curve } of trends) yield* [curve.at(curve.from), curve.at(curve.to)];
			}
		}
	}
	#prepare(): void {
		const { chart, series } = this.p;
		const { axes, groups } = chart;
		const box = this.outer;
		for (const secondary of [false, true]) {
			const own = groups.flatMap((group, i) =>
				group.secondary === secondary && !isPie(group) && group.type !== 'radar' && group.type !== 'filledRadar' && series.some((item) => item.group === i) ? [i] : [],
			);
			if (!own.length) continue;
			const kinds = own.map((i) => groups[i]!.type);
			const members = series.filter((item) => own.includes(item.group));
			const points = kinds.every((type) => type === 'scatter' || type === 'bubble');
			for (const item of members) this.#extras.set(item, this.#measure(item, points));
			const flat = kinds[0] === 'bar';
			const bubbles = !this.p.source.graph && kinds.includes('bubble') ? { bubbles: true } : {};
			const main = this.#frames[0];
			const shared = main && main.flat === flat && main.points === points ? main : undefined;
			const category = secondary ? axes.secondaryCategory : axes.category;
			const values = secondary ? axes.secondaryValue : axes.value;
			// An axis that was deleted leaves its series on the primary one.
			const base = category?.labels === 'none' && shared ? shared.category : (category ?? shared?.category);
			// The columns of a data table stand under the middle of their categories.
			const between = !points && (chart.dataTable !== undefined || !(base?.betweenCategories === false || (kinds.every((type) => type === 'area') && base?.betweenCategories !== true)));
			const longest = members.reduce((most, item) => Math.max(most, item.numbers.length), 1);
			const forward = members.flatMap((item) => (points ? [] : (this.#extras.get(item)!.trends.map(({ curve }) => curve.to - item.numbers.length))));
			const extra = Math.ceil(Math.min(1000, Math.max(0, ...forward)) - (between ? 0.5 : 0));
			const count = Math.max(longest + Math.max(0, extra), shared && !points ? shared.count : 1);
			if (shared && !points) shared.count = count;
			const percent = !points && own.every((i) => groups[i]!.grouping === 'percent');
			const reach = shared && !values ? ([0, 1] as [number, number]) : reachOf(this.#reach(secondary || axes.secondaryValue ? own : groups.map((_, i) => i).filter((i) => own.includes(i) || this.#follows(i, flat, points))));
			const scale =
				shared && !values
					? shared.scale
					: new Scale(
							niceScale(...reach, values, { ...this.#room(values, this.p.chart.earlierLayout ? this.#lengthOf(flat, false, flat ? category : values, flat ? values : category, { count, members, values }) : flat ? box.w : box.h, flat, percent, percent ? undefined : this.p.number(reach[1], values, false, members[0])), ...bubbles }),
							values,
						);
			let across: Scale | undefined;
			if (points && shared && !category) across = shared.across;
			else if (points) {
				const ranges = members.flatMap((item) => {
					const { xs, trends, across: bars } = this.#extras.get(item)!;
					return [...xs, ...trends.flatMap(({ curve }) => [curve.from, curve.to]), ...(bars ?? []).flatMap((range) => range ?? [])];
				});
				const wide = reachOf(ranges);
				const text = this.p.chart.earlierLayout || !Number.isFinite(wide[1]) ? undefined : this.p.number(wide[1], category, false, members[0]);
				across = new Scale(niceScale(...wide, category, { ...this.#room(category, this.p.chart.earlierLayout ? this.#lengthOf(false, true, values, category, { count, members, values }) : box.w, true, false, text), ...bubbles }), category);
			}
			this.#frames.push({
				secondary,
				flat,
				points,
				groups: own,
				members,
				category,
				values,
				scale,
				across,
				percent,
				count,
				between,
			});
		}
	}
	#room(axis: XlsChartAxis | undefined, length: number, level: boolean, exact = false, widest?: string): ScaleRoom {
		const look = this.p.look(axis?.labelFont);
		const height = heightOf(look);
		if (this.p.chart.earlierLayout) return { room: Math.max(1, length), spacing: valueSpacing(look, level, widest), exact };
		// The values along the bottom of the chart leave some room at its sides.
		if (level) return { room: Math.max(1, length - height * 1.5), spacing: Math.max(look.size * 3.5, widest ? this.p.textWidth(widest, look) * 1.15 : 0), exact };
		return { room: Math.max(1, length - height * 1.1), spacing: height * 1.1, exact };
	}
	/** Whether a secondary group without axes of its own uses the primary ones; its values count for their scale. */
	#follows(index: number, flat: boolean, points: boolean): boolean {
		const { type, secondary } = this.p.chart.groups[index]!;
		const [bar, xy] = [type === 'bar', type === 'scatter' || type === 'bubble'];
		if (!secondary || bar !== flat || xy !== points || isPie({ type }) || type === 'radar' || type === 'filledRadar') return false;
		for (const item of this.p.series) if (item.group === index && !this.#extras.has(item)) this.#extras.set(item, this.#measure(item, points));
		return true;
	}

	// --- positions --------------------------------------------------------------

	/** Position of a category, or a horizontal value, from 0 to 1. Categories count from 1. */
	#share(frame: Frame, x: number): number {
		if (frame.across) return frame.across.at(x);
		const { count, between } = frame;
		const at = between ? (x - 0.5) / count : count > 1 ? (x - 1) / (count - 1) : 0.5;
		return this.#turned(frame) ? 1 - at : at;
	}
	#turned(frame: Frame): boolean {
		return (frame.category ?? this.#frames[0]!.category)?.reversed === true;
	}
	#point(frame: Frame, x: number, value: number): Point {
		return this.#spot(frame, this.#share(frame, x), frame.scale.at(value));
	}
	#spot({ flat }: Frame, along: number, up: number): Point {
		const { x, y, w, h } = this.#box;
		return flat ? [x + up * w, y + h - along * h] : [x + along * w, y + h - up * h];
	}
	/** Length of one category in points. */
	#slot(frame: Frame): number {
		return (frame.flat ? this.#box.h : this.#box.w) / Math.max(1, frame.between ? frame.count : frame.count - 1);
	}
	/** Where the value axis stands along the categories. */
	#valueLine(frame: Frame): number {
		const { across, category, secondary, count, between } = frame;
		if (across) return across.at(across.crossing);
		const at = category?.crossesAt;
		if (category === undefined) return secondary ? 1 : 0;
		const share = at === 'max' ? 1 : typeof at === 'number' ? Math.max(0, Math.min(1, between ? (at - 1) / count : (at - 1) / Math.max(1, count - 1))) : 0;
		return category.reversed ? 1 - share : share;
	}
	/** Where labels lie: next to their axis or at one end of the other. */
	#labelLine(axis: XlsChartAxis, line: number, other: XlsChartAxis | undefined): number {
		const end = axis.labels === 'low' ? 0 : axis.labels === 'high' ? 1 : undefined;
		return end === undefined ? line : other?.reversed ? 1 - end : end;
	}
	#edge(flat: boolean, line: number): Edge | undefined {
		return line <= 0.001 ? (flat ? 'bottom' : 'left') : line >= 0.999 ? (flat ? 'top' : 'right') : undefined;
	}

	// --- layout -----------------------------------------------------------------

	draw(): void {
		const { p, outer } = this;
		const { chart, canvas, frame: whole } = p;
		this.#prepare();
		const [main] = this.#frames;
		if (!main) return;
		const box = this.#box;
		const { size } = p;
		const take = (edge: Edge | undefined, room: number): void => {
			if (edge === 'left') box.x += room;
			if (edge === 'top') box.y += room;
			if (edge === 'left' || edge === 'right') box.w -= room;
			else if (edge) box.h -= room;
		};
		const titled = new Set<Edge>();
		const around = p.placed !== undefined && !chart.plotArea.place?.inner;
		const titles: { edge: Edge; axis: XlsChartAxis }[] = [];
		for (const { flat, secondary, category, values } of this.#frames) {
			const upright: Edge = secondary ? 'right' : 'left';
			const level: Edge = secondary ? 'top' : 'bottom';
			if (category?.title?.text) titles.push({ edge: flat ? upright : level, axis: category });
			if (values?.title?.text) titles.push({ edge: flat ? level : upright, axis: values });
		}
		const drawTitles = titles.map(({ edge, axis }) => {
			const look = p.look(axis.titleFont, true);
			const text = axis.title!.text.replace(/\s+/g, ' ');
			const turned = (edge === 'left' || edge === 'right') && axis.titleRotation !== 0;
			const wide = p.textWidth(text, look);
			const thick = (edge === 'left' || edge === 'right') && !turned ? Math.min(outer.w * 0.3, wide) + 3 : chart.earlierLayout ? axisTitleRoom(look) : titleHeight(look);
			// A plot area placed with its labels has the titles outside.
			if (around) take(edge, -thick);
			const [x, y, w, h] = [box.x, box.y, box.w, box.h];
			take(edge, thick);
			titled.add(edge);
			return (): void => {
				const vertical = edge === 'left' || edge === 'right';
				const place = axis.titlePlace;
				if (vertical && !turned && place?.from !== 'chart') {
					const [dx, dy] = place ? [place.x * this.#box.w, place.y * this.#box.h] : [0, 0];
					canvas.text(p.clip(text, outer.w * 0.3, look), (edge === 'left' ? x : x + w - thick) + 1.5 + dx, this.#box.y + this.#box.h / 2 - heightOf(look) / 2 + ascent(look) + dy, look);
					return;
				}
				const outwards = edge === 'left' || edge === 'top';
				const base = !chart.earlierLayout ? 1.5 + ascent(look) : outwards ? plainRoom + 2.5 + look.size * 0.94 : thick - plainRoom - 2.8 - look.size * 0.44;
				const [dx, dy] = place ? [place.x * (place.of ? this.#box.w : whole.w), place.y * (place.of ? this.#box.h : whole.h)] : [0, 0];
				const fixed = place?.from === 'chart' ? { x: whole.x + dx, y: whole.y + dy } : undefined;
				const long = p.textWidth(p.clip(text, vertical ? outer.h : outer.w, look), look);
				const [left, top] = vertical ? [(fixed?.x ?? (edge === 'left' ? x : x + w - thick) + dx) + base, fixed ? fixed.y + long / 2 : this.#box.y + this.#box.h / 2 + dy] : [fixed ? fixed.x + long / 2 : this.#box.x + this.#box.w / 2 + dx, (fixed?.y ?? (edge === 'top' ? y : y + h - thick) + dy) + base];
				// The earlier rules centre a text by its width in whole pixels.
				const [offX, offY] = !chart.earlierLayout ? [0, 0] : vertical ? [0, long * 0.09] : [1.7, 0];
				canvas.text(p.clip(text, vertical ? outer.h : outer.w, look), left + offX, top + offY, { ...look, align: 'center', vertical });
			};
		});
		// The data table takes the place of the category labels.
		const table = chart.dataTable && this.#frames.every((frame) => !frame.points) ? p.series.slice(0, 40) : [];
		const tableLook = p.look(chart.axes.category?.labelFont);
		const row = heightOf(tableLook) * 1.08;
		if (table.length) take('bottom', row * (table.length + 1));
		const tableTop = box.y + box.h;
		const used = new Set<Edge>();
		const frames = chart.earlierLayout ? this.#earlierLabels(table.length > 0, take) : this.#frames.map((frame) => ({ frame, ...this.#labels(frame, table.length > 0, used, titled) }));
		if (table.length) {
			const wide = this.#tableHead(table);
			if (box.x - outer.x < wide) take('left', wide - (box.x - outer.x));
		}
		if (!chart.earlierLayout) this.#overhangs(main, take);
		// The first and the last value reach over the ends of their axis.
		if (around && main.values && main.values.labels !== 'none') for (const edge of main.flat ? (['left', 'right'] as const) : (['top', 'bottom'] as const)) used.add(edge);
		if (around) for (const edge of used) if (!titled.has(edge)) take(edge, PLACED_GAP);
		if (chart.plotArea.place?.inner && p.placed) Object.assign(box, p.placed);
		if (p.counted || (chart.earlierLayout && p.source.graph)) Object.assign(box, { w: Math.max(5, box.w), h: Math.max(5, box.h) });
		if (box.w < 5 || box.h < 5) return;
		p.plot = { ...box };
		p.area(chart.plotArea, box);
		for (const frame of this.#frames) this.#grid(frame);
		p.data(() => {
			for (const frame of this.#frames) for (const index of frame.groups) this.#group(frame, index);
		}, box);
		for (const { frame, value, category } of frames) this.#axes(frame, value, category);
		if (table.length) this.#table(main, table, row, tableTop);
		for (const draw of drawTitles) draw();
	}
	/** Room for labels that reach over the ends of their axes. */
	#overhangs(main: Frame, take: (edge: Edge | undefined, room: number) => void): void {
		const { p, outer } = this;
		const box = this.#box;
		take('left', Math.max(0, Math.min(this.#overhang, outer.w * 0.3) - (box.x - p.frame.x)));
		// Half of the topmost label of a vertical axis, and of the last one of a horizontal axis.
		const [across, upwards] = main.flat ? [main.values, main.category] : [main.category, main.values];
		if (upwards && upwards.labels !== 'none' && !main.flat) take('top', Math.max(0, labelRise(p.look(upwards.labelFont)) - (box.y - outer.y)));
		const last = main.flat ? p.number(main.scale.max, main.values, main.percent, main.members[0]) : main.across ? this.#acrossText(main, main.across.max) : main.between ? '' : p.category(main.members[0]!, main.count - 1, main.category);
		if (across && across.labels !== 'none' && !this.#names.get(main)?.angle) take('right', Math.max(0, p.textWidth(last, p.look(across.labelFont)) / 2 - (outer.x + outer.w - box.x - box.w)));
	}
	/** The same for charts that Excel lays out with its earlier rules, which start at the edge of the chart, its title and its legend. */
	#earlierLabels(table: boolean, take: (edge: Edge | undefined, room: number) => void): { frame: Frame; value: number | undefined; category: number | undefined }[] {
		const { p } = this;
		const box = this.#box;
		const room: Record<Edge, number> = { left: plainRoom, right: plainRoom, top: plainRoom + 0.5, bottom: plainRoom };
		const used = new Set<Edge>();
		const later: (() => void)[] = [];
		const reserve = (edge: Edge | undefined, size: number): void => {
			if (edge) room[edge] = Math.max(room[edge], size);
		};
		/** Both ends of a horizontal axis. */
		const ends = (first: string, last: string, look: TextLook, percent = false, even = false): void => {
			if (even && look.counted) {
				// Bars leave the wider of both labels the same room at either end.
				const half = (Math.max(pixelWidth(first, look), pixelWidth(last, look)) / 2 + 16) / PIXELS + (percent ? look.size * 0.555 : 0);
				reserve('left', half + 1 / PIXELS);
				return reserve('right', half);
			}
			reserve('left', lastRoom(shareWidth(p.textWidth(first, look), look, percent)));
			reserve('right', lastRoom(shareWidth(p.textWidth(last, look), look, percent)));
		};
		const frames = this.#frames.map((frame) => {
			const { flat, category, values, scale, across, members, count, between } = frame;
			const place = (axis: XlsChartAxis | undefined, line: number, other: XlsChartAxis | undefined, level: boolean, numbers: (() => string[]) | undefined): number | undefined => {
				if (!axis || axis.labels === 'none') return undefined;
				let at = this.#labelLine(axis, line, other);
				// Where all values are negative the names hang from the zero line at the top, into the plot area.
				if (!numbers && at >= 0.999 && axis.labels !== 'high' && axis.labels !== 'low' && !other?.reversed && scale.max <= 0 && axis.crossesAt !== 'max' && other?.crossesAt !== 'max') at = 0.9985;
				if (frame.secondary && this.#edge(level, at) && used.has(this.#edge(level, at)!)) at = 1 - at;
				const edge = this.#edge(level, at);
				if (edge) used.add(edge);
				const look = p.look(axis.labelFont);
				if (numbers) {
					const texts = numbers();
					if (level) {
						if (edge) reserve(edge, levelRoom(look, 1) + (look.counted ? STEP : 0));
						ends(texts[0] ?? '', texts.at(-1) ?? '', look, frame.percent, flat);
					} else {
						const wide = (): number => (look.counted ? shareWidth(besideRoom(texts, look), look, frame.percent) : sideRoom(shareWidth(Math.max(0, ...texts.map((text) => p.textWidth(text, look))), look, frame.percent), look));
						if (edge) reserve(edge, wide());
						reserve('top', riseRoom(look) + (look.counted ? 1 / PIXELS : 0));
						reserve('bottom', riseRoom(look) - 0.5);
					}
				} else if (level) {
					// The labels depend on the length of the axis, and so on what stands at its ends.
					later.push(() => {
						const texts = this.#texts(frame, axis);
						const interval = axis.labelInterval && axis.labelInterval > 1 ? axis.labelInterval : undefined;
						// Leaning labels of columns and lines must leave the plot area almost half of the chart's width.
						const wide = (left: number): boolean => !between || box.w - Math.max(room.left, left) - room.right >= p.frame.w * (look.counted ? 0.43 : 0.45);
						const arrange = (turn = true, own = look) => levelNames(texts, own, (box.w - room.left - room.right) / Math.max(1, between ? count : count - 1), between, box, interval, !edge, turn && wide);
						let names = arrange();
						if (!between && look.counted) {
							const before = { ...room };
							const first = firstEnds(texts, look, box.w, room.left);
							const put = ({ left, right, upright }: Ends & { upright?: true }): void => {
								Object.assign(room, before);
								reserve('left', left);
								reserve('right', right);
								names = arrange(!upright);
							};
							put(first);
							if (names.angle) {
								const slot = (box.w - Math.max(before.left, first.narrow ? 0 : first.left) - (first.narrow ? 25 / PIXELS : first.right)) / Math.max(1, count - 1);
								put(turnedEnds(names, texts, look, box.w, slot, first));
							}
						} else if (!between) {
							// The labels at both ends count with the width of the widest one, as far as it fits between two of them.
							const wide = Math.max(0, ...(look.graph ? names.lines.flat() : texts).map((text) => p.textWidth(text, look)));
							const apart = (box.w - room.left - room.right) / Math.max(1, count - 1);
							if (names.angle === 90) {
								// Half of the lines of an upright label stand past the end of the axis.
								const drawn = (count - 1) % names.every ? 0 : names.lines[count - 1]?.length ?? 1;
								reserve('left', plainRoom + 9 + names.lines[0]!.length * heightOf(look) / 2);
								reserve('right', plainRoom + 8.5 + drawn * heightOf(look) / 2);
							} else if (names.angle) reserve('right', plainRoom + 4);
							else for (const end of ['left', 'right'] as const) reserve(end, lastRoom(look.graph ? wide : Math.min(wide, apart)));
							names = arrange();
						}
						for (let i = 0; i < 3 && (between || !look.counted) && names.angle === 45 && edge !== 'top'; i++) {
							const { every } = names;
							const before = room.left;
							reserve('left', names.left);
							names = arrange();
							// If fewer names fit beside the room their own ends need, they stand upright instead.
							if (edge && between && names.every > every) {
								room.left = before;
								names = arrange(false);
							}
						}
						// Counting pixels moves upright names that hang from the zero line further away on the whole.
						if (look.counted && between && !edge && names.angle === 90) names = arrange(false, { ...look, counted: undefined });
						this.#names.set(frame, names);
						if (edge) reserve(edge, names.room + (names.angle || !look.counted ? 0 : STEP));
						else if (names.angle) {
							// Turned names that hang from the zero line and would leave the chart: the plot area is moved up and made shorter, without its margins.
							// Below a title Excel mostly leaves upright names of one line as they are.
							const long = names.room - (names.angle === 90 ? 9 : look.counted ? 13 : 11.5);
							const tall = box.h - room.top - room.bottom;
							if ((names.angle === 45 || !p.chart.title || names.lines.some((lines) => lines.length > 1)) && room.top + (1 - at) * tall + long > (names.angle === 45 ? box.h - 5.3 : box.h * 0.9)) {
								room.top = Math.min(room.top, names.angle === 45 ? 10.5 : 5.6);
								const least = (box.h - room.top - long) / Math.max(0.05, 1 - at);
								room.bottom = least < box.h - room.top - 9 ? box.h - room.top - least : long;
							}
						}
					});
				} else {
					const names = this.#beside(frame, axis);
					this.#sideNames.set(frame, names);
					if (edge) reserve(edge, 'side' in names ? names.side : sideRoom(names.width, look));
					if ('side' in names) {
						// Upright names take from the room of the values.
						const free = names.upright && used.has('bottom') && !used.has('top');
						if (free) Object.assign(room, { top: names.above, bottom: names.below });
						reserve('top', names.above);
						reserve('bottom', names.below);
						return at;
					}
					const level = levelRoom(p.look(values?.labelFont), 1);
					/** Room at both ends, given what a label needs past the middle of its bar less some part of the space between two bars. */
					const past = (top: (slot: number) => number, bottom: (slot: number) => number): void => {
						let [above, below] = [plainRoom + 0.5, level];
						for (let i = 0; i < 8; i++) {
							const slot = Math.max(1, box.h - above - below) / Math.max(1, count);
							[above, below] = [plainRoom + 0.5 + Math.max(0, top(slot)), level + Math.max(0, bottom(slot))];
						}
						reserve('top', above);
						reserve('bottom', below);
					};
					const wide = (i: number): number => Math.max(0, ...(names.lines[i] ?? []).map((text) => p.textWidth(text, look)));
					// The lowest of the turned labels hangs below its bar, and upright ones reach over both ends.
					if (names.turned) past(() => 0, (slot) => wide(0) * Math.SQRT1_2 + 18.5 - slot * 1.1);
					if (names.upright && edge) past((slot) => wide(names.lines.length - 1) / 2 - 1.3 - slot / 2, (slot) => wide(0) / 2 + 1 - slot / 2);
				}
				return at;
			};
			const value = place(values, this.#valueLine(frame), category, flat, () => [...scale.ticks()].map((tick) => p.number(tick, values, frame.percent, members[0])));
			const hidden = table && !flat && !across;
			return { frame, value, category: hidden ? undefined : place(category, scale.at(scale.crossing), values, !flat, across && (() => [...across.ticks()].map((tick) => this.#acrossText(frame, tick)))) };
		});
		for (const settle of later) settle();
		for (const [edge, size] of Object.entries(room)) take(edge as Edge, size);
		return frames;
	}
	#texts({ count, members: [first] }: Pick<Frame, 'count' | 'members'>, axis: XlsChartAxis | undefined): string[] {
		return Array.from({ length: Math.min(count, MAX_POINTS) }, (_, i) => (i < first!.numbers.length || first!.categoryNames.length > i ? this.p.category(first!, i, axis) : ''));
	}
	/** Labels of bars, which count on one line of values below them. */
	#beside(frame: Pick<Frame, 'count' | 'members' | 'values'>, axis: XlsChartAxis): SideNames | BarNames {
		const look = this.p.look(axis.labelFont);
		const interval = axis.labelInterval && axis.labelInterval > 1 ? axis.labelInterval : undefined;
		if (look.counted) return barNames(this.#texts(frame, axis), look, frame.count, { w: this.outer.w, h: this.#box.h }, this.#valueRoom(frame.values), interval);
		const tall = this.#box.h - plainRoom - 0.5 - levelRoom(this.p.look(frame.values?.labelFont), 1);
		return sideNames(this.#texts(frame, axis), look, Math.max(1, tall) / Math.max(1, frame.count), look.graph ? this.p.frame : this.#box, interval);
	}
	/** Room for the values below the bars. */
	#valueRoom(values: XlsChartAxis | undefined): number {
		return values && values.labels !== 'none' ? levelRoom(this.p.look(values.labelFont), 1) + STEP : plainRoom;
	}
	/** Length of a value axis before its labels are known, by which Excel chooses its step. */
	#lengthOf(flat: boolean, points: boolean, side: XlsChartAxis | undefined, bottom: XlsChartAxis | undefined, frame: Pick<Frame, 'count' | 'members' | 'values'>): number {
		const { p, outer } = this;
		const shown = (axis: XlsChartAxis | undefined): boolean => axis !== undefined && axis.labels !== 'none';
		if (!flat && !points) return outer.h + this.spare - (shown(side) ? riseRoom(p.look(side!.labelFont)) : plainRoom) - (shown(bottom) ? levelRoom(p.look(bottom!.labelFont), 1) : plainRoom);
		const beside = !shown(side) ? plainRoom : sideRoom(points ? p.look(side!.labelFont).size * 1.2 : this.#beside(frame, side!).width, p.look(side!.labelFont));
		return outer.w - beside - plainRoom - 6.5;
	}
	/** Space for the labels of both axes, and the lines they stand on. */
	#labels(frame: Frame, table: boolean, used: Set<Edge>, titled: ReadonlySet<Edge>): { value: number | undefined; category: number | undefined } {
		const { p } = this;
		const { flat, category, values, scale, across } = frame;
		const box = this.#box;
		const reserve = (edge: Edge | undefined, extent: { width: number } | { lines: number }, look: TextLook): void => {
			if (!edge) return;
			const room = labelRoom(look, 'width' in extent ? { width: Math.min(extent.width, this.outer.w * 0.4) } : extent, titled.has(edge));
			used.add(edge);
			if (edge === 'left') box.x += room;
			if (edge === 'top') box.y += room;
			if (edge === 'left' || edge === 'right') box.w -= room;
			else box.h -= room;
		};
		const widest = (texts: Iterable<string>, look: TextLook): number => {
			let most = 0;
			for (const text of texts) most = Math.max(most, p.textWidth(text, look));
			return most;
		};
		const place = (axis: XlsChartAxis | undefined, line: number, other: XlsChartAxis | undefined, turned: boolean, texts: () => Iterable<string>): number | undefined => {
			if (!axis || axis.labels === 'none') return undefined;
			let at = this.#labelLine(axis, line, other);
			// Two axes with labels on one edge would cover each other.
			if (frame.secondary && this.#edge(turned, at) && used.has(this.#edge(turned, at)!)) at = 1 - at;
			const look = p.look(axis.labelFont);
			const edge = this.#edge(turned, at);
			if (!turned) reserve(edge, { width: widest(texts(), look) }, look);
			else if (axis !== category || across) reserve(edge, { lines: 1 }, look);
			else {
				const names = this.#arrange(frame, category!, look);
				this.#names.set(frame, names);
				const long = Math.max(0, ...names.lines.map(([text = '']) => p.textWidth(text, look)));
				const height = heightOf(look);
				const tall = Math.min(this.outer.h * 0.4, names.angle === 45 ? (long + height) * Math.SQRT1_2 : names.angle ? long : height * Math.max(1, ...names.lines.map((lines) => lines.length)));
				reserve(edge, { lines: tall / height }, look);
				// The first of the turned labels starts within the chart.
				const first = p.textWidth(names.lines[0]?.[0] ?? '', look);
				if (names.angle === 45 && edge === 'bottom') this.#overhang = Math.max(this.#overhang, (first + height) * Math.SQRT1_2 + 3.7 - this.#slot(frame) / 2);
			}
			return at;
		};
		const value = place(values, this.#valueLine(frame), category, flat, () => [...scale.ticks()].map((tick) => p.number(tick, values, frame.percent, frame.members[0])));
		const names = (): string[] =>
			across ? [...across.ticks()].map((tick) => this.#acrossText(frame, tick)) : Array.from({ length: Math.min(frame.count, MAX_POINTS) }, (_, i) => p.category(frame.members[0]!, i, category));
		const hidden = table && !flat && !across;
		return { value, category: hidden ? undefined : place(category, scale.at(scale.crossing), values, !flat, names) };
	}
	/** Labels of categories below their axis: on several lines, turned, or some left out, as far as they need it. */
	#arrange(frame: Frame, axis: XlsChartAxis, look: TextLook): Names {
		const { p } = this;
		const slot = this.#slot(frame);
		const texts = this.#texts(frame, axis);
		const fixed = axis.labelInterval && axis.labelInterval > 1 ? axis.labelInterval : undefined;
		const own = slot * (fixed ?? 1);
		const lines = texts.map((text, i) => (i % (fixed ?? 1) ? [] : wrap(text, own, look)));
		if (lines.every((item): item is string[] => item !== undefined)) return { angle: 0, every: fixed ?? 1, lines };
		const height = heightOf(look);
		const [leaning, upright] = [height * Math.SQRT2, height].map((need) => fixed ?? Math.max(1, Math.ceil(need / slot - 0.02))) as [number, number];
		const angle = fixed ? (height * Math.SQRT2 > own ? 90 : 45) : leaning > upright ? 90 : 45;
		const every = Math.min(leaning, upright);
		const long = this.outer.h * 0.4 * (angle === 45 ? Math.SQRT2 : 1) - (angle === 45 ? height : 0);
		return { angle, every, lines: texts.map((text) => [p.clip(text, long, look)]) };
	}
	#acrossText({ category, members }: Frame, tick: number): string {
		const { format, formatOf } = this.p.source;
		return format(tick, category?.numFmt ?? formatOf(members[0]?.categories));
	}

	// --- axes -------------------------------------------------------------------

	#segment(from: Point, to: Point, stroke: Stroke): void {
		this.p.canvas.polyline([from, to], stroke);
	}
	#grid(frame: Frame): void {
		const { p } = this;
		const { category, values, scale, across, count } = frame;
		const major = (axis: XlsChartAxis): Stroke => p.stroke(axis.majorGridlineFormat, HAIRLINE) ?? HAIRLINE;
		const minor = (axis: XlsChartAxis): Stroke => p.stroke(axis.minorGridlineFormat, HAIRLINE) ?? HAIRLINE;
		const level = (at: number, stroke: Stroke): void => this.#segment(this.#spot(frame, 0, at), this.#spot(frame, 1, at), stroke);
		const upright = (at: number, stroke: Stroke): void => this.#segment(this.#spot(frame, at, 0), this.#spot(frame, at, 1), stroke);
		if (values?.minorGridlines) for (const tick of scale.ticks(scale.minorStep)) level(scale.at(tick), minor(values));
		if (values?.majorGridlines) for (const tick of scale.ticks()) level(scale.at(tick), major(values));
		if (!category) return;
		if (across) {
			if (category.minorGridlines) for (const tick of across.ticks(across.minorStep)) upright(across.at(tick), minor(category));
			if (category.majorGridlines) for (const tick of across.ticks()) upright(across.at(tick), major(category));
			return;
		}
		const parts = Math.max(1, frame.between ? count : count - 1);
		const every = Math.max(1, category.tickInterval ?? 1);
		if (category.minorGridlines) for (let i = 0; i < parts; i += every) upright(this.#fromStart(frame, (i + every / 2) / parts), minor(category));
		if (category.majorGridlines) for (let i = 0; i <= parts; i += every) upright(this.#fromStart(frame, i / parts), major(category));
	}
	#fromStart(frame: Frame, share: number): number {
		const at = Math.min(1, share);
		return this.#turned(frame) ? 1 - at : at;
	}
	/** Axis lines, tick marks and labels, on top of the data. */
	#axes(frame: Frame, valueLabels: number | undefined, categoryLabels: number | undefined): void {
		const { p } = this;
		const { canvas } = p;
		const { flat, category, values, scale, across, count } = frame;
		const size = p.size;
		/** A tick mark across an axis; outside is towards the edge the axis is near. */
		const lineOf = (axis: XlsChartAxis | undefined): Stroke | undefined => (axis?.line ? p.stroke(axis.lineFormat, HAIRLINE) : undefined);
		let pen: Stroke | undefined;
		const tick = (at: Point, upright: boolean, outward: number, style: XlsChartAxis['majorTicks'], length: number): void => {
			if (style === 'none' || !pen) return;
			const out = style === 'inside' ? 0 : length * outward;
			const back = style === 'outside' ? 0 : -length * outward;
			this.#segment(upright ? [at[0], at[1] + back] : [at[0] + back, at[1]], upright ? [at[0], at[1] + out] : [at[0] + out, at[1]], pen);
		};
		const text = (value: string, axis: XlsChartAxis, at: Point, line: number, turned: boolean): void => {
			const look = p.look(axis.labelFont);
			// `turned`: the axis is horizontal, so its labels lie below or above it.
			if (turned) canvas.text(value, at[0], line >= 0.999 ? at[1] - heightOf(look) * 0.71 : at[1] + labelBase(look), { ...look, align: 'center' });
			else canvas.text(value, line >= 0.999 ? at[0] + labelGap(look) : at[0] - labelGap(look), at[1] + look.size * 0.35, { ...look, align: line >= 0.999 ? 'left' : 'right' });
		};
		if (category) {
			const line = scale.at(scale.crossing);
			const out = (line >= 0.999 ? -1 : 1) * (flat ? -1 : 1);
			pen = lineOf(category);
			if (pen) this.#segment(this.#spot(frame, 0, line), this.#spot(frame, 1, line), pen);
			if (across) {
				if (category.minorTicks !== 'none') for (const step of across.ticks(across.minorStep)) tick(this.#spot(frame, across.at(step), line), true, out, category.minorTicks, 2);
				for (const step of across.ticks()) {
					tick(this.#spot(frame, across.at(step), line), true, out, category.majorTicks, TICK);
					if (categoryLabels !== undefined) text(this.#acrossText(frame, step), category, this.#spot(frame, across.at(step), categoryLabels), categoryLabels, true);
				}
			} else {
				const parts = Math.max(1, frame.between ? count : count - 1);
				const marks = Math.max(1, category.tickInterval ?? 1, Math.floor(parts / 400));
				for (let i = 0; i <= parts; i += marks) {
					tick(this.#spot(frame, this.#fromStart(frame, i / parts), line), !flat, out, category.majorTicks, TICK);
					if (i < parts) tick(this.#spot(frame, this.#fromStart(frame, (i + marks / 2) / parts), line), !flat, out, category.minorTicks, 2);
				}
				if (categoryLabels !== undefined) this.#categoryLabels(frame, category, categoryLabels, text);
			}
		}
		if (!values) return;
		const line = this.#valueLine(frame);
		const out = (line >= 0.999 ? 1 : -1) * (flat ? -1 : 1);
		pen = lineOf(values);
		if (pen) this.#segment(this.#spot(frame, line, 0), this.#spot(frame, line, 1), pen);
		if (values.minorTicks !== 'none') for (const step of scale.ticks(scale.minorStep)) tick(this.#spot(frame, line, scale.at(step)), flat, out, values.minorTicks, 2);
		for (const step of scale.ticks()) {
			tick(this.#spot(frame, line, scale.at(step)), flat, out, values.majorTicks, TICK);
			if (valueLabels !== undefined) text(p.number(step, values, frame.percent, frame.members[0]), values, this.#spot(frame, valueLabels, scale.at(step)), valueLabels, flat);
		}
	}
	#categoryLabels(frame: Frame, axis: XlsChartAxis, line: number, text: (value: string, axis: XlsChartAxis, at: Point, line: number, turned: boolean) => void): void {
		const { p } = this;
		const { flat } = frame;
		const look = p.look(axis.labelFont);
		const height = heightOf(look);
		if (!flat) {
			const { angle, every, lines } = this.#names.get(frame) ?? this.#arrange(frame, axis, look);
			lines.forEach((parts, i) => {
				if (i % every) return;
				const [x, y] = this.#spot(frame, this.#share(frame, i + 1), line);
				const above = line >= 0.999;
				if (!angle) parts.forEach((part, n) => text(part, axis, [x, above ? y - (parts.length - 1 - n) * height : y + n * height], line, true));
				// Turned labels end at their category below the axis, and start there above it.
				else if (parts.length > 1) parts.forEach((part, n) => p.canvas.text(part, x + look.size * 0.35 + (n - (parts.length - 1) / 2) * height, above ? y - height * 0.5 - this.#half(parts, part, look) : y + height * 0.5 + this.#half(parts, part, look), { ...look, align: above ? 'left' : 'right', angle }));
				else p.canvas.text(parts[0] ?? '', x + (angle === 90 ? look.size * 0.35 : look.size * 0.25), above ? y - height * 0.5 : y + height * (angle === 90 ? 0.5 : 0.75), { ...look, align: above ? 'left' : 'right', angle });
			});
			return;
		}
		const own = this.#sideNames.get(frame);
		if (own) {
			for (let i = 0; i < own.lines.length; i += own.every) {
				const [parts, at] = [own.lines[i]!, this.#spot(frame, this.#share(frame, i + 1), line)];
				// Lines of one label stand under each other's middle.
				if (own.upright) parts.forEach((part, n) => part && p.canvas.text(part, at[0] + (line >= 0.999 ? 1 : -1) * (height * 0.65 + (line >= 0.999 ? n : parts.length - 1 - n) * height) + look.size * 0.35, at[1], { ...look, align: 'center', angle: 90 }));
				else if (own.turned && parts[0]) p.canvas.text(parts[0], at[0] - height * 0.75, at[1] + height * 0.3, { ...look, align: 'right', angle: 45 });
				else parts.forEach((part, n) => part && text(part, axis, [at[0] + (line >= 0.999 ? 1 : -1) * this.#half(parts, part, look), at[1] + (n - (parts.length - 1) / 2) * height], line, false));
			}
			return;
		}
		const slot = this.#slot(frame);
		const every = Math.max(axis.labelInterval && axis.labelInterval > 1 ? axis.labelInterval : 1, Math.ceil(height / slot - 0.02));
		for (let i = 0; i < Math.min(frame.count, MAX_POINTS); i += every) {
			const label = p.category(frame.members[0]!, i, axis);
			if (label) text(p.clip(label, this.outer.w * 0.4, look), axis, this.#spot(frame, this.#share(frame, i + 1), line), line, false);
		}
	}
	/** How far a line lies in from the edge of the widest one. */
	#half(parts: readonly string[], part: string, look: TextLook): number {
		return (Math.max(...parts.map((item) => this.p.textWidth(item, look))) - this.p.textWidth(part, look)) / 2;
	}
	#tableHead(rows: readonly Drawn[]): number {
		const look = this.p.look(this.p.chart.axes.category?.labelFont);
		return Math.min(this.outer.w * 0.35, Math.max(...rows.map((series) => this.p.textWidth(series.title, look))) + heightOf(look) + 7.5);
	}
	/** Values of all series below the plot area, one column under each category. */
	#table(frame: Frame, rows: readonly Drawn[], height: number, start: number): void {
		const { p } = this;
		const { canvas } = p;
		const look = p.look(p.chart.axes.category?.labelFont);
		const { size } = look;
		const { horizontalBorders, verticalBorders, outline, legendKeys } = p.chart.dataTable!;
		const box = this.#box;
		const columns = Math.min(frame.count, 500);
		const wide = box.w / columns;
		const left = Math.max(p.frame.x, box.x - this.#tableHead(rows));
		const end = start + height * (rows.length + 1);
		const line = (a: Point, b: Point): void => this.#segment(a, b, THIN);
		const baseline = (row: number): number => start + height * (row + 0.5) + size * 0.35;
		const columnOf = (i: number): number => box.x + (this.#turned(frame) && !frame.flat ? columns - 1 - i : i) * wide;
		for (let i = 0; i < columns; i++)
			canvas.text(p.clip(p.category(frame.members[0]!, i, frame.category), wide, look), columnOf(i) + wide / 2, baseline(0), { ...look, align: 'center' });
		rows.forEach((series, r) => {
			const line = p.isLine(series);
			const sample = keyWidth(look, line);
			const key = legendKeys ? Math.min(sample, size) + size * 0.3 : 0;
			if (legendKeys) p.key(series, left + size * 0.2, start + height * (r + 1.5), Math.min(sample, size));
			canvas.text(p.clip(series.title, box.x - left - key - size * 0.4, look), left + key + size * 0.3, baseline(r + 1), look);
			series.numbers.slice(0, columns).forEach((value, i) => {
				if (value === undefined) return;
				const text = p.source.format(value, p.source.formatOf(series.values));
				canvas.text(p.clip(text, wide, look), columnOf(i) + wide / 2, baseline(r + 1), { ...look, align: 'center' });
			});
		});
		if (horizontalBorders) for (let r = 1; r <= rows.length; r++) line([left, start + height * r], [box.x + box.w, start + height * r]);
		if (verticalBorders) for (let i = 0; i < columns; i++) line([box.x + wide * i, start], [box.x + wide * i, end]);
		if (!outline) return;
		line([left, start + height], [left, end]);
		line([left, end], [box.x + box.w, end]);
		line([box.x + box.w, start], [box.x + box.w, end]);
		line([box.x, start], [box.x + box.w, start]);
		line([box.x, start], [box.x, start + height]);
		line([left, start + height], [box.x, start + height]);
	}

	// --- data -------------------------------------------------------------------

	#group(frame: Frame, index: number): void {
		const { p } = this;
		const group = p.chart.groups[index]!;
		const members = frame.members.filter((series) => series.group === index);
		if (group.type === 'scatter') for (const series of members) this.#scatter(frame, series);
		else if (group.type === 'bubble') this.#bubbles(frame, members, group);
		else {
			const stacked = stackSeries(members, group.grouping);
			if (group.type === 'column' || group.type === 'bar') this.#bars(frame, stacked, group);
			else if (group.type === 'area') this.#areas(frame, stacked, group);
			else this.#lines(frame, stacked, group);
		}
		for (const series of members) this.#trends(frame, series);
	}
	#bars(frame: Frame, stacked: readonly Stacked[], group: XlsChartGroup): void {
		const { p } = this;
		const { flat, scale } = frame;
		const slot = this.#slot(frame);
		const pile = group.grouping !== 'standard';
		const overlap = Math.max(-1, Math.min(1, (group.overlap ?? 0) / 100));
		const lanes = stacked.length;
		const thick = slot / (lanes - (lanes - 1) * overlap + (group.gap ?? 150) / 100);
		const spread = thick * (lanes - (lanes - 1) * overlap);
		const vary = group.varyColors && lanes === 1;
		const middles: number[][] = [];
		stacked.forEach(({ series, from, to }, lane) => {
			middles.push([]);
			to.forEach((end, i) => {
				const centre = flat ? this.#point(frame, i + 1, 0)[1] : this.#point(frame, i + 1, 0)[0];
				const offset = -spread / 2 + (lane + 0.5) * thick - lane * thick * overlap;
				const middle = centre + (this.#turned(frame) !== flat ? -offset : offset);
				middles[lane]!.push(middle);
				if (end === undefined) return;
				const [a, b] = [this.#along(frame, pile ? from[i]! : scale.crossing), this.#along(frame, end)];
				const fill = p.pointFill(series, i, vary);
				const edge = p.edge(series, i);
				if (flat) p.canvas.rect(Math.min(a, b), middle - thick / 2, Math.abs(a - b), thick, fill, edge);
				else p.canvas.rect(middle - thick / 2, Math.min(a, b), thick, Math.abs(a - b), fill, edge);
				this.#errors(frame, series, i, middle, end);
				const forward = flat ? b >= a : b <= a;
				const [outside, inside]: [Side, Side] = flat ? (forward ? ['right', 'left'] : ['left', 'right']) : forward ? ['above', 'below'] : ['below', 'above'];
				const wanted = p.labelsOf(series, i)?.position;
				const position = wanted && ['outsideEnd', 'insideEnd', 'center', 'insideBase'].includes(wanted) ? wanted : pile ? 'center' : 'outsideEnd';
				const at = position === 'center' ? (a + b) / 2 : position === 'insideBase' ? a : b;
				const side = position === 'center' ? 'center' : position === 'insideEnd' ? inside : outside;
				p.label(series, i, flat ? [at, middle] : [middle, at], side);
			});
		});
		const line = pile && group.seriesLines && p.stroke(group.seriesLines.line, THIN);
		if (!line) return;
		stacked.forEach(({ to }, lane) => {
			for (let i = 0; i + 1 < to.length; i++) {
				if (to[i] === undefined || to[i + 1] === undefined) continue;
				const [a, b] = [middles[lane]![i]!, middles[lane]![i + 1]!];
				const step = (thick / 2) * Math.sign(b - a);
				const [u, v] = [this.#along(frame, to[i]!), this.#along(frame, to[i + 1]!)];
				if (flat) this.#segment([u, a + step], [v, b - step], line);
				else this.#segment([a + step, u], [b - step, v], line);
			}
		});
	}
	#along({ flat, scale }: Frame, value: number): number {
		const { x, y, w, h } = this.#box;
		return flat ? x + scale.at(value) * w : y + h - scale.at(value) * h;
	}
	/** Error bars of one point; `middle` is its position on the category axis in the picture. */
	#errors(frame: Frame, series: Drawn, i: number, middle: number, end: number): void {
		const { up, across } = this.#extras.get(series)!;
		const cap = this.p.size * 0.3;
		const draw = (bars: { cap: boolean; line?: Drawn['line'] } | undefined, a: Point, b: Point, upright: boolean): void => {
			const stroke = this.p.stroke(bars?.line, { rgb: '000000', width: 0.75 });
			if (!bars || !stroke) return;
			this.#segment(a, b, stroke);
			if (bars.cap) for (const [x, y] of [a, b]) this.#segment(upright ? [x - cap, y] : [x, y - cap], upright ? [x + cap, y] : [x, y + cap], stroke);
		};
		const range = up?.[i];
		if (range) {
			const lift = end - (series.numbers[i] ?? 0);
			const [a, b] = [this.#along(frame, range[0] + lift), this.#along(frame, range[1] + lift)];
			draw(series.errorBars?.y, frame.flat ? [a, middle] : [middle, a], frame.flat ? [b, middle] : [middle, b], !frame.flat);
		}
		const level = across?.[i];
		if (level && frame.across) draw(series.errorBars?.x, this.#point(frame, level[0], end), this.#point(frame, level[1], end), false);
	}
	#trends(frame: Frame, series: Drawn): void {
		const { p } = this;
		for (const { curve, index } of this.#extras.get(series)!.trends) {
			const trend = series.trendlines![index]!;
			const stroke = p.stroke(trend.line, { rgb: '000000', width: 1.5 });
			const steps = 80;
			const path: readonly (readonly [number, number | undefined])[] =
				curve.corners ?? Array.from({ length: steps + 1 }, (_, i): [number, number | undefined] => {
					const x = curve.from + ((curve.to - curve.from) * i) / steps;
					return [x, curve.at(x)];
				});
			const parts: Point[][] = [[]];
			for (const [x, value] of path) {
				if (value !== undefined && frame.scale.holds(value) && (!frame.across || frame.across.holds(x))) parts.at(-1)!.push(this.#point(frame, x, value));
				else if (parts.at(-1)!.length) parts.push([]);
			}
			if (stroke) for (const part of parts) p.canvas.polyline(part, stroke);
			const lines = [...(trend.showEquation && curve.equation ? [curve.equation] : []), ...(trend.showRSquared && curve.rSquared !== undefined ? [`R\u00b2 = ${Number(curve.rSquared.toFixed(4))}`] : [])];
			const last = parts.filter((part) => part.length).at(-1)?.at(-1);
			if (lines.length && last) p.note(lines, last, 'above', p.look(undefined));
		}
	}
	/** Labels and error bars of points on a line. */
	#marks(frame: Frame, series: Drawn, points: readonly (Point | undefined)[], ends: readonly (number | undefined)[], across?: readonly (number | undefined)[], bubbles?: readonly (number | undefined)[]): void {
		points.forEach((point, i) => {
			if (!point) return;
			this.#errors(frame, series, i, point[0], ends[i]!);
			const side = sideOf(this.p.labelsOf(series, i)?.position);
			this.p.label(series, i, point, side, { across: across?.[i], bubble: bubbles?.[i] });
		});
	}
	#lines(frame: Frame, stacked: readonly Stacked[], group: XlsChartGroup): void {
		const { p } = this;
		const count = Math.max(0, ...stacked.map(({ to }) => to.length));
		const spans = Array.from({ length: count }, (_, i) => reachOf(stacked.map(({ to }) => to[i])));
		this.#dropLines(frame, group, spans);
		const line = group.highLowLines && p.stroke(group.highLowLines.line, { rgb: '000000', width: 0.75 });
		if (line) spans.forEach(([low, high], i) => high > low && this.#segment(this.#point(frame, i + 1, low), this.#point(frame, i + 1, high), line));
		const bars = group.upDownBars;
		const [first, last] = [stacked[0]?.to, stacked.at(-1)?.to];
		if (bars && stacked.length > 1) {
			const thick = this.#slot(frame) / (1 + bars.gap / 100);
			for (let i = 0; i < count; i++) {
				const [open, close] = [first![i], last![i]];
				if (open === undefined || close === undefined) continue;
				const { fill, line: edge } = close >= open ? bars.up : bars.down;
				const [x, top] = this.#point(frame, i + 1, Math.max(open, close));
				const bottom = this.#along(frame, Math.min(open, close));
				p.canvas.rect(x - thick / 2, Math.min(top, bottom), thick, Math.abs(bottom - top), p.fill(fill, close >= open ? 'FFFFFF' : '000000'), p.stroke(edge, THIN));
			}
		}
		for (const { series, to } of stacked) {
			const points = to.map((end, i): Point | undefined => (end === undefined ? undefined : this.#point(frame, i + 1, end)));
			this.#path(series, points);
			this.#marks(frame, series, points, to);
		}
	}
	#dropLines(frame: Frame, group: XlsChartGroup, spans: readonly (readonly [number, number])[]): void {
		const line = group.dropLines && this.p.stroke(group.dropLines.line, { rgb: '000000', width: 0.75 });
		if (!line) return;
		spans.forEach(([, high], i) => Number.isFinite(high) && this.#segment(this.#point(frame, i + 1, high), this.#point(frame, i + 1, frame.scale.crossing), line));
	}
	#areas(frame: Frame, stacked: readonly Stacked[], group: XlsChartGroup): void {
		const { p } = this;
		const { scale } = frame;
		// Without stacking the first series lies behind the others.
		for (const { series, from, to } of stacked) {
			const base = (i: number): number => (group.grouping === 'standard' ? scale.crossing : from[i]!);
			const upper = to.map((end, i): Point => this.#point(frame, i + 1, end ?? base(i)));
			const lower = to.map((_, i): Point => this.#point(frame, i + 1, base(i))).reverse();
			p.canvas.polygon([...upper, ...lower], p.pointFill(series, -1, false), p.edge(series));
			to.forEach((end, i) => {
				if (end === undefined) return;
				const [x, y] = upper[i]!;
				this.#errors(frame, series, i, x, end);
				p.label(series, i, [x, (y + lower[to.length - 1 - i]![1]) / 2], 'center');
			});
		}
		const count = Math.max(0, ...stacked.map(({ to }) => to.length));
		this.#dropLines(frame, group, Array.from({ length: count }, (_, i) => reachOf(stacked.map(({ to }) => to[i]))));
	}
	/** A line with its markers; missing points leave a gap or are bridged. */
	#path(series: Drawn, points: readonly (Point | undefined)[]): void {
		const { p } = this;
		const stroke = p.lineOf(series);
		const parts: Point[][] = [[]];
		for (const point of points) {
			if (point) parts.at(-1)!.push(point);
			else if (p.chart.emptyCells === 'gap') parts.push([]);
		}
		if (stroke) for (const part of parts) p.canvas.polyline(series.smooth ? smoothed(part) : part, stroke);
		points.forEach((point, i) => {
			if (point) p.marker(series, series.formats.get(i)?.marker ?? series.marker, point[0], point[1], series.formats.get(i)?.markerEffects);
		});
	}
	#positions(frame: Frame, series: Drawn): (Point | undefined)[] {
		const { xs } = this.#extras.get(series)!;
		return series.numbers.map((y, i) => (xs[i] === undefined || y === undefined ? undefined : this.#point(frame, xs[i]!, y)));
	}
	#scatter(frame: Frame, series: Drawn): void {
		const points = this.#positions(frame, series);
		this.#path(series, points);
		this.#marks(frame, series, points, series.numbers, this.#extras.get(series)!.xs);
	}
	#bubbles(frame: Frame, members: readonly Drawn[], group: XlsChartGroup): void {
		const { p } = this;
		const sizes = members.map((series) => p.source.values(series.bubbleSizes).slice(0, MAX_POINTS).map(numberOf));
		const [, largest] = reachOf(sizes.flat().map((value) => (value === undefined ? undefined : Math.abs(value))));
		const full = (Math.min(this.#box.w, this.#box.h) * 0.125 * (group.bubbleScale ?? 100)) / 100;
		const vary = group.varyColors && members.length === 1;
		members.forEach((series, n) => {
			const points = this.#positions(frame, series);
			points.forEach((point, i) => {
				const value = sizes[n]![i] ?? (sizes[n]!.length ? 0 : 1);
				if (!point || !value || (value < 0 && !group.negativeBubbles)) return;
				const share = Number.isFinite(largest) && largest > 0 ? Math.abs(value) / largest : 1;
				const r = full * (group.bubbleSizeIs === 'width' ? share : Math.sqrt(share));
				// Bubbles for negative sizes are hollow.
				const fill = value < 0 ? 'FFFFFF' : p.pointFill(series, i, vary);
				p.canvas.ellipse(point[0], point[1], r, r, fill, p.edge(series, i));
				if (series.bubble3d && fill) p.canvas.ellipse(point[0] - r * 0.35, point[1] - r * 0.35, r * 0.22, r * 0.22, 'FFFFFF');
			});
			this.#marks(frame, series, points, series.numbers, this.#extras.get(series)!.xs, sizes[n]);
		});
	}
}

export const sideOf = (position: XlsLabelPosition | undefined): Side =>
	position === 'above' || position === 'below' || position === 'left' || position === 'center' ? position : 'right';

/** Draw the axes and all groups that use them into `box`; `spare` is the height a legend took from it. */
/** Room that Excel leaves around the labels inside a plot area that was placed with them. */
export const PLACED_GAP = 6.2;

export function drawPlotArea(painter: ChartPainter, box: Box, spare?: number): void {
	new PlotArea(painter, box, spare).draw();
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
