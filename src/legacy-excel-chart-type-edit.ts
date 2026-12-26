/**
 * Chart types: gives groups of series another type, combines types, adds and
 * removes the secondary axes and the 3-D view, and keeps the axes fitting.
 *
 * @module legacy-excel-chart-type-edit
 */
import {
	ChartEditor,
	check,
	drop,
	flag,
	GROUP_ORDER,
	integer,
	PIES,
	position,
	positionNode,
	put,
	type XlsChartFillInput,
	type XlsChartLineInput,
	type XlsChartSeriesInput,
	type XlsChartSeriesPatch,
} from './legacy-excel-chart-edit.js';
import {
	AXIS_TARGETS,
	chartGroups,
	dataSeries,
	groupRecord,
	groupType,
	SPLITS,
	surfaceNodes,
	type XlsChartGrouping,
	type XlsChartSplit,
	type XlsChartType,
	type XlsChartView3d,
} from './legacy-excel-chart-read.js';
import {
	CH,
	field,
	find,
	findAll,
	node,
	setField,
	textTarget,
	type ChartNode,
} from './legacy-excel-chart-records.js';
import { ByteWriter, refuse, viewOf } from './legacy-excel-stream-model.js';
import { isViewExtension, putViewExtension, readViewExtension } from './legacy-excel-chart-view-extension.js';

/** Chart types that can be created. `stock` is a line chart with high-low lines and is read as one. */
export type XlsNewChartType = XlsChartType | 'stock';

export type XlsChartView3dPatch = {
	/** `null` makes the axes right-angled, or the height automatic. */
	[K in keyof XlsChartView3d]?: XlsChartView3d[K] | (K extends 'perspective' | 'height' ? null : never);
};

export interface XlsChartGroupPatch {
	/** Any type. Series of another type stay as they are in a chart of several groups. */
	type?: XlsChartType;
	grouping?: XlsChartGrouping;
	overlap?: number;
	gap?: number;
	firstSliceAngle?: number;
	holeSize?: number;
	varyColors?: boolean;
	/** Whether the lines are drawn, or their format. */
	dropLines?: boolean | XlsChartLineInput;
	highLowLines?: boolean | XlsChartLineInput;
	seriesLines?: boolean | XlsChartLineInput;
	upDownBars?:
		| boolean
		| null
		| {
				gap?: number;
				up?: { fill?: XlsChartFillInput; line?: XlsChartLineInput };
				down?: { fill?: XlsChartFillInput; line?: XlsChartLineInput };
		  };
	/** `null` makes the chart flat; `{}` gives it Excel's usual view. */
	view3d?: XlsChartView3dPatch | null;
	bubbleScale?: number;
	bubbleSizeIs?: 'area' | 'width';
	negativeBubbles?: boolean;
	wireframe?: boolean;
	categoryLabels?: boolean;
	split?: XlsChartSplit;
	secondSize?: number;
}

/** Where a series is drawn. A series with a type or axes of its own makes a combined chart. */
export interface XlsChartSeriesPlace {
	type?: XlsChartType;
	/** Whether the series uses the secondary axes. */
	secondary?: boolean;
}

type Layout = 'none' | 'category' | 'radar' | 'values' | 'depth';

const FLAT_ONLY: readonly XlsChartType[] = [
	'doughnut',
	'scatter',
	'bubble',
	'radar',
	'filledRadar',
	'pieOfPie',
	'barOfPie',
];
/** Types Excel cannot show the data of a pivot table in. */
const UNPIVOTED: readonly XlsChartType[] = ['scatter', 'bubble'];
const STACKABLE: readonly XlsChartType[] = ['column', 'bar', 'line', 'area'];
/** Drawing order of combined types, from back to front. */
const RANK: readonly XlsChartType[] = [
	'filledRadar',
	'area',
	'column',
	'bar',
	'pie',
	'doughnut',
	'pieOfPie',
	'barOfPie',
	'radar',
	'line',
	'scatter',
];
const words = (...values: number[]): ByteWriter => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value & 0xffff);
	return out;
};
const isBar = (type: XlsChartType): boolean => type === 'column' || type === 'bar';

/** Record of a chart type with the settings Excel starts with. */
export function kindRecord(type: XlsChartType, grouping: XlsChartGrouping = 'standard'): ChartNode {
	const stacked = position(['standard', 'stacked', 'percent'], grouping);
	check(!stacked || STACKABLE.includes(type), 'grouping-not-supported');
	const stack = [0, 1, 3][stacked]!;
	switch (type) {
		case 'column':
		case 'bar':
			return node(CH.bar, words(stacked ? -100 : 0, 150, (type === 'bar' ? 1 : 0) | (stack << 1)));
		case 'line':
			return node(CH.line, words(stack));
		case 'area':
			return node(CH.area, words(stack));
		case 'pie':
		case 'doughnut':
			return node(CH.pie, words(0, type === 'pie' ? 0 : 50, 0));
		case 'scatter':
			return node(CH.scatter, words(100, 1, 0));
		case 'bubble':
			return node(CH.scatter, words(100, 1, 1));
		case 'radar':
			return node(CH.radar, words(1, 0));
		case 'filledRadar':
			return node(CH.radarArea, words(1, 0));
		case 'surface':
			return node(CH.surface, words(3));
		case 'pieOfPie':
		case 'barOfPie': {
			const out = new ByteWriter().u8(type === 'pieOfPie' ? 1 : 2).u8(1);
			for (const value of [0, 0, 0, 75, 150]) out.u16(value);
			return node(CH.barOfPie, out.f64(0).u16(0));
		}
		default:
			return refuse('chart-type-not-supported');
	}
}

function layoutOf(type: XlsChartType, grouping: XlsChartGrouping, view: ChartNode | undefined): Layout {
	if (PIES.includes(type)) return 'none';
	if (type === 'scatter' || type === 'bubble') return 'values';
	if (type === 'radar' || type === 'filledRadar') return 'radar';
	if (type === 'surface') return 'depth';
	if (!view) return 'category';
	if (type === 'line') return 'depth';
	const along = type === 'area' || (type === 'column' && !(field(view, 12) & 2));
	return along && grouping === 'standard' ? 'depth' : 'category';
}

const valueRange = (flags: number): ChartNode =>
	node(CH.valueRange, new ByteWriter().bytes(new Uint8Array(40)).u16(flags));

export class ChartTypeEditor extends ChartEditor {
	#group(index: number): ChartNode {
		return chartGroups(this.body)[index]?.node ?? refuse('chart-group-not-found');
	}
	#kind(group: ChartNode): { type: XlsChartType; grouping: XlsChartGrouping } {
		return groupType(group) ?? refuse('chart-layout-not-supported');
	}
	#members(): Map<ChartNode, ChartNode> {
		const groups = chartGroups(this.body);
		return new Map(
			dataSeries(this.body).map((item) => {
				const group = groups[field(find(item.children, CH.seriesToGroup), 0)];
				return [item, group?.node ?? refuse('chart-layout-not-supported')];
			}),
		);
	}

	// --- groups ---------------------------------------------------------------

	setGroup(index: number, patch: XlsChartGroupPatch): void {
		const group = this.#group(index);
		const old = this.#kind(group);
		const type = patch.type ?? old.type;
		if (type !== old.type && UNPIVOTED.includes(type)) this.ownData();
		const grouping = patch.grouping ?? (patch.type === undefined ? old.grouping : 'standard');
		if (type !== old.type || patch.view3d !== undefined || grouping !== old.grouping)
			this.#convert(group, type, grouping, patch.view3d);
		this.#settings(group, type, patch);
		const members = this.#members();
		if (type !== old.type && members.size) this.#relink(members);
	}

	/** Give every series of the chart one type. */
	setType(type: XlsChartType, grouping: XlsChartGrouping = 'standard'): void {
		const group = this.#group(0);
		const members = this.#members();
		for (const item of members.keys()) members.set(item, group);
		if (members.size) this.#relink(members);
		this.setGroup(0, { type, grouping });
	}

	/** Change the records of a group from one type or view to another, and its axes with them. */
	#convert(
		group: ChartNode,
		type: XlsChartType,
		grouping: XlsChartGrouping,
		view: XlsChartView3dPatch | null | undefined,
	): void {
		const old = this.#kind(group);
		const list = group.children!;
		const kind = groupRecord(group)!;
		if (type !== old.type || grouping !== old.grouping) {
			const next = kindRecord(type, grouping);
			if (type === old.type) {
				// Gap, shadows and leader lines stay.
				const flags = isBar(type) ? 4 : 0;
				const mask = isBar(type) ? 7 : 3;
				if (isBar(type)) setField(kind, 0, field(next, 0));
				setField(kind, flags, (field(kind, flags) & ~mask) | (field(next, flags) & mask));
			} else {
				if (isBar(type) && isBar(old.type)) setField(next, 2, field(kind, 2));
				list[list.indexOf(kind)] = next;
			}
		}
		if (type !== old.type) {
			const lines = (id: number): boolean =>
				(id === 0 && ['line', 'area'].includes(type) && ['line', 'area'].includes(old.type)) ||
				(id === 2 && isBar(type) && isBar(old.type) && grouping !== 'standard');
			for (const id of [0, 1, 2, 3]) if (!lines(id)) this.#dropLine(list, id);
			// Texts and formats of the group describe the old type.
			for (let at = list.length - 1; at >= 0; at--) {
				const { op } = list[at]!.rec;
				if (op === CH.text && list[at - 1]?.rec.op === CH.defaultText) list.splice(at - 1, 2);
				else if (op === CH.dropBar || op === CH.barOfPieCustom || op === CH.dataFormat) list.splice(at, 1);
				else if (op === CH.dataLabelContents) list.splice(at, 1);
			}
			const round = PIES.includes(type);
			if (round !== PIES.includes(old.type))
				setField(group, 16, (field(group, 16) & ~1) | (round ? 1 : 0));
			if (type === 'pieOfPie' || type === 'barOfPie') this.#groupLine(group, 2, true);
		}
		this.#view(group, type, grouping, view);
		const solid = !!find(list, CH.chart3d);
		if (solid) {
			this.#dropLine(list, 1);
			drop(list, (item) => item.rec.op === CH.dropBar);
		}
		for (const [item, entry] of this.#members())
			if (entry === group) this.#fitSeries(item, type, solid, grouping !== 'standard');
		const { parent } = chartGroups(this.body).find((item) => item.node === group)!;
		this.#layoutAxes(parent, group);
	}

	/** Remove from a series what its new type cannot have. */
	#fitSeries(item: ChartNode, type: XlsChartType, solid = false, stacked = false): void {
		// Excel removes trend lines and error bars from charts that cannot show them.
		const at = findAll(this.body, CH.series).indexOf(item) + 1;
		const plain = !solid && ['column', 'bar', 'line', 'area', 'scatter', 'bubble'].includes(type);
		const points = type === 'scatter' || type === 'bubble';
		const lost = findAll(this.body, CH.series).filter((entry) => {
			if (field(find(entry.children, CH.seriesParent), 0) !== at) return false;
			if (find(entry.children, CH.trendLine)) return !plain || stacked;
			const bars = find(entry.children, CH.errorBars);
			return !!bars && (!plain || (!points && bars.rec.data[0]! < 3));
		});
		if (lost.length) this.removeEntries(lost);
		const pie = PIES.includes(type);
		for (const format of findAll(item.children, CH.dataFormat)) {
			const list = format.children ?? [];
			const slices = find(list, CH.pieFormat);
			if (slices && !pie) setField(slices, 0, 0);
			if (!isBar(type)) drop(list, ({ rec: { op } }) => op === CH.barShape);
		}
		if (type === 'bubble' && !this.cache[3]!.get(findAll(this.body, CH.series).indexOf(item)))
			this.setData(item, 3, Array<number>(Math.max(1, field(item, 6))).fill(1));
	}

	#view(
		group: ChartNode,
		type: XlsChartType,
		grouping: XlsChartGrouping,
		patch: XlsChartView3dPatch | null | undefined,
	): void {
		const list = group.children!;
		const old = find(list, CH.chart3d);
		const flat = patch === null || (patch === undefined && !old) || FLAT_ONLY.includes(type);
		if (flat && type !== 'surface') {
			check(!patch, '3-d-not-supported');
			drop(list, (item) => item === old || isViewExtension(item));
			return;
		}
		check(patch !== null, '3-d-not-supported');
		check(type !== 'line' || grouping === 'standard', 'grouping-not-supported');
		// A 3-D chart is drawn as one scene.
		check(chartGroups(this.body).length === 1, 'chart-types-cannot-be-combined');
		const pie = type === 'pie';
		const data = old?.rec.data.slice() ?? words(pie ? 0 : 20, 15, 30, 100, 100, 150, pie ? 0 : 0x15).done();
		check(data.length >= 14, 'malformed-records');
		const view = viewOf(data);
		let flags = view.getUint16(12, true);
		if (pie) flags = 0;
		else flags |= 0x10 | (old && flags & 0x10 ? 0 : 0x04);
		if (!old && type === 'bar') flags &= ~1;
		// Series stand side by side unless they are to stand behind each other.
		const clustered = patch?.clustered ?? (old && isBar(type) ? undefined : true);
		if (!isBar(type) || grouping !== 'standard') {
			check(patch?.clustered === undefined || isBar(type), 'invalid-chart-value');
			flags &= ~2;
		} else {
			if (clustered !== undefined) flags = (flags & ~2) | (flag(clustered) ? 2 : 0);
			if (type === 'bar') {
				check(patch?.clustered !== false, 'invalid-chart-value');
				flags |= 2;
			}
		}
		if (patch) {
			const { rotation, elevation, perspective, height, depth, gapDepth } = patch;
			const bar = type === 'bar';
			if (rotation !== undefined) view.setUint16(0, integer(rotation, 0, bar ? 44 : 360), true);
			if (elevation !== undefined)
				view.setInt16(2, integer(elevation, bar || pie ? 0 : -90, bar ? 44 : 90), true);
			if (perspective !== undefined) {
				check(!pie, 'invalid-chart-value');
				if (perspective !== null) view.setUint16(4, integer(perspective, 0, 100), true);
				flags = (flags & ~1) | (perspective === null ? 0 : 1);
			}
			if (height !== undefined) {
				if (height !== null) view.setUint16(6, integer(height, 5, 500), true);
				if (!pie) flags = (flags & ~4) | (height === null ? 4 : 0);
			}
			if (depth !== undefined) view.setUint16(8, integer(depth, 20, 2000), true);
			if (gapDepth !== undefined) view.setUint16(10, integer(gapDepth, 0, 500), true);
		}
		if (type === 'bar' && old) {
			view.setUint16(0, Math.min(view.getUint16(0, true), 44), true);
			view.setInt16(2, Math.min(Math.max(view.getInt16(2, true), 0), 44), true);
		}
		view.setUint16(12, flags, true);
		put(list, node(CH.chart3d, data), GROUP_ORDER);
		// Excel 2007 and later go by a record of their own for these two.
		const before = readViewExtension(list);
		const height = patch?.height === null || (patch?.height === undefined && (flags & 4) !== 0 && (!old || before.automaticHeight !== undefined || !find(this.body, CH.plotLayout)));
		const free = patch?.perspective === undefined ? (before.rightAnglesOff ?? (flags & 1) !== 0) : patch.perspective !== null;
		putViewExtension(list, {
			...(height && !pie ? { automaticHeight: before.automaticHeight ?? 100 } : {}),
			...(type === 'bar' && free ? { rightAnglesOff: true } : {}),
		});
	}

	/** Settings of a group that do not touch its axes. */
	#settings(group: ChartNode, type: XlsChartType, patch: XlsChartGroupPatch): void {
		const kind = groupRecord(group)!;
		const { overlap, gap, firstSliceAngle, holeSize, varyColors, split, secondSize } = patch;
		const { bubbleScale, bubbleSizeIs, negativeBubbles, wireframe, categoryLabels } = patch;
		const second = type === 'pieOfPie' || type === 'barOfPie';
		check(isBar(type) || overlap === undefined, 'not-a-bar-chart');
		check(isBar(type) || second || gap === undefined, 'not-a-bar-chart');
		check(type === 'pie' || type === 'doughnut' || firstSliceAngle === undefined, 'not-a-pie-chart');
		check(type === 'doughnut' || holeSize === undefined, 'not-a-doughnut-chart');
		const bubbles = [bubbleScale, bubbleSizeIs, negativeBubbles].some((value) => value !== undefined);
		check(type === 'bubble' || !bubbles, 'not-a-bubble-chart');
		check(type === 'surface' || wireframe === undefined, 'not-a-surface-chart');
		const radar = type === 'radar' || type === 'filledRadar';
		check(radar || categoryLabels === undefined, 'not-a-radar-chart');
		check(second || (split === undefined && secondSize === undefined), 'not-a-pie-of-pie-chart');

		if (overlap !== undefined) setField(kind, 0, -integer(overlap, -100, 100) & 0xffff);
		if (gap !== undefined) setField(kind, second ? 10 : 2, integer(gap, 0, 500));
		if (firstSliceAngle !== undefined) setField(kind, 0, integer(firstSliceAngle, 0, 360));
		if (holeSize !== undefined) setField(kind, 2, integer(holeSize, 10, 90));
		const mask = (at: number, bits: number, on: boolean): void =>
			setField(kind, at, (field(kind, at) & ~bits) | (flag(on) ? bits : 0));
		if (bubbleScale !== undefined) setField(kind, 0, integer(bubbleScale, 0, 300));
		if (bubbleSizeIs !== undefined) setField(kind, 2, 1 + position(['area', 'width'], bubbleSizeIs));
		if (negativeBubbles !== undefined) mask(4, 2, negativeBubbles);
		if (wireframe !== undefined) mask(0, 1, !flag(wireframe));
		if (categoryLabels !== undefined) mask(0, 1, categoryLabels);
		if (secondSize !== undefined) setField(kind, 8, integer(secondSize, 5, 200));
		if (split !== undefined) this.#split(group, kind, split);
		if (varyColors !== undefined)
			setField(group, 16, (field(group, 16) & ~1) | (flag(varyColors) ? 1 : 0));
		const { grouping } = this.#kind(group);
		const flatLine = type === 'line' && !find(group.children, CH.chart3d);
		const allowed = [
			type === 'line' || type === 'area',
			flatLine,
			second || (isBar(type) && grouping !== 'standard' && !find(group.children, CH.chart3d)),
		];
		[patch.dropLines, patch.highLowLines, patch.seriesLines].forEach((input, id) => {
			if (input === undefined) return;
			check(allowed[id]! || input === false, 'lines-not-supported');
			this.#groupLine(group, id, input);
		});
		// Lines that a change of the stacking left without a meaning.
		if (!allowed[2]) this.#dropLine(group.children!, 2);
		if (!flatLine) this.#dropLine(group.children!, 1);
		const { upDownBars } = patch;
		if (upDownBars === undefined) return;
		if (upDownBars === false || upDownBars === null) {
			drop(group.children!, (item) => item.rec.op === CH.dropBar);
			return;
		}
		const members = [...this.#members().values()].filter((entry) => entry === group).length;
		check(flatLine && members > 1, 'up-down-bars-not-supported');
		this.#upDownBars(group, upDownBars === true ? {} : upDownBars);
	}

	#split(group: ChartNode, kind: ChartNode, { by, amount, points }: XlsChartSplit): void {
		drop(group.children!, (item) => item.rec.op === CH.barOfPieCustom);
		const data = kind.rec.data.slice();
		check(data.length >= 20, 'malformed-records');
		const view = viewOf(data);
		data[1] = by === 'auto' ? 1 : 0;
		view.setUint16(2, by === 'auto' ? 0 : position(SPLITS, by), true);
		if (by === 'position') view.setInt16(4, integer(amount!, 0, 32000), true);
		if (by === 'percent') view.setInt16(6, integer(amount!, 0, 100), true);
		if (by === 'value') {
			check(typeof amount === 'number' && Number.isFinite(amount));
			view.setFloat64(12, amount, true);
		}
		kind.rec.data = data;
		if (by !== 'custom') return;
		const [series] = [...this.#members()].filter(([, entry]) => entry === group);
		const count = series ? field(series[0], 6) : 0;
		check(Array.isArray(points) && count > 0 && count < 31999);
		for (const point of points) integer(point, 0, count - 1);
		// One bit for every point, first point first, and a last one for "none".
		const bits = count + 1;
		const size = 1 + Math.floor(bits / 8);
		const padding = size * 8 - bits;
		const flags = new Uint8Array(size);
		for (const point of points) flags[(padding + point) >> 3]! |= 0x80 >> ((padding + point) & 7);
		if (!points.length) flags[size - 1]! |= 1;
		put(
			group.children!,
			node(CH.barOfPieCustom, new ByteWriter().u16(bits).bytes(flags)),
			GROUP_ORDER,
		);
	}

	#dropLine(list: ChartNode[], id: number): void {
		const at = list.findIndex((item) => item.rec.op === CH.chartLine && field(item, 0) === id);
		if (at < 0) return;
		list.splice(at, list[at + 1]?.rec.op === CH.lineFormat ? 2 : 1);
		drop(list, (item) => item.rec.op === CH.shapeProperties && field(item, 12) === id);
	}

	/** Drop (0), high-low (1) or series lines (2). */
	#groupLine(group: ChartNode, id: number, input: boolean | XlsChartLineInput): void {
		const list = group.children!;
		const at = list.findIndex((item) => item.rec.op === CH.chartLine && field(item, 0) === id);
		const old = at >= 0 && list[at + 1]?.rec.op === CH.lineFormat ? list[at + 1] : undefined;
		if (input === true && old) return;
		if (at >= 0) this.#dropLine(list, id);
		if (input === false) return;
		const own = input === true ? null : input;
		const line = this.lineRecord(own, old);
		let to = 0;
		list.forEach((item, i) => {
			const { op } = item.rec;
			if (op === CH.chartLine && field(item, 0) < id)
				to = i + (list[i + 1]?.rec.op === CH.lineFormat ? 2 : 1);
			else if (GROUP_ORDER.includes(op) && op !== CH.chartLine) to = i + 1;
		});
		list.splice(to, 0, node(CH.chartLine, words(id)), line);
		this.exactLine(list, line, own?.rgb, id);
	}

	#upDownBars(
		group: ChartNode,
		{ gap, up, down }: Exclude<XlsChartGroupPatch['upDownBars'], boolean | null | undefined>,
	): void {
		const list = group.children!;
		let bars = findAll(list, CH.dropBar);
		if (bars.length < 2) {
			drop(list, (item) => item.rec.op === CH.dropBar);
			bars = [0, 1].map(() => node(CH.dropBar, words(150), []));
			for (const [i, rgb] of (['FFFFFF', '333333'] as const).entries())
				this.format(bars[i]!.children!, { fill: { rgb }, line: { rgb: '000000' } }, { frame: true });
			let to = 0;
			list.forEach((item, i) => {
				if (GROUP_ORDER.indexOf(item.rec.op) >= 0 && item.rec.op !== CH.chartLine) to = i + 1;
			});
			list.splice(to, 0, ...bars);
		}
		if (gap !== undefined) for (const bar of bars) setField(bar, 0, integer(gap, 0, 500));
		for (const [i, patch] of [up, down].entries())
			if (patch) this.format((bars[i]!.children ??= []), { fill: patch.fill, line: patch.line }, { frame: true });
	}

	// --- axes -----------------------------------------------------------------

	/** Give an axis group the axes its chart group needs. */
	#layoutAxes(parent: ChartNode, group: ChartNode): void {
		const list = (parent.children ??= []);
		const { type, grouping } = this.#kind(group);
		const view = find(group.children, CH.chart3d);
		const layout = layoutOf(type, grouping, view);
		const secondary = field(parent, 0) === 1;
		const alone = findAll(list, CH.chartFormat).length === 1;
		const plot = list.findIndex((item) => item.rec.op === CH.plotArea);
		if (layout === 'none' || view) {
			if (plot >= 0) list.splice(plot, list[plot + 1]?.rec.op === CH.frame ? 2 : 1);
		}
		if (layout === 'none') {
			drop(list, (item) => item.rec.op === CH.axis || AXIS_TARGETS.includes(textTarget(item) ?? -1));
			return;
		}
		const axis = (kind: number): ChartNode | undefined =>
			findAll(list, CH.axis).find((item) => field(item, 0) === kind);
		const made: boolean[] = [];
		for (const kind of layout === 'depth' ? [0, 1, 2] : [0, 1]) {
			if (axis(kind)) continue;
			made[kind] = true;
			const added = node(CH.axis, words(kind, 0, 0, 0, 0, 0, 0, 0, 0), []);
			const last = list.map((item) => item.rec.op).lastIndexOf(CH.axis);
			const start = list.findIndex((item) => item.rec.op === CH.position);
			list.splice(Math.max(last, start) + 1, 0, added);
		}
		if (layout !== 'depth')
			drop(list, (item) => (item.rec.op === CH.axis && field(item, 0) === 2) || textTarget(item) === 7);
		const [category, value, depth] = [axis(0)!, axis(1)!, axis(2)];
		category.children ??= [];
		value.children ??= [];
		const values = layout === 'values';
		if (!find(value.children, CH.valueRange)) value.children.unshift(valueRange(0x11f | (secondary && values ? 0x80 : 0)));
		if (values !== !!find(category.children, CH.valueRange) || !find(category.children, values ? CH.valueRange : CH.catSerRange)) {
			drop(category.children, ({ rec: { op } }) => CATEGORY_RECORDS.includes(op));
			category.children.unshift(
				...(values
					? [valueRange(0x11f | (secondary ? 0x80 : 0))]
					: [
							node(CH.catSerRange, words(1, 1, 1, secondary ? 3 : 1)),
							node(CH.axisExtension, words(0, 0, 1, 0, 1, 0, 0, 0, 0xef)),
						]),
			);
		}
		const range = find(category.children, CH.catSerRange);
		// Areas and surfaces reach from edge to edge of the plot area.
		if (range && alone) {
			const edge = type === 'surface' || type === 'area';
			setField(range, 6, (field(range, 6) & ~1) | (edge ? 0 : 1));
		}
		if (depth && made[2]) depth.children!.push(node(CH.catSerRange, words(0, type === 'surface' ? 3 : 1, 1, 0)));
		if (made[1] && !secondary) this.axisLine(value.children, 1, true);
		if (made[0] && secondary && !values) this.#hideSecondary(category.children);
		if (layout === 'radar') this.axisLine(category.children, 1, true);
		if (view) {
			for (const item of [category, value]) this.#surface(item, item === category);
			return;
		}
		for (const item of [category, value]) {
			const old = surfaceNodes(item);
			drop(item.children!, (entry) => old.includes(entry) || (entry.rec.op === CH.axisLine && field(entry, 0) === 3));
			drop(item.children!, (entry) => entry.rec.op === CH.shapeProperties && field(entry, 12) === 3);
		}
		if (secondary || find(list, CH.plotArea)) return;
		const frame = node(CH.frame, words(0, 3), []);
		this.format(frame.children!, { fill: null, line: null }, { frame: true });
		const last = list.map((item) => item.rec.op === CH.axis || item.rec.op === CH.text).lastIndexOf(true);
		list.splice(last + 1, 0, node(CH.plotArea), frame);
	}

	/** The category axis next to secondary values is there but not shown. */
	#hideSecondary(list: ChartNode[]): void {
		const tick = new ByteWriter().u8(0).u8(0).u8(0).u8(1).bytes(new Uint8Array(20)).u16(0x23).u16(0x4d).u16(0);
		list.push(node(CH.tick, tick));
		this.hideAxis(list);
	}

	/** Records of the walls (category axis) or the floor (value axis) of a 3-D chart. */
	#surface(axis: ChartNode, walls: boolean): void {
		const list = axis.children!;
		if (list.some((item) => item.rec.op === CH.axisLine && field(item, 0) === 3)) return;
		const formats: ChartNode[] = [];
		const fill = walls ? { type: 'none' as const } : { rgb: 'C0C0C0' };
		this.format(formats, { fill, line: walls ? { rgb: '808080' } : null }, { frame: true });
		let to = 0;
		list.forEach((item, i) => {
			if ([CH.shapeProperties, CH.textProperties, CH.extension, CH.endBlock].includes(item.rec.op as never)) return;
			to = i + 1;
		});
		list.splice(to, 0, node(CH.axisLine, words(3)), ...formats);
	}

	/** Formats the walls or the floor of a 3-D chart. */
	setSurface(part: 'walls' | 'floor', patch: { fill?: XlsChartFillInput; line?: XlsChartLineInput }): void {
		const parent = findAll(this.body, CH.axisParent)[0];
		const axis = findAll(parent?.children, CH.axis).find((item) => field(item, 0) === (part === 'walls' ? 0 : 1));
		const solid = chartGroups(this.body).some((group) => find(group.node.children, CH.chart3d));
		check(!!axis && solid, 'not-a-3-d-chart');
		this.#surface(axis, part === 'walls');
		const list = axis.children!;
		const old = surfaceNodes(axis);
		const at = list.indexOf(old[0]!);
		const next = [...old];
		this.format(next, { fill: patch.fill, line: patch.line }, { frame: true });
		drop(next, (item) => item.rec.op === CH.shapeProperties);
		list.splice(at, old.length, ...next);
		drop(list, (item) => item.rec.op === CH.shapeProperties && field(item, 12) === 3);
	}

	// --- combined charts ------------------------------------------------------

	/** Draw a series with another type or on the other axes. */
	protected place(item: ChartNode, { type, secondary }: XlsChartSeriesPlace): void {
		const members = this.#members();
		const current = members.get(item)!;
		const groups = chartGroups(this.body);
		const from = groups.find((group) => group.node === current)!;
		const kind = this.#kind(current);
		const wanted = type ?? kind.type;
		let second = secondary === undefined ? from.secondary : flag(secondary);
		if (wanted === kind.type && second === from.secondary) return;
		const others = (side: boolean): ChartNode[] =>
			[...members].flatMap(([entry, group]) =>
				entry !== item && groups.some((own) => own.node === group && own.secondary === side) ? [group] : [],
			);
		const layout = layoutOf(wanted, 'standard', undefined);
		const fits = (side: boolean): boolean =>
			others(side).every((group) => {
				const { type: other } = this.#kind(group);
				if (other === wanted) return true;
				const shared = layoutOf(other, 'standard', undefined) === layout && layout === 'category';
				return shared && other !== 'bar' && wanted !== 'bar';
			});
		// A type that cannot share the axes gets the free ones.
		if (secondary === undefined && !fits(second) && fits(!second)) second = !second;
		check(fits(second), 'chart-types-cannot-be-combined');
		let parent = findAll(this.body, CH.axisParent).find((entry) => (field(entry, 0) === 1) === second);
		if (!parent) {
			const first = findAll(this.body, CH.axisParent)[0]!;
			const data = first.rec.data.slice();
			check(data.length >= 18, 'malformed-records');
			data[0] = 1;
			parent = node(CH.axisParent, data, [positionNode(2, 2)]);
			this.body.splice(this.body.indexOf(first) + 1, 0, parent);
		}
		const list = (parent.children ??= []);
		const same = findAll(list, CH.chartFormat).find((group) => this.#kind(group).type === wanted);
		const target = same ?? node(CH.chartFormat, new ByteWriter().bytes(new Uint8Array(20)), [
			kindRecord(wanted),
			node(CH.crtLink, new Uint8Array(10)),
		]);
		if (!same) {
			if (PIES.includes(wanted)) setField(target, 16, 1);
			const last = list.map((entry) => entry.rec.op).lastIndexOf(CH.chartFormat);
			if (last >= 0) list.splice(last + 1, 0, target);
			else list.push(target);
		}
		members.set(item, target);
		this.#relink(members);
		this.#fitSeries(item, wanted);
		this.#layoutAxes(parent, target);
	}

	/** Write which group draws which series, after groups were added, changed or emptied. */
	#relink(members: Map<ChartNode, ChartNode>): void {
		const legend = chartGroups(this.body).flatMap(({ node: group }) => {
			const item = find(group.children, CH.legend);
			if (item) drop(group.children!, (entry) => entry === item);
			return item ? [item] : [];
		})[0];
		// Two groups of one type on the same axes are one group.
		for (const parent of findAll(this.body, CH.axisParent)) {
			const kept = new Map<string, ChartNode>();
			for (const group of findAll(parent.children, CH.chartFormat)) {
				const { type } = this.#kind(group);
				const same = kept.get(type);
				if (!same) kept.set(type, group);
				else for (const [item, own] of members) if (own === group) members.set(item, same);
			}
		}
		const used = new Set(members.values());
		for (const parent of findAll(this.body, CH.axisParent)) {
			const list = parent.children!;
			const at = list.findIndex((item) => item.rec.op === CH.chartFormat);
			const groups = findAll(list, CH.chartFormat).filter((group) => used.has(group));
			groups.sort((a, b) => RANK.indexOf(this.#kind(a).type) - RANK.indexOf(this.#kind(b).type));
			drop(list, (item) => item.rec.op === CH.chartFormat);
			if (at >= 0) list.splice(at, 0, ...groups);
			if (!groups.length) {
				check(field(parent, 0) === 1, 'primary-axes-need-a-series');
				drop(this.body, (item) => item === parent);
			}
		}
		const axes = find(this.body, CH.axesUsed);
		if (axes) setField(axes, 0, findAll(this.body, CH.axisParent).length);
		const groups = chartGroups(this.body);
		// Otherwise Excel hands the series out by itself, half of them to each group.
		const settings = find(this.body, CH.sheetProperties);
		if (settings && groups.length > 1) setField(settings, 0, field(settings, 0) | 1);
		const kinds = groups.map((group) => this.#kind(group.node).type);
		const single =
			kinds.includes('surface') || (kinds.includes('bubble') && kinds.some((type) => type !== 'bubble'));
		const solid = groups.some((group) => find(group.node.children, CH.chart3d));
		check(groups.length === 1 || (!single && !solid), 'chart-types-cannot-be-combined');
		// Bars turn the axes, so they do not share them with other types.
		check(
			[true, false].every((side) => {
				const own = groups.filter((group) => group.secondary === side).map((group) => this.#kind(group.node).type);
				return !own.includes('bar') || own.length === 1;
			}),
			'chart-types-cannot-be-combined',
		);
		if (legend && groups[0]) put(groups[0].node.children!, legend, GROUP_ORDER);
		const all = findAll(this.body, CH.series);
		const numbers = dataSeries(this.body).map((item) => all.indexOf(item) + 1);
		groups.forEach(({ node: group }, i) => {
			setField(group, 18, i);
			drop(group.children!, (item) => item.rec.op === CH.seriesList);
			if (i) put(group.children!, node(CH.seriesList, words(numbers.length, ...numbers)), GROUP_ORDER);
		});
		for (const [item, group] of members)
			setField(
				find(item.children, CH.seriesToGroup) ?? refuse('chart-layout-not-supported'),
				0,
				groups.findIndex((entry) => entry.node === group),
			);
	}

	override setSeries(index: number, patch: XlsChartSeriesPatch & XlsChartSeriesPlace): void {
		const { type, secondary, ...rest } = patch;
		if (type !== undefined && UNPIVOTED.includes(type)) this.ownData();
		if (type !== undefined || secondary !== undefined) this.place(this.seriesAt(index), { type, secondary });
		super.setSeries(index, rest);
	}

	override addSeries(input: XlsChartSeriesInput & XlsChartSeriesPlace): number {
		const { type, secondary, group = 0, ...rest } = input;
		if (type === undefined && secondary === undefined) return super.addSeries({ ...rest, group });
		const { values, name, categories, ...format } = rest;
		const index = super.addSeries({ values, name, categories, group });
		this.setSeries(index, { ...format, type, secondary });
		return index;
	}

	override removeSeries(index: number): void {
		super.removeSeries(index);
		if (chartGroups(this.body).length < 2) return;
		const members = this.#members();
		const [first, second] = findAll(this.body, CH.axisParent);
		const used = new Set(members.values());
		const groups = findAll(second?.children, CH.chartFormat).filter((group) => used.has(group));
		// As in Excel, the primary axes stay and take over the series of the other ones.
		if (groups.length && !findAll(first!.children, CH.chartFormat).some((group) => used.has(group))) {
			drop(second!.children!, (item) => groups.includes(item));
			const list = first!.children!;
			list.splice(list.findIndex((item) => item.rec.op === CH.chartFormat), 0, ...groups);
			this.#relink(members);
			this.#layoutAxes(first!, groups[0]!);
		} else this.#relink(members);
	}
}

const CATEGORY_RECORDS: readonly number[] = [CH.valueRange, CH.catSerRange, CH.axisExtension, 0x0856, CH.extension];

