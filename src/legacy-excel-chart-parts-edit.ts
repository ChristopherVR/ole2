/**
 * Edits what a chart adds to its series: trend lines, error bars and data
 * labels, and the data table below the plot area.
 *
 * @module legacy-excel-chart-parts-edit
 */
import {
	check,
	drop,
	flag,
	FORMAT_ORDER,
	integer,
	PIES,
	position,
	positionNode,
	put,
	reference,
	type XlsChartDataInput,
	type XlsChartFontPatch,
	type XlsChartLineInput,
	type XlsChartSeriesInput,
	type XlsChartSeriesPatch,
	type XlsChartTextInput,
	type XlsChartPointPatch,
} from './legacy-excel-chart-edit.js';
import {
	chartGroups,
	ERROR_TYPES,
	errorDirection,
	groupType,
	LABEL_POSITIONS,
	labelContents,
	TRENDLINES,
	type LabelContents,
	type XlsChartDataTable,
	type XlsChartLabels,
	type XlsChartTrendline,
	type XlsChartType,
	type XlsErrorBarType,
	type XlsLabelPosition,
} from './legacy-excel-chart-read.js';
import { CH, field, find, findAll, node, setField, type ChartNode } from './legacy-excel-chart-records.js';
import { ChartTypeEditor, type XlsChartSeriesPlace } from './legacy-excel-chart-type-edit.js';
import { ByteWriter, needsWide, refuse, viewOf } from './legacy-excel-stream-model.js';

export interface XlsTrendlineInput {
	type?: XlsChartTrendline['type'];
	order?: number;
	period?: number;
	/** `null` lets the line cross the axis where it fits best. */
	intercept?: number | null;
	forward?: number;
	backward?: number;
	showEquation?: boolean;
	showRSquared?: boolean;
	/** `null` uses the name Excel makes from the series. */
	name?: string | null;
	line?: XlsChartLineInput;
}

export interface XlsErrorBarsInput {
	/** Defaults to `fixed`. */
	type?: XlsErrorBarType;
	include?: 'both' | 'plus' | 'minus';
	amount?: number;
	/** Lengths of custom error bars: a reference, or the values. */
	plus?: XlsChartDataInput;
	minus?: XlsChartDataInput;
	cap?: boolean;
	line?: XlsChartLineInput;
}

/** What is left out stays, or is off for a new label. A new label without contents shows the value. */
export interface XlsChartLabelsInput
	extends Partial<
		Pick<
			XlsChartLabels,
			'value' | 'category' | 'seriesName' | 'percentage' | 'bubbleSize' | 'legendKey'
		>
	> {
	/** Between the parts of the label; `null` for Excel's default. */
	separator?: string | null;
	position?: Exclude<XlsLabelPosition, 'custom'>;
	numFmt?: string | null;
	/** Text of its own for the label of one point; `null` shows the parts again. */
	text?: XlsChartTextInput | null;
	font?: XlsChartFontPatch;
}

/** A series with everything that can be set when it is made. */
export interface XlsChartFullSeriesInput extends XlsChartSeriesInput, XlsChartSeriesPlace {
	labels?: XlsChartLabelsInput | null;
	trendlines?: readonly XlsTrendlineInput[];
	errorBars?: { y?: XlsErrorBarsInput; x?: XlsErrorBarsInput };
}
export interface XlsChartFullSeriesPatch extends XlsChartSeriesPatch, XlsChartSeriesPlace {
	/** Labels of all points; `null` removes them. */
	labels?: XlsChartLabelsInput | null;
}
export interface XlsChartFullPointPatch extends XlsChartPointPatch {
	/** The label of this point; `null` hides it. */
	labels?: XlsChartLabelsInput | null;
}

const ENDS: readonly XlsLabelPosition[] = ['outsideEnd', 'insideEnd', 'center'];
const SIDES: readonly XlsLabelPosition[] = ['center', 'above', 'below', 'left', 'right'];

function labelPositions(type: XlsChartType, stacked: boolean, solid: boolean): readonly XlsLabelPosition[] {
	if (solid && type !== 'pie') return [];
	if (type === 'column' || type === 'bar')
		return stacked ? ['insideEnd', 'center', 'insideBase'] : [...ENDS, 'insideBase'];
	if (type === 'line' || type === 'scatter' || type === 'bubble') return SIDES;
	if (PIES.includes(type) && type !== 'doughnut') return [...ENDS, 'bestFit'];
	return [];
}

export class ChartPartsEditor extends ChartTypeEditor {
	#groupOf(item: ChartNode): { type: XlsChartType; stacked: boolean; solid: boolean } {
		const group = chartGroups(this.body)[field(find(item.children, CH.seriesToGroup), 0)]?.node;
		const kind = group && groupType(group);
		check(!!kind, 'chart-layout-not-supported');
		const solid = !!find(group!.children, CH.chart3d);
		return { type: kind.type, stacked: kind.grouping !== 'standard', solid };
	}

	/** Entries of `Series` that belong to a data series, such as its trend lines. */
	#children(item: ChartNode, op: number): ChartNode[] {
		const all = findAll(this.body, CH.series);
		const at = all.indexOf(item);
		return all.filter(
			(entry) => field(find(entry.children, CH.seriesParent), 0) === at + 1 && find(entry.children, op),
		);
	}

	/** Add a `Series` record for a trend line or error bars of `parent`. */
	#attach(parent: ChartNode, record: ChartNode): ChartNode {
		const all = findAll(this.body, CH.series);
		check(all.length < 254, 'chart-series-limit');
		const at = all.indexOf(parent);
		const order = field(find(parent.children, CH.dataFormat), 4);
		const item = node(
			CH.series,
			new ByteWriter()
				.u16(1)
				.u16(1)
				.u16(Math.max(1, field(parent, 4)))
				.u16(Math.max(1, field(parent, 6)))
				.u16(1)
				.u16(0),
			[
				reference(0, 0),
				reference(1, 1),
				reference(2, 1),
				reference(3, 1),
				node(
					CH.dataFormat,
					new ByteWriter().u16(0xffff).u16(all.length).u16(order).u16(0),
					[],
				),
				node(CH.seriesParent, new ByteWriter().u16(at + 1)),
				record,
			],
		);
		const last = all[all.length - 1]!;
		this.body.splice(this.body.indexOf(last) + 1, 0, item);
		return item;
	}

	// --- trend lines ----------------------------------------------------------

	addTrendline(series: number, input: XlsTrendlineInput): number {
		this.ownData();
		const item = this.seriesAt(series);
		const { type, stacked, solid } = this.#groupOf(item);
		const allowed = ['column', 'bar', 'line', 'area', 'scatter', 'bubble'].includes(type);
		check(allowed && !stacked && !solid, 'trend-line-not-supported');
		const data = new Uint8Array(28);
		data[1] = 1;
		data.set([0xff, 0xff, 0xff, 0xff, 0, 1, 0xff, 0xff], 2);
		const added = this.#attach(item, node(CH.trendLine, data));
		const lines = this.#children(item, CH.trendLine);
		const index = lines.indexOf(added);
		this.format(find(added.children, CH.dataFormat)!.children!, { line: { rgb: '000000' } }, { lines: true });
		this.setTrendline(series, index, input);
		return index;
	}

	setTrendline(series: number, index: number, patch: XlsTrendlineInput): void {
		const parent = this.seriesAt(series);
		const item = this.#children(parent, CH.trendLine)[index] ?? refuse('trend-line-not-found');
		const record = find(item.children, CH.trendLine)!;
		const data = record.rec.data.slice();
		check(data.length >= 28, 'malformed-records');
		const view = viewOf(data);
		const old = data[0] === 0 && data[1]! < 2 ? 'linear' : TRENDLINES[data[0]!]!;
		const type = patch.type ?? old;
		if (type === 'linear') data[0] = 0;
		else data[0] = position(TRENDLINES, type);
		check(type === 'polynomial' || patch.order === undefined, 'invalid-chart-value');
		check(type === 'movingAverage' || patch.period === undefined, 'invalid-chart-value');
		if (type === 'linear') data[1] = 1;
		else if (type === 'polynomial')
			data[1] = integer(patch.order ?? (type === old ? data[1]! : 2), 2, 6);
		else if (type === 'movingAverage')
			data[1] = integer(patch.period ?? (type === old ? data[1]! : 2), 2, Math.min(255, Math.max(2, field(parent, 6) - 1)));
		else data[1] = 2;
		const average = type === 'movingAverage';
		const { intercept, forward, backward, showEquation, showRSquared, name, line } = patch;
		const extras = [intercept, forward, backward, showEquation || undefined, showRSquared || undefined];
		check(!average || extras.every((value) => value === undefined || value === null), 'invalid-chart-value');
		const free = [0xff, 0xff, 0xff, 0xff, 0, 1, 0xff, 0xff];
		if (average) data.fill(0, 10, 28);
		if (intercept === null || average || (type !== old && !['linear', 'polynomial', 'exponential'].includes(type)))
			data.set(free, 2);
		else if (intercept !== undefined) {
			check(['linear', 'polynomial', 'exponential'].includes(type) && Number.isFinite(intercept));
			view.setFloat64(2, intercept, true);
		}
		if (showEquation !== undefined) data[10] = flag(showEquation) ? 1 : 0;
		if (showRSquared !== undefined) data[11] = flag(showRSquared) ? 1 : 0;
		for (const [at, value] of [[12, forward], [20, backward]] as const) {
			if (value === undefined) continue;
			check(typeof value === 'number' && value >= 0 && value <= 1e6);
			view.setFloat64(at, value, true);
		}
		record.rec.data = data;
		if (name !== undefined) this.setText(item, name);
		if (line !== undefined)
			this.format((this.dataFormat(item, 0xffff).children ??= []), { line }, { lines: true });
		this.#trendLabel(item, data[10] !== 0 || data[11] !== 0);
	}

	/** The equation and R-squared are texts linked to the trend line. */
	#trendLabel(item: ChartNode, shown: boolean): void {
		const at = findAll(this.body, CH.series).indexOf(item);
		const old = this.#text(at, 0xffff);
		if (!shown) drop(this.body, (entry) => entry === old);
		else if (!old) this.#addText(this.#label(at, 0xffff, 0x4011));
	}

	removeTrendline(series: number, index: number): void {
		const item = this.#children(this.seriesAt(series), CH.trendLine)[index];
		this.removeEntries([item ?? refuse('trend-line-not-found')]);
	}

	// --- error bars -----------------------------------------------------------

	/** `y` are the bars along the value axis, `x` those along the horizontal axis of a scatter chart. */
	setErrorBars(series: number, axis: 'x' | 'y', input: XlsErrorBarsInput | null): void {
		this.ownData();
		const item = this.seriesAt(series);
		const ways = position(['x', 'y'], axis) === 0 ? [1, 2] : [3, 4];
		const own = (way: number): ChartNode | undefined =>
			this.#children(item, CH.errorBars).find((entry) => errorDirection(entry) === way);
		if (input === null) {
			this.removeEntries(ways.flatMap((way) => own(way) ?? []));
			return;
		}
		const { type: chart, solid } = this.#groupOf(item);
		const points = chart === 'scatter' || chart === 'bubble';
		const allowed = axis === 'x' ? points : points || ['column', 'bar', 'line', 'area'].includes(chart);
		check(allowed && !solid, 'error-bars-not-supported');
		const before = ways.map(own);
		const model = find((before[0] ?? before[1])?.children, CH.errorBars)?.rec.data;
		const type = input.type ?? (model && ERROR_TYPES[model[1]!]) ?? 'fixed';
		const include = input.include ?? (before[0] && before[1] ? 'both' : before[0] ? 'plus' : before[1] ? 'minus' : 'both');
		const shown = [include !== 'minus', include !== 'plus'];
		position(['both', 'plus', 'minus'], include);
		const code = position(ERROR_TYPES, type);
		const custom = type === 'custom';
		const { amount, cap, line } = input;
		check(custom || (input.plus === undefined && input.minus === undefined), 'invalid-chart-value');
		check(amount === undefined || (typeof amount === 'number' && Number.isFinite(amount) && amount >= 0));
		this.removeEntries(ways.flatMap((way, i) => (shown[i] ? [] : (own(way) ?? []))));
		ways.forEach((way, i) => {
			if (!shown[i]) return;
			let entry = own(way);
			if (!entry) {
				const data = model?.slice() ?? new ByteWriter().u8(way).u8(2).u8(1).u8(1).f64(1).u16(1).done();
				data[0] = way;
				entry = this.#attach(item, node(CH.errorBars, data));
				const source = before[1 - i];
				const format = find(entry.children, CH.dataFormat)!;
				if (source && find(source.children, CH.dataFormat)?.children)
					format.children = structuredClone(find(source.children, CH.dataFormat)!.children!);
				else this.format(format.children!, { line: { rgb: '000000' } }, { lines: true });
			}
			const record = find(entry.children, CH.errorBars)!;
			const data = record.rec.data.slice();
			check(data.length >= 14, 'malformed-records');
			const view = viewOf(data);
			const was = data[1];
			data[1] = code;
			if (cap !== undefined) data[2] = flag(cap) ? 1 : 0;
			if (amount !== undefined) view.setFloat64(4, amount, true);
			const lengths = i ? input.minus : input.plus;
			const part = axis === 'x' ? 2 : 1;
			if (custom) {
				check(lengths !== undefined || was === code, 'custom-error-bars-need-values');
				if (lengths !== undefined) {
					const numbers = typeof lengths === 'string' || lengths.every((value) => typeof value !== 'string');
					check(numbers, 'invalid-chart-value');
					this.setData(entry, part, lengths);
					view.setUint16(12, field(entry, part === 1 ? 6 : 4), true);
				}
				// The lengths are the x values of the entry for x bars, and its values for y bars.
				const [other, own] = part === 1 ? [4, 6] : [6, 4];
				setField(entry, other, Math.max(1, field(item, other)));
				setField(entry, own, view.getUint16(12, true));
			} else {
				if (was === 4) this.setData(entry, part, []);
				view.setUint16(12, 1, true);
				setField(entry, 4, Math.max(1, field(item, 4)));
				setField(entry, 6, Math.max(1, field(item, 6)));
			}
			record.rec.data = data;
			if (line !== undefined)
				this.format((this.dataFormat(entry, 0xffff).children ??= []), { line }, { lines: true });
		});
	}

	// --- data labels ----------------------------------------------------------

	/** The text linked to a series, a trend line, or one point. */
	#text(series: number, point: number): ChartNode | undefined {
		return findAll(this.body, CH.text).find((item) => {
			const link = find(item.children, CH.objectLink);
			return !!link && field(link, 0) === 4 && field(link, 2) === series && field(link, 4) === point;
		});
	}

	#label(series: number, point: number, flags: number): ChartNode {
		const data = new ByteWriter()
			.u8(2)
			.u8(2)
			.u16(1)
			.bytes(new Uint8Array(20))
			.u16(flags)
			.u16(0x4d)
			.u16(0)
			.u16(0);
		return node(CH.text, data, [
			positionNode(2, 2),
			reference(0, 0),
			node(CH.objectLink, new ByteWriter().u16(4).u16(series).u16(point)),
		]);
	}

	#addText(item: ChartNode): void {
		const list = this.body;
		const ops = list.map((entry) => entry.rec.op);
		const before: readonly number[] = [CH.axisParent, CH.plotLayout, CH.dataTable, CH.layout];
		const start = ops.map((op) => before.includes(op)).lastIndexOf(true);
		check(start >= 0, 'chart-layout-not-supported');
		list.splice(Math.max(start, ops.lastIndexOf(CH.text)) + 1, 0, item);
	}

	/** Labels of a whole series, or of one of its points. */
	setLabels(series: number, input: XlsChartLabelsInput | null, point?: number): void {
		const item = this.seriesAt(series);
		const at = findAll(this.body, CH.series).indexOf(item);
		const single = point !== undefined;
		const key = single ? integer(point, 0, 31999) : 0xffff;
		const { type, stacked, solid } = this.#groupOf(item);
		let text = this.#text(at, key);
		const list = this.dataFormat(item, 0xffff).children!;
		const attached = find(list, CH.attachedLabel);
		const whole = labelContents(single ? this.#text(at, 0xffff) : text, attached);
		if (input === null) {
			if (single) {
				drop(this.body, (entry) => entry === text);
				if (whole) this.#addText(this.#label(at, key, 0xd1));
				return;
			}
			const own = findAll(this.body, CH.text).filter((entry) => {
				const link = find(entry.children, CH.objectLink);
				return !!link && field(link, 0) === 4 && field(link, 2) === at;
			});
			drop(this.body, (entry) => own.includes(entry));
			drop(list, (entry) => entry === attached);
			for (const format of findAll(item.children, CH.dataFormat))
				drop(format.children ?? [], (entry) => entry.rec.op === CH.attachedLabel);
			return;
		}
		check(type !== 'surface', 'data-labels-not-supported');
		check(single || input.text === undefined, 'label-text-needs-a-point');
		if (text && field(text, 24) & 0x40) {
			// The mark of a label that was removed.
			drop(this.body, (entry) => entry === text);
			text = undefined;
		}
		const none: LabelContents = {
			value: false,
			category: false,
			seriesName: false,
			percentage: false,
			bubbleSize: false,
		};
		const contents: LabelContents = { ...(labelContents(text, undefined) ?? whole ?? none) };
		for (const part of Object.keys(none) as (keyof typeof none)[])
			if (input[part] !== undefined) contents[part] = flag(input[part]);
		check(PIES.includes(type) || !contents.percentage, 'not-a-pie-chart');
		check(type === 'bubble' || !contents.bubbleSize, 'not-a-bubble-chart');
		if (!Object.values(contents).includes(true)) {
			// Something has to be there to be shown.
			check(input.value === undefined || typeof input.text === 'string', 'label-without-contents');
			contents.value = true;
		}
		if (!text) {
			text = this.#label(at, key, 0x11);
			const model = single ? this.#text(at, 0xffff) : undefined;
			if (model) {
				// Look like the other labels of the series.
				text.rec = { ...text.rec, data: model.rec.data.slice() };
				text.children = structuredClone(model.children!);
				setField(find(text.children, CH.objectLink)!, 4, key);
			}
			this.#addText(text);
		}
		const parts = (text.children ??= []);
		if (input.text !== undefined) {
			const typed = input.text;
			this.setText(text, typed);
			setField(text, 24, (field(text, 24) & ~0x30) | (typed === null ? 0x10 : 0));
			drop(parts, ({ rec: { op } }) => op === CH.richText || op === CH.textRuns);
		}
		const { value, category, seriesName, percentage, bubbleSize } = contents;
		const both = category && percentage && !seriesName && !value && !bubbleSize;
		const old = find(parts, CH.dataLabelContents)?.rec.data;
		const separator = input.separator === undefined ? undefined : (input.separator ?? '');
		check(separator === undefined || (typeof separator === 'string' && separator.length <= 32));
		// Two values and names of series need the record of Excel 2002.
		const count = Object.values(contents).filter(Boolean).length;
		const bits =
			(seriesName ? 1 : 0) | (category ? 2 : 0) | (value ? 4 : 0) | (percentage ? 8 : 0) | (bubbleSize ? 16 : 0);
		if (old || separator || seriesName || (count > 1 && !both)) {
			const out = new ByteWriter().u16(CH.dataLabelContents).bytes(new Uint8Array(10)).u16(bits);
			if (separator === undefined) out.bytes(old && old.length >= 16 ? old.subarray(14) : new Uint8Array(2));
			else {
				out.u16(separator.length);
				const wide = needsWide(separator);
				if (separator) out.u8(wide ? 1 : 0).chars(separator, wide);
			}
			put(parts, node(CH.dataLabelContents, out), LABEL_ORDER);
			this.allowExtensions();
		}
		let flags = field(text, 24) & ~0x7864 & ~0x02;
		const key2 = input.legendKey ?? (field(text, 24) & 0x02) !== 0;
		if (flag(key2)) flags |= 0x02;
		if (value) flags |= 0x04;
		if (both) flags |= 0x0800;
		if (percentage) flags |= 0x1000;
		if (bubbleSize && !percentage && !value && !category) flags |= 0x2000;
		if (category && !value && (both || !percentage)) flags |= 0x4000;
		setField(text, 24, flags);
		if (input.position !== undefined) {
			const allowed: readonly XlsLabelPosition[] = ['auto', ...labelPositions(type, stacked, solid)];
			check(allowed.includes(input.position), 'label-position-not-supported');
			setField(text, 28, (field(text, 28) & ~0x0f) | position(LABEL_POSITIONS, input.position));
			drop(parts, ({ rec: { op } }) => op === CH.layout);
			put(parts, positionNode(2, 2), LABEL_ORDER);
		}
		if (input.numFmt !== undefined) {
			const source = findAll(parts, CH.reference).find((entry) => entry.rec.data[0] === 0);
			check(!!source, 'chart-layout-not-supported');
			setField(source, 2, input.numFmt === null ? 0 : 1);
			setField(source, 4, input.numFmt === null ? 0 : this.editor.styles.numberFormat(input.numFmt));
		}
		if (input.font) this.textFont(text, input.font);
		if (single) return;
		const shown =
			(value ? 0x01 : 0) |
			(percentage ? 0x02 : 0) |
			(category && percentage ? 0x04 : 0) |
			(category ? 0x10 : 0) |
			(bubbleSize ? 0x20 : 0) |
			(seriesName ? 0x40 : 0);
		// Excel leaves labels out when the records of the format before them are missing.
		if (!find(list, CH.lineFormat)) this.format(list, { fill: null });
		put(list, node(CH.attachedLabel, new ByteWriter().u16(shown)), FORMAT_ORDER);
	}

	override setSeries(index: number, patch: XlsChartFullSeriesPatch): void {
		const { labels, ...rest } = patch;
		super.setSeries(index, rest);
		if (labels !== undefined) this.setLabels(index, labels);
	}

	override setPoint(index: number, point: number, patch: XlsChartFullPointPatch): void {
		const { labels, ...rest } = patch;
		if (Object.values(rest).some((value) => value !== undefined)) super.setPoint(index, point, rest);
		if (labels !== undefined) this.setLabels(index, labels, point);
	}

	override addSeries(input: XlsChartFullSeriesInput): number {
		const { labels, trendlines = [], errorBars = {}, ...rest } = input;
		const index = super.addSeries(rest);
		if (labels) this.setLabels(index, labels);
		for (const line of trendlines) this.addTrendline(index, line);
		if (errorBars.y) this.setErrorBars(index, 'y', errorBars.y);
		if (errorBars.x) this.setErrorBars(index, 'x', errorBars.x);
		return index;
	}

	// --- data table -----------------------------------------------------------

	/** Shows the values below the plot area. `null` removes the table. */
	setDataTable(input: Partial<XlsChartDataTable> | null): void {
		const old = find(this.body, CH.dataTable);
		if (input === null) {
			drop(this.body, (item) => item === old);
			return;
		}
		const types = chartGroups(this.body).map((group) => groupType(group.node)?.type);
		const allowed = types.every((type) => ['column', 'bar', 'line', 'area'].includes(type!));
		check(allowed, 'data-table-not-supported');
		let flags = old ? field(old, 0) : 0x0f;
		(['horizontalBorders', 'verticalBorders', 'outline', 'legendKeys'] as const).forEach((key, i) => {
			const value = input[key];
			if (value !== undefined) flags = (flags & ~(1 << i)) | (flag(value) ? 1 << i : 0);
		});
		if (old) {
			setField(old, 0, flags);
			return;
		}
		const text = this.#label(0, 0, 0xb1);
		drop(text.children!, (item) => item.rec.op === CH.objectLink);
		const legend = node(
			CH.legend,
			new ByteWriter().bytes(new Uint8Array(16)).u8(7).u8(1).u16(0x3f),
			[positionNode(3, 2), text],
		);
		const last = this.body
			.map(({ rec: { op } }) => op === CH.axisParent || op === CH.plotLayout)
			.lastIndexOf(true);
		check(last >= 0, 'chart-layout-not-supported');
		this.body.splice(last + 1, 0, node(CH.dataTable, new ByteWriter().u16(flags), [legend]));
	}
}

const LABEL_ORDER: readonly number[] = [
	CH.position,
	CH.fontX,
	CH.textRuns,
	CH.reference,
	CH.seriesText,
	CH.frame,
	CH.objectLink,
	CH.dataLabelContents,
	CH.layout,
	CH.textProperties,
];
