/**
 * Charts of Excel 5.0 with the records of Excel 3 and 4: the reverse of `legacy-excel-old-charts`.
 * Texts and arrows that stand anywhere in the chart are records of it, a second type is an overlay
 * with axes of its own, and references name a link instead of being formulas.
 *
 * @module legacy-excel-old-write-charts
 */
import { CH, chartRecords, find, findAll, node, parseChart, type ChartNode } from './legacy-excel-chart-records.js';
import { FLOATING, PAGE, TEXT_FLAG } from './legacy-excel-old-charts.js';
import type { OldVersion } from './legacy-excel-old-records.js';
import { OLD_TYPE } from './legacy-excel-old-write-objects.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

export interface OldChartTarget {
	/** Position of a font. */
	font(index: number): number;
	/** Position of a number format. */
	format(id: number): number;
	/** The colour at a place of the palette, with red in its lowest byte. */
	rgb(index: number): number;
	/** Position of the link to the cells of a sheet or file, or undefined where it cannot be written. */
	link(index: number, tab: number): number | undefined;
	lose(part: string): void;
}

/** Types and parts that came with Excel 4. */
const FOURTH = new Set<number>([CH.radar, CH.surface, CH.radarArea]);
const TYPES: readonly number[] = [CH.bar, CH.line, CH.pie, CH.area, CH.scatter, CH.radar, CH.surface, CH.radarArea];
const CELLS = new Set([0x0201, 0x0203, 0x0204, 0x0205]);
const TWIPS_TO_FIXED = 65536 / 20;
const UNITS = 4000;
const NO_LINE = 5;
/** Bits of lines: automatic, and for the line of an axis that there is an axis. */
const LINE = { automatic: 1, axis: 4 } as const;
const ARROW_LEFT = new Set([1, 2]);
const ARROW_UP = new Set([2, 3]);

const words = (...values: number[]): ByteWriter => values.reduce((out, value) => out.u16(value & 0xffff), new ByteWriter());
const zeros = (size: number): Uint8Array => new Uint8Array(size);
const place = (x: number, y: number, width: number, height: number): ByteWriter => [x, y, width, height].reduce((out, value) => out.u32(Math.round(value) >>> 0), new ByteWriter());
const noReference = (id = 0): ChartNode => node(FLOATING.reference, [id, 1, 0, 0, 0, 0, 0, 0]);

/** Where records have their flag for automatic colours and the colours themselves. The second one of a fill belongs to its pattern. */
const COLORS: Readonly<Record<number, readonly [flags: number, ...colors: number[]]>> = {
	[CH.lineFormat]: [8, 0],
	[CH.areaFormat]: [10, 0, 4],
	[CH.markerFormat]: [10, 0, 4],
};

/** Fonts, number formats and colours, as `RRGGBB`, that the charts of Excel 5.0 use. */
export function chartParts(records: readonly XlsRec[]): { fonts: number[]; formats: number[]; colors: string[] } {
	const [fonts, formats, colors] = [[] as number[], [] as number[], [] as string[]];
	for (const { op, data } of records) {
		if (data.length < 2) continue;
		const [flags, ...places] = COLORS[op] ?? [];
		if (flags !== undefined && flags < data.length && !(data[flags]! & 1) && !(op === CH.lineFormat && data[4] === NO_LINE)) {
			const shown = op === CH.areaFormat ? places.slice(0, Math.min(2, data[8]!)) : places;
			for (const at of shown) colors.push([...data.subarray(at, at + 3)].map((value) => value.toString(16).padStart(2, '0')).join('').toUpperCase());
		}
		if (op === CH.fontX) fonts.push(viewOf(data).getUint16(0, true));
		else if (op === CH.reference && data.length >= 6 && data[2]! & 1) formats.push(viewOf(data).getUint16(4, true));
	}
	return { fonts, formats, colors };
}

/** Records of a chart between its lists of links and `EOF`. Throws `XlsRefusal` for one without a form here. */
export function writeOldChart(records: readonly XlsRec[], version: OldVersion, target: OldChartTarget): XlsRec[] {
	return new Conversion(records, version, target).run();
}

/** The settings of the page, which stand before the links. */
export const oldChartPage = (records: readonly XlsRec[], version: OldVersion): XlsRec[] =>
	records.flatMap(({ op, data }) => (!PAGE.includes(op) || (op === 0x00a1 && version < 4) ? [] : [rec(op, op === 0x00a1 ? data.slice(0, 12) : data)]));

class Conversion {
	readonly #chart: ChartNode;
	readonly #size: { width: number; height: number };

	constructor(
		private readonly records: readonly XlsRec[],
		private readonly version: OldVersion,
		private readonly target: OldChartTarget,
	) {
		this.#chart = find(parseChart(records.filter(({ op }) => op >= 0x1000 && op < 0x1100)), CH.chart) ?? refuse('chart-layout-not-supported');
		if (!this.#chart.children || this.#chart.rec.data.length < 16) refuse('chart-layout-not-supported');
		const view = viewOf(this.#chart.rec.data);
		this.#size = { width: Math.round(view.getInt32(8, true) / TWIPS_TO_FIXED), height: Math.round(view.getInt32(12, true) / TWIPS_TO_FIXED) };
	}

	run(): XlsRec[] {
		const list = this.#chart.children!;
		const axes = findAll(list, CH.axisParent);
		const groups = axes.flatMap((parent) => findAll(parent.children, CH.chartFormat).map((group) => ({ parent, group })));
		if (!groups.length || groups.length > 2) refuse('chart-types-not-supported');
		if (groups[1] && groups[1].parent === groups[0]!.parent) this.target.lose('axes that two types of a chart share');
		const all = findAll(list, CH.series);
		// Lines and bars that later versions add to a series are series too.
		const series = all.filter(({ children }) => !find(children, CH.seriesParent));
		if (series.length < all.length) this.target.lose('trend lines and error bars');
		const numbers = groups.map(({ group }) => (group.rec.data.length >= 20 ? viewOf(group.rec.data).getUint16(18, true) : 0));
		const second = series.flatMap(({ children }, i) => {
			const own = find(children, CH.seriesToGroup)?.rec.data;
			return groups[1] && own && own.length >= 2 && viewOf(own).getUint16(0, true) === numbers[1] ? [i] : [];
		});
		if (viewOf(find(list, CH.sheetProperties)?.rec.data ?? zeros(4)).getUint16(2, true) & 0xff) this.target.lose('other ways to plot empty cells');
		const frame = find(list, CH.frame);
		const body: ChartNode[] = [
			...(frame ? [this.#frame(frame)] : []),
			...series.map((item, i) => this.#series(item, i)),
			...groups.map(({ parent, group }, i) => this.#group(parent, group, i && parent === groups[0]!.parent ? 2 : i, i ? second : undefined)),
			// Values that a label shows and titles belong to the chart, those of axes to their group.
			...findAll(list, CH.text).flatMap((text) => (find(text.children, CH.objectLink) ? [this.#text(text)] : [])),
			...this.#drawn(),
		];
		return [
			...chartRecords([node(CH.units, words(0)), node(CH.chart, place(0, 0, this.#size.width, this.#size.height), body)]),
			...this.#values(series.length),
		];
	}

	/** The stored values, without those of series that are left out. */
	#values(count: number): XlsRec[] {
		return this.records.flatMap(({ op, data }) => {
			if (op === 0x0200 || op === 0x0000) return [rec(0x0200, data)];
			return CELLS.has(op) && viewOf(data).getUint16(2, true) < count ? [rec(op, data)] : [];
		});
	}

	#series({ rec: { data }, children = [] }: ChartNode, index: number): ChartNode {
		const list = children.flatMap((item) => {
			const { op, data: own } = item.rec;
			if (op === CH.seriesToGroup) return [];
			// The number of the series follows its position.
			if (op === CH.dataFormat && own.length >= 4) return [node(op, new ByteWriter().bytes(own.subarray(0, 2)).u16(index).u16(index).u16(0), this.#all(item.children))];
			return this.#one(item);
		});
		return node(CH.series, data.slice(0, 8), list);
	}

	/** A type with its legend and axes. `kind` is 0 for the first, 1 for an overlay and 2 for one on the axes of the first. */
	#group(parent: ChartNode, group: ChartNode, kind: number, series: readonly number[] | undefined): ChartNode {
		const parts = group.children ?? refuse('chart-layout-not-supported');
		const type = parts.find(({ rec: { op } }) => TYPES.includes(op)) ?? refuse('chart-layout-not-supported');
		if (this.version === 3 && FOURTH.has(type.rec.op)) refuse('chart-types-not-supported');
		const out: ChartNode[] = [];
		parts.forEach((item, i) => {
			const { op, data } = item.rec;
			if (op === CH.pie) {
				if (data.length >= 4 && viewOf(data).getUint16(2, true)) this.target.lose('holes of doughnut charts');
				out.push(node(op, data.slice(0, 2)));
			} else if (op === CH.legend) out.push(this.#legend(item));
			else if (op === CH.seriesList) return;
			else if (op === CH.dropBar && this.version === 3) this.target.lose('up and down bars');
			else if (op === CH.text && parts[i - 1]?.rec.op !== CH.defaultText) return;
			else out.push(...this.#one(item));
		});
		if (series) out.push(node(CH.seriesList, words(series.length, ...series)));
		else if (!parts.some(({ rec: { op } }) => op === CH.defaultText)) {
			const texts = this.#chart.children!;
			const at = texts.findIndex(({ rec }, i) => rec.op === CH.defaultText && rec.data[0] === 2 && texts[i + 1]?.rec.op === CH.text);
			if (at >= 0) out.push(node(CH.defaultText, words(2)), this.#text(texts[at + 1]!));
		}
		const around = kind === 2 ? [] : (parent.children ?? []);
		for (const [i, item] of around.entries()) {
			const { op } = item.rec;
			if (op === CH.axis) out.push(this.#axis(item));
			else if (op === CH.text && find(item.children, CH.objectLink)) out.push(this.#text(item));
			else if (op === CH.plotArea) out.push(node(op));
			else if (op === CH.frame && around[i - 1]?.rec.op === CH.plotArea) out.push(this.#frame(item));
		}
		const flags = group.rec.data.length >= 18 ? viewOf(group.rec.data).getUint16(16, true) : 0;
		return node(CH.chartFormat, new ByteWriter().bytes(zeros(16)).u16(flags), out);
	}

	#axis({ rec: { data }, children = [] }: ChartNode): ChartNode {
		const out: ChartNode[] = [];
		children.forEach((item, i) => {
			const { op, data: own } = item.rec;
			const part = children[i - 1]?.rec.op === CH.axisLine ? children[i - 1]!.rec.data[0] : undefined;
			if (op === CH.numberFormat) {
				if (own[0] || own[1]) this.target.lose('number formats of axes');
			} else if (op === CH.lineFormat && own.length >= 10) {
				const next = own.slice(0, 10);
				// The line of an axis is there when the axis is. A hidden axis has none.
				if (part === 0 && !(next[8]! & LINE.axis)) [next[4], next[5]] = [NO_LINE, 0];
				next[8]! &= part === 0 && !(own[8]! & LINE.axis) ? ~(LINE.axis | LINE.automatic) : ~LINE.axis;
				out.push(node(op, next));
			} else if (op === CH.areaFormat) this.target.lose('fills of walls and floors');
			else if (op !== CH.position) out.push(...this.#one(item));
		});
		return node(CH.axis, new ByteWriter().bytes(data.subarray(0, 2)).bytes(zeros(16)), out);
	}

	#legend({ rec: { data }, children = [] }: ChartNode): ChartNode {
		if (data.length < 20) refuse('malformed-records');
		const [text, frame] = [find(children, CH.text), find(children, CH.frame)];
		return node(CH.legend, data.slice(0, 20), [...(text ? [this.#text(text)] : []), ...(frame ? [this.#frame(frame)] : [])]);
	}

	/** A text that belongs to a part of the chart, or the default for texts. */
	#text({ rec: { data }, children = [] }: ChartNode): ChartNode {
		if (data.length < 26) refuse('malformed-records');
		const list = children.flatMap((item) => {
			if (item.rec.op === CH.textRuns) {
				this.target.lose('fonts of parts of a text');
				return [];
			}
			return item.rec.op === CH.position ? [] : this.#one(item);
		});
		return node(CH.text, new ByteWriter().bytes(data.subarray(0, 8)).bytes(zeros(16)).bytes(data.subarray(24, 26)), list);
	}

	#frame({ rec: { data }, children = [] }: ChartNode): ChartNode {
		return node(CH.frame, data.slice(0, 4), children.flatMap((item) => (item.rec.op === CH.position ? [] : this.#one(item))));
	}

	#all(list: readonly ChartNode[] | undefined): ChartNode[] | undefined {
		return list?.flatMap((item) => this.#one(item));
	}

	/** A record that has the same data here, or a reference. */
	#one(item: ChartNode): ChartNode[] {
		const { rec: { op, data }, children } = item;
		if (op === CH.reference) return [this.#reference(data)];
		if (op === CH.text) return [this.#text(item)];
		if (op === CH.frame) return [this.#frame(item)];
		if (op === CH.position || op === CH.numberFormat) return [];
		if (op === CH.fontX && data.length >= 2) return [node(op, words(this.target.font(viewOf(data).getUint16(0, true))))];
		// Everything after that came with Excel 5.0.
		if (op >= CH.axisParent) return [];
		return [node(op, data, this.#all(children))];
	}

	/** A reference to cells of one sheet. Others stay as the values that the chart has. */
	#reference(data: Uint8Array): ChartNode {
		if (data.length < 8) return refuse('malformed-records');
		const view = viewOf(data);
		const [id, kind, own] = [data[0]!, data[1]!, view.getUint16(2, true) & 1];
		const format = own ? this.target.format(view.getUint16(4, true)) : 0;
		const head = (type: number): ByteWriter => new ByteWriter().u8(id).u8(type).u16(own).u8(format);
		if (kind !== 2) return node(FLOATING.reference, head(kind).bytes(zeros(3)));
		const token = data.subarray(8, 8 + view.getUint16(6, true));
		const [single, area] = [token.length === 18 && (token[0]! & 0x1f) === 0x1a, token.length === 21 && (token[0]! & 0x1f) === 0x1b];
		if (token.length && (single || area)) {
			const fields = viewOf(token);
			const [first, last] = [fields.getUint16(11, true), fields.getUint16(13, true)];
			const link = first === last || fields.getInt16(1, true) > 0 ? this.target.link(fields.getInt16(1, true), first) : undefined;
			const cells = single ? [token[15]!, token[16]!, token[15]!, token[16]!, token[17]!, token[17]!] : token.subarray(15, 21);
			// Relative parts would be bits in the rows.
			if (link && !((cells[1]! | cells[3]!) & 0xc0)) return node(FLOATING.reference, head(2).u16(link).u8(0).bytes(Uint8Array.from(cells)));
		}
		if (token.length) this.target.lose('references of charts, only their values kept');
		return noReference(id);
	}

	/** Text boxes and arrows in the chart. Others have no form. */
	#drawn(): ChartNode[] {
		return this.records.flatMap((record) => {
			const { op, data } = record;
			if (op !== 0x005d) return [];
			const type = data.length > 34 ? viewOf(data).getUint16(4, true) : -1;
			const made = type === OLD_TYPE.line ? this.#arrow(data) : type === OLD_TYPE.text ? this.#float(record) : undefined;
			if (!made) this.target.lose('drawings in charts');
			return made ?? [];
		});
	}

	/** Left, upper, right and lower side in twips, the vertical ones from the bottom of the chart. */
	#sides(data: Uint8Array): [left: number, top: number, right: number, bottom: number] {
		const at = (offset: number, size: number): number => (viewOf(data).getUint16(offset, true) / UNITS) * size;
		const { width, height } = this.#size;
		return [at(12, width), height - at(16, height), at(20, width), height - at(24, height)];
	}

	#border(data: Uint8Array): ChartNode {
		const [color = 0, style = 0, width = 0, automatic = 0] = data;
		const none = style === 0xff;
		const rgb = automatic & 1 || color >= 0x40 ? 0 : this.target.rgb(color);
		return node(CH.lineFormat, new ByteWriter().u32(rgb).u16(none ? NO_LINE : style).u16((width - 1) & 0xffff).u16(automatic & 1));
	}

	#arrow(data: Uint8Array): ChartNode[] | undefined {
		if (data.length < 42) return undefined;
		const [left, top, right, bottom] = this.#sides(data);
		const [head, corner] = [viewOf(data).getUint16(38, true), data[40]!];
		const [x, y] = [ARROW_LEFT.has(corner) ? [right, left] : [left, right], ARROW_UP.has(corner) ? [bottom, top] : [top, bottom]] as const;
		const style = head & 0x0f;
		if (style > 2) this.target.lose('arrowheads at both ends of a line');
		// A line without a head has one of no size.
		const shape = style ? [style & 1 ? 2 : 1, (head >>> 4) & 0x0f, (head >>> 8) & 0x0f, 0] : [1, 3, 3, 0];
		return [node(FLOATING.arrow, place(x[0]!, y[0]!, x[1]!, y[1]!).u16(0), [this.#border(data.subarray(34, 38)), node(FLOATING.arrowHead, shape)])];
	}

	#float(record: XlsRec): ChartNode[] | undefined {
		const { data } = record;
		if (data.length < 70) return undefined;
		const view = viewOf(data);
		const [length, runs, align, turn, link] = [44, 48, 54, 56, 60].map((at) => view.getUint16(at, true)) as [number, number, number, number, number];
		const name = data[30]! ? 1 + data[30]! : 0;
		const macro = view.getUint16(26, true);
		const from = 70 + name + (name & 1) + macro + (macro & 1);
		if (from + Math.min(length, 255) > data.length) return undefined;
		if (length > 255) this.target.lose('text past 255 characters');
		const [left, top, right, bottom] = this.#sides(data);
		const across = (align >>> 1) & 7;
		const down = (align >>> 4) & 7;
		const first = data.length - runs;
		const font = runs >= 8 && first >= from ? view.getUint16(first + 2, true) : 0;
		if (runs > 16) this.target.lose('fonts of parts of a text');
		const filled = data[36] ? TEXT_FLAG.filled : 0;
		// The font has the colour.
		const flags = TEXT_FLAG.automaticColor | filled | (turn === 1 ? TEXT_FLAG.stacked : (turn & 3) << 8);
		const text = data.subarray(from, from + Math.min(length, 255));
		const source = link ? this.#linked(data.subarray(first - link, first)) : undefined;
		const shadow = view.getUint16(42, true) & 2;
		const area = this.#area(data.subarray(34, 38));
		// Excel 16 shows the background of such a text in white, whatever its colour.
		if (filled && !(data[37]! & 1) && viewOf(area.rec.data).getUint32(0, true) !== 0xffffff) this.target.lose('background colours of texts in charts');
		return [
			node(CH.text, new ByteWriter().u8(Math.min(3, Math.max(1, across))).u8(Math.min(3, Math.max(1, down))).u16(1).u32(0).bytes(place(left, bottom, right - left, top - bottom).done()).u16(flags), [
				node(CH.fontX, words(this.target.font(font))),
				source ?? noReference(),
				node(CH.seriesText, new ByteWriter().u16(0).u8(text.length).bytes(text)),
				node(CH.frame, words(shadow ? 4 : 0, 0), [this.#border(data.subarray(38, 42)), area]),
			]),
		];
	}

	#area(data: Uint8Array): ChartNode {
		const [back = 9, fore = 9, pattern = 0, automatic = 0] = data;
		const rgb = (index: number): number => (index === 0x40 ? 0 : index > 0x40 ? 0xffffff : this.target.rgb(index));
		return node(CH.areaFormat, new ByteWriter().u32(rgb(fore)).u32(rgb(back)).u16(pattern).u16(automatic & 1));
	}

	/** The cell that a text box shows, from the formula in its record. */
	#linked(data: Uint8Array): ChartNode {
		const size = data.length >= 6 ? viewOf(data).getUint16(0, true) & 0x7fff : 0;
		return this.#reference(new ByteWriter().u8(0).u8(2).u16(0).u16(0).u16(size).bytes(data.subarray(6, 6 + size)).done());
	}
}
