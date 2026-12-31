/**
 * Charts of Excel 2, 3 and 4 with the records of Excel 5.0. The drawing of the chart is
 * described in much the same way. What Excel 5.0 has besides: the axes stand in a group of
 * their own, references are formulas, and texts that were put anywhere in the chart, as well
 * as arrows, are objects in it. What a file leaves out is a default that Excel 5.0 writes.
 *
 * @module legacy-excel-old-charts
 */
import { longestSeries } from './legacy-excel-biff5-charts.js';
import { CH, chartRecords, find, findAll, node, parseChart, type ChartNode } from './legacy-excel-chart-records.js';
import type { OldRecord } from './legacy-excel-old-records.js';
import { ByteWriter, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

export interface OldChartContext {
	/** Position of a font of the chart in the new list. */
	font(index: number): number;
	/** The same font in another colour. */
	colored(font: number, rgb: number): number;
	/** The palette place of a colour. */
	index(rgb: number): number;
	format(index: number): number;
	/** The token of a reference to cells by way of the link at a position from 1. */
	reference(link: number, cells: Uint8Array): Uint8Array | undefined;
}

/** Records only these versions have: a reference, the place of a text, and the parts of an arrow. */
export const FLOATING = { reference: 0x1004, place: 0x1037, arrow: 0x102d, arrowHead: 0x102f } as const;
/** Settings of the page of a chart. */
export const PAGE: readonly number[] = [0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x00a1, 0x0033, 0x0012];
const LINK = { title: 1, value: 2, category: 3, data: 4 } as const;
/** Types that a group of series has. */
const TYPES: readonly number[] = [CH.bar, CH.line, CH.pie, CH.area, CH.scatter, CH.radar, CH.surface, CH.radarArea];
const NO_LINE = 5;
/** Size of a chart whose window was an icon, in twips. */
const LEAST = 2000;
const USUAL = { width: 13640, height: 9900 };
const TWIPS_TO_FIXED = 65536 / 20;
const UNITS = 4000;
/** Colour numbers of `OBJ` records: automatic text and window. */
const SYSTEM = { text: 64, window: 65 };
/** Locked and printed, and moves and sizes with the chart. */
const OBJECT_FLAGS = 0x0616;
export const TEXT_FLAG = { automaticColor: 0x01, stacked: 0x08, filled: 0x80, turn: 0x0300 } as const;

const words = (...values: number[]): ByteWriter => values.reduce((out, value) => out.u16(value & 0xffff), new ByteWriter());
const zeros = (size: number): Uint8Array => new Uint8Array(size);
const line = (rgb: number, style: number, weight: number, flags: number): ChartNode => node(CH.lineFormat, new ByteWriter().u32(rgb).u16(style).u16(weight & 0xffff).u16(flags));
const white = (): ChartNode => node(CH.areaFormat, new ByteWriter().u32(0xffffff).u32(0).u16(1).u16(0));
const place = (low: number, high: number): ChartNode => node(CH.position, words(low, high).bytes(zeros(16)));
const noReference = (id = 0): ChartNode => node(CH.reference, words(id | 0x0100, 0, 0, 0));
/** A box with a white background and a thin black line. */
const plainFrame = (): ChartNode => node(CH.frame, words(0, 2), [line(0, 0, -1, 0), white()]);
/** Lines and labels of an axis that says nothing about them. */
const tick = (hidden: boolean): ChartNode =>
	node(CH.tick, new ByteWriter().bytes(Uint8Array.of(hidden ? 2 : 3, 0, 3, 1)).bytes(zeros(20)).u16(hidden ? 0x23 : 0x20));

/** Records of a chart from `BOF` to `EOF`, without both. Throws `XlsRefusal` for one that cannot be converted. */
export function convertOldChart(records: readonly OldRecord[], context: OldChartContext): OldRecord[] {
	const root = parseChart(records.filter(({ op }) => op >= 0x1000 && op < 0x1100).map(({ op, data }) => ({ op, data })));
	const chart = find(root, CH.chart);
	if (!chart?.children || chart.rec.data.length < 16) return refuse('chart-layout-not-supported');
	return new Conversion(context, records, chart).run();
}

class Conversion {
	readonly #size: { width: number; height: number };
	readonly #drawn: XlsRec[] = [];
	#objects = 0;

	constructor(
		private readonly context: OldChartContext,
		private readonly records: readonly OldRecord[],
		private readonly chart: ChartNode,
	) {
		const view = viewOf(chart.rec.data);
		this.#size = { width: view.getInt32(8, true), height: view.getInt32(12, true) };
	}

	run(): OldRecord[] {
		const list = this.chart.children!;
		const groups = findAll(list, CH.chartFormat);
		if (!groups.length || groups.length > 2 || groups.some(({ children }) => !children)) refuse('chart-layout-not-supported');
		// Without a list of its own the second group has the later half of the series.
		const count = findAll(list, CH.series).length;
		const listed = groups[1] && find(groups[1].children, CH.seriesList);
		const second = listed ? seriesNumbers(listed.rec.data) : Array.from({ length: count >> 1 }, (_, i) => count - 1 - i);
		const overlaid = new Set(groups[1] ? second : []);
		const frame = find(list, CH.frame);
		const body: ChartNode[] = [frame ? this.#frame(frame) : plainFrame()];
		findAll(list, CH.series).forEach((series, i) => body.push(this.#series(series, i, overlaid.has(i) ? 1 : 0)));
		body.push(node(CH.sheetProperties, words(0x01, 0)));
		const defaults = groups[0]!.children!.flatMap((item, i, all) => (item.rec.op === CH.defaultText && all[i + 1]?.rec.op === CH.text ? [all[i + 1]!] : []));
		if (defaults[0]) for (const id of [2, 3]) body.push(node(CH.defaultText, words(id)), this.#text(defaults[0], undefined));
		body.push(node(CH.axesUsed, words(groups.length)));
		groups.forEach((group, i) => body.push(this.#axes(group, i)));
		for (const item of list) {
			if (item.rec.op === CH.text) {
				if (find(item.children, CH.objectLink)) body.push(this.#text(item, item));
				else this.#float(item);
			} else if (item.rec.op === FLOATING.arrow) this.#arrow(item);
		}
		const small = Math.min(this.#size.width, this.#size.height) < LEAST;
		const { width, height } = small ? USUAL : this.#size;
		const area = new ByteWriter().u32(0).u32(0).u32(Math.round(width * TWIPS_TO_FIXED)).u32(Math.round(height * TWIPS_TO_FIXED));
		return [
			...this.records.filter(({ op }) => PAGE.includes(op)),
			...this.#drawn,
			...chartRecords([node(CH.units, words(0)), node(CH.chart, area, body)]),
			...this.#values(),
		];
	}

	/** The values of the series, as cells below each other: those of all categories first. */
	#values(): OldRecord[] {
		const list = this.chart.children!;
		const rows = longestSeries(findAll(list, CH.series));
		// Excel 2 leaves twice the room when there are two groups of series.
		const cells = this.records.find(({ op }) => op === 0x0000 || op === 0x0200);
		const wide = rows > 0 && cells?.op === 0x0000 && cells.data.length === 8 && viewOf(cells.data).getUint16(2, true) === rows * 4;
		return this.records.flatMap(({ op, data }) => {
			const kind = [0x0203, 0x0204, 0x0205].includes(op) ? op & 0xff : [0x0003, 0x0004, 0x0005].includes(op) ? op : 0;
			if (!kind) return [];
			const [short, from] = [op < 0x0100, op < 0x0100 ? 7 : 6];
			if (data.length < from) return [];
			const row = viewOf(data).getUint16(0, true);
			const head = new ByteWriter().u16(wide && row >= rows * 2 ? row - rows : row).bytes(data.subarray(2, 4)).u16(0);
			const rest = data.subarray(from);
			if (kind === 3 && rest.length >= 8) return [{ op: 0x0203, data: head.bytes(rest.subarray(0, 8)).done() }];
			if (kind === 5 && rest.length >= 2) return [{ op: 0x0205, data: head.bytes(rest.subarray(0, 2)).done() }];
			if (kind !== 4 || rest.length < 2) return [];
			const count = short ? rest[0]! : viewOf(rest).getUint16(0, true);
			const text = rest.subarray(short ? 1 : 2).subarray(0, count);
			return [{ op: 0x0204, data: head.u16(text.length).bytes(text).done() }];
		});
	}

	#series({ rec: { data }, children }: ChartNode, index: number, group: number): ChartNode {
		const list = (children ?? []).map((item) => {
			const { op, data: own } = item.rec;
			// The number of the series follows its position.
			if (op === CH.dataFormat) return node(op, new ByteWriter().bytes(own.subarray(0, 4)).u16(own.length < 6 ? index : viewOf(own).getUint16(4, true)).u16(0), this.#all(item.children));
			return this.#one(item);
		});
		return node(CH.series, new ByteWriter().bytes(data.subarray(0, 8)).bytes(zeros(Math.max(0, 8 - data.length))).u16(1).u16(0), [...list, node(CH.seriesToGroup, words(group))]);
	}

	/** The axes with their titles, the plot area and the series drawn on them. */
	#axes({ rec: { data }, children }: ChartNode, index: number): ChartNode {
		const list = children!;
		const inside: ChartNode[] = [place(2, 2), ...findAll(list, CH.axis).map((axis) => this.#axis(axis))];
		const group: ChartNode[] = [];
		list.forEach((item, i) => {
			const { op } = item.rec;
			if (op === CH.axis || op === CH.defaultText || op === CH.seriesList) return;
			if (op === CH.text) {
				if (list[i - 1]?.rec.op === CH.defaultText) return;
				if (find(item.children, CH.objectLink)) inside.push(this.#text(item, item));
				else this.#float(item);
			} else if (op === FLOATING.arrow) this.#arrow(item);
			else if (op === CH.plotArea) inside.push(node(op));
			else if (op === CH.frame) {
				if (list[i - 1]?.rec.op === CH.plotArea) inside.push(this.#frame(item));
			} else if (op === CH.legend) group.push(this.#legend(item));
			else group.push(this.#one(item));
		});
		if (!group.some(({ rec: { op } }) => TYPES.includes(op))) refuse('chart-layout-not-supported');
		const flags = data.length >= 18 ? viewOf(data).getUint16(16, true) : 0;
		inside.push(node(CH.chartFormat, new ByteWriter().bytes(zeros(16)).u16(flags).u16(index), group));
		return node(CH.axisParent, words(index).bytes(zeros(16)), inside);
	}

	#axis({ rec: { data }, children = [] }: ChartNode): ChartNode {
		const lines = children.flatMap((item, i) => {
			if (item.rec.op !== CH.axisLine || children[i + 1]?.rec.op !== CH.lineFormat) return [];
			const own = children[i + 1]!.rec.data;
			if (own.length < 10) refuse('malformed-records');
			return [{ id: item.rec.data[0] ?? 0, own, none: own[4] === NO_LINE && !(own[8]! & 1) }];
		});
		const hidden = lines.some(({ id, none }) => id === 0 && none);
		const type = data[0] ?? 0;
		const out: ChartNode[] = [];
		const [scale, steps] = [find(children, CH.valueRange), find(children, CH.catSerRange)];
		if (scale) out.push(this.#one(scale));
		if (steps) out.push(this.#one(steps));
		// An axis of categories counts them, one of values begins and ends where they do.
		if (!scale && !steps) out.push(type === 0 && !this.#scatter ? node(CH.catSerRange, words(1, 1, 1, 1)) : node(CH.valueRange, new ByteWriter().bytes(zeros(40)).u16(0x011f)));
		const marks = find(children, CH.tick);
		out.push(marks ? this.#one(marks) : tick(hidden));
		out.push(this.#font(children));
		if (!lines.some(({ id }) => id === 0)) out.push(node(CH.axisLine, words(0)), line(0, 0, -1, 4));
		for (const { id, own, none } of lines) {
			const next = new Uint8Array(own.subarray(0, 10));
			// The line of an axis says whether there is an axis.
			if (id === 0 && !none) next[8]! |= 4;
			out.push(node(CH.axisLine, words(id)), node(CH.lineFormat, next));
		}
		return node(CH.axis, new ByteWriter().u16(type).bytes(zeros(16)), out);
	}
	get #scatter(): boolean {
		return find(this.chart.children, CH.chartFormat)!.children!.some(({ rec: { op } }) => op === CH.scatter);
	}

	#legend({ rec: { data }, children = [] }: ChartNode): ChartNode {
		if (data.length < 20) refuse('malformed-records');
		const type = data[16]!;
		const frame = find(children, CH.frame);
		const text = find(children, CH.text);
		const upright = type === 1 || type === 3 || type === 4;
		// Its place is that of its type; Excel 16 does not keep another one either.
		const own = new ByteWriter().bytes(zeros(16)).u8(type).u8(1).u16(0x0f | (upright ? 0x10 : 0));
		return node(CH.legend, own, [
			place(5, 2),
			text ? this.#text(text, undefined) : node(CH.text, new ByteWriter().bytes(Uint8Array.of(2, 2, 1)).bytes(zeros(21)).u16(0x31), [place(2, 2), this.#font([]), noReference()]),
			frame ? this.#frame(frame) : plainFrame(),
		]);
	}

	/** A text that belongs to a part of the chart, or with no `link` the default for texts. */
	#text({ rec: { data }, children = [] }: ChartNode, link: ChartNode | undefined): ChartNode {
		if (data.length < 26) refuse('malformed-records');
		const own = new Uint8Array(26);
		own.set(data.subarray(0, 8));
		viewOf(own).setUint16(24, turned(viewOf(data).getUint16(24, true)), true);
		const [source, value, frame, target] = [FLOATING.reference, CH.seriesText, CH.frame, CH.objectLink].map((op) => find(children, op));
		return node(CH.text, own, [
			place(2, 2),
			this.#font(children),
			source ? this.#one(source) : noReference(),
			...(value ? [this.#one(value)] : []),
			...(frame ? [this.#frame(frame)] : []),
			...(link && target ? [this.#one(target)] : []),
		]);
	}

	#font(list: readonly ChartNode[]): ChartNode {
		const own = find(list, CH.fontX)?.rec.data;
		return node(CH.fontX, words(this.context.font(own && own.length >= 2 ? viewOf(own).getUint16(0, true) : 0)));
	}

	#frame({ rec: { data }, children = [] }: ChartNode): ChartNode {
		const [border, area] = [find(children, CH.lineFormat), find(children, CH.areaFormat)];
		return node(CH.frame, new ByteWriter().bytes(data.subarray(0, 4)).bytes(zeros(Math.max(0, 4 - data.length))), [
			border ? this.#one(border) : line(0, 0, -1, 0),
			area ? this.#one(area) : white(),
		]);
	}

	#all(list: readonly ChartNode[] | undefined): ChartNode[] | undefined {
		return list?.map((item) => this.#one(item));
	}

	/** A record that has the same data in Excel 5.0, or a reference. */
	#one({ rec: { op, data }, children }: ChartNode): ChartNode {
		if (op === FLOATING.reference) return this.#reference(data);
		if (op === CH.fontX) return this.#font([node(op, data)]);
		if (op === CH.text) return this.#text({ rec: { op, data }, tail: [], ...(children ? { children } : {}) }, undefined);
		if (op === CH.frame) return this.#frame({ rec: { op, data }, tail: [], ...(children ? { children } : {}) });
		if (op === CH.numberFormat && data.length >= 2) return node(op, words(this.context.format(viewOf(data).getUint16(0, true))));
		return node(op, data, this.#all(children));
	}

	#reference(data: Uint8Array): ChartNode {
		if (data.length < 5) return refuse('malformed-records');
		const [id, kind, flags] = [data[0]!, data[1]!, viewOf(data).getUint16(2, true)];
		const head = (type: number): ByteWriter => new ByteWriter().u8(id).u8(type).u16(flags & 1).u16(this.context.format(data[4]!));
		if (kind < 2) return node(CH.reference, head(kind).u16(0));
		const from = 8 + (data[7] ?? 0);
		const cells = data.subarray(from, from + 6);
		if (cells.length < 6) return refuse('malformed-records');
		const token = this.context.reference(viewOf(data).getUint16(5, true), cells) ?? refuse('chart-reference-not-convertible');
		return node(CH.reference, head(2).u16(token.length).bytes(token));
	}

	/** The formula of a text box for the cell that a text shows. */
	#linked(children: readonly ChartNode[]): Uint8Array {
		const source = find(children, FLOATING.reference);
		const { data } = (source ? this.#one(source) : noReference()).rec;
		if (data[1] !== 2) return zeros(0);
		const token = data.subarray(8);
		const out = new ByteWriter().u16(token.length).u32(0).bytes(token);
		return (out.length % 2 ? out.u8(0) : out).done();
	}

	/** Fractions of the chart, counted from its lower left corner, as places from the upper left. */
	#corners(left: number, bottom: number, right: number, top: number): Uint8Array {
		const out = new ByteWriter();
		for (const [value, size] of [[left, this.#size.width], [this.#size.height - top, this.#size.height], [right, this.#size.width], [this.#size.height - bottom, this.#size.height]] as const)
			out.u16(0).u16(Math.round(Math.max(0, Math.min(1, value / Math.max(1, size))) * UNITS));
		return out.done();
	}

	#object(type: number, corners: Uint8Array, body: Uint8Array): void {
		const id = ++this.#objects;
		const head = new ByteWriter().u32(id).u16(type).u16(id).u16(OBJECT_FLAGS);
		this.#drawn.push({ op: 0x005d, data: head.bytes(corners).bytes(zeros(8)).bytes(body).done() });
	}

	#border(border: Uint8Array | undefined): number[] {
		if (!border || border.length < 10) return [8, 0xff, 1, 0];
		const view = viewOf(border);
		if (border[8]! & 1) return [SYSTEM.text, 0, 0, 0];
		const style = view.getUint16(4, true);
		if (style === NO_LINE) return [8, 0xff, 1, 0];
		return [this.context.index(view.getUint32(0, true)), style, Math.max(0, Math.min(3, view.getInt16(6, true) + 1)), 0];
	}

	/** A text that someone put anywhere in the chart is a text box. */
	#float({ rec: { data }, children = [] }: ChartNode): void {
		const text = find(children, CH.seriesText)?.rec.data;
		if (data.length < 26) refuse('malformed-records');
		if (!text || text.length < 3 || !text[2]) return;
		const view = viewOf(data);
		const flags = view.getUint16(24, true);
		const [x, y, width, height] = [8, 12, 16, 20].map((at) => view.getInt32(at, true)) as [number, number, number, number];
		// The box moves into the chart as a whole.
		const inside = (at: number, size: number, whole: number): number => Math.max(0, Math.min(at, whole - size));
		const [wide, high] = [Math.min(Math.max(0, width), this.#size.width), Math.min(Math.max(0, height), this.#size.height)];
		const [left, bottom] = [inside(x, wide, this.#size.width), inside(y, high, this.#size.height)];
		const frame = find(children, CH.frame);
		const own = find(children, CH.fontX)?.rec.data;
		const font = this.context.font(own && own.length >= 2 ? viewOf(own).getUint16(0, true) : 0);
		const characters = text.subarray(3, 3 + text[2]);
		const cell = this.#linked(children);
		const [across, down] = [[1, 2, 3, 4][data[0]! - 1] ?? 1, [1, 2, 3, 2][data[1]! - 1] ?? 1];
		const turn = (turned(flags) & TEXT_FLAG.turn) >>> 8;
		const body = new ByteWriter()
			.bytes(Uint8Array.from(flags & TEXT_FLAG.filled ? [9, SYSTEM.window, 1, 0] : [9, 9, 0, 0]))
			.bytes(Uint8Array.from(this.#border(find(frame?.children, CH.lineFormat)?.rec.data)))
			.u16((frame?.rec.data[0] ?? 0) === 4 ? 2 : 0)
			.u16(characters.length).u16(0).u16(16).u32(0)
			.u16((across << 1) | (down << 4) | 0x200).u16(turn).u16(0).u16(cell.length).u32(0).u32(0);
		body.bytes(characters);
		if (characters.length % 2) body.u8(0);
		body.bytes(cell);
		body.u16(0).u16(flags & TEXT_FLAG.automaticColor ? font : this.context.colored(font, view.getUint32(4, true))).u32(0);
		body.u16(characters.length).u16(font).u32(0);
		this.#object(6, this.#corners(left, bottom, left + wide, bottom + high), body.done());
	}

	#arrow({ rec: { data }, children = [] }: ChartNode): void {
		if (data.length < 16) refuse('malformed-records');
		const view = viewOf(data);
		const [x1, y1, x2, y2] = [0, 4, 8, 12].map((at) => view.getInt32(at, true)) as [number, number, number, number];
		const corner = x1 <= x2 ? (y1 >= y2 ? 0 : 3) : y1 >= y2 ? 1 : 2;
		const [style = 0, width = 1, length = 1] = find(children, FLOATING.arrowHead)?.rec.data ?? [];
		const head = width > 2 || length > 2 ? 0x0110 : (style === 2 ? 1 : 2) | (width << 4) | (length << 8);
		const body = new ByteWriter().bytes(Uint8Array.from(this.#border(find(children, CH.lineFormat)?.rec.data ?? words(0, 0, 0, 0, 0).done()))).u16(head).u8(corner).u8(0);
		this.#object(1, this.#corners(Math.min(x1, x2), Math.min(y1, y2), Math.max(x1, x2), Math.max(y1, y2)), body.done());
	}
}

/** Text from top to bottom has a flag of its own besides the turn. */
const turned = (flags: number): number => (flags & TEXT_FLAG.stacked && !(flags & TEXT_FLAG.turn) ? flags | 0x0100 : flags);

/** Series of the second group, by position. */
function seriesNumbers(data: Uint8Array | undefined): number[] {
	if (!data || data.length < 2) return [];
	const view = viewOf(data);
	const count = Math.min(view.getUint16(0, true), (data.length - 2) >> 1);
	return Array.from({ length: count }, (_, i) => view.getUint16(2 + i * 2, true));
}
