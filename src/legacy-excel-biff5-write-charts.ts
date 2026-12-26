/**
 * Charts of BIFF8 in the form of Excel 5.0/95: the same records without what came
 * later, and the values of the chart below each other.
 *
 * @module legacy-excel-biff5-write-charts
 */
import { biff5Formula, type Biff5Links } from './legacy-excel-biff5-formulas.js';
import { LOST_COLORS, type Biff5Losses } from './legacy-excel-biff5-losses.js';
import { longestSeries } from './legacy-excel-biff5-charts.js';
import { CH, chartBody, chartRecords, field, find, findAll, node, parseChart, type ChartNode } from './legacy-excel-chart-records.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const LABEL = 0x0204;
const CELLS = new Set([0x0201, 0x0203, LABEL, 0x0205]);
/** Sizes of the records that lost fields at their end since. */
const CUT: Readonly<Record<number, number>> = {
	[CH.lineFormat]: 10,
	[CH.areaFormat]: 12,
	[CH.markerFormat]: 12,
	[CH.text]: 26,
	[CH.tick]: 26,
	[CH.scatter]: 0,
};
/** Where records have their flag for automatic colours, then the colours. */
const COLORS: Readonly<Record<number, readonly number[]>> = {
	[CH.lineFormat]: [8, 0],
	[CH.areaFormat]: [10, 0, 4],
	[CH.markerFormat]: [10, 0, 4],
};
/** Records with the same data. */
const SAME = new Set<number>([
	0x00a0, CH.units, CH.chart, CH.dataFormat, CH.pieFormat, CH.attachedLabel, CH.chartFormat, CH.legend, CH.seriesList, CH.bar, CH.line,
	CH.pie, CH.area, CH.chartLine, CH.axis, CH.valueRange, CH.catSerRange, CH.axisLine, CH.crtLink, CH.defaultText, CH.fontX, CH.objectLink,
	CH.frame, CH.plotArea, CH.chart3d, CH.dropBar, CH.radar, CH.radarArea, CH.axisParent, CH.seriesToGroup, CH.axesUsed,
	CH.seriesParent, CH.trendLine, CH.numberFormat, CH.position, CH.textRuns, CH.errorBars,
]);
/** Parts that this version does not have, by their record. */
const LOST: Readonly<Record<number, string>> = {
	[CH.dataTable]: 'data tables of charts',
	0x103c: 'gradients and pictures in charts',
	[CH.dataLabelContents]: 'data labels with names of series',
	[CH.pivotReference]: 'links of charts to pivot tables',
};
/** Flags of `SHTPROPS` that existed. */
const SHEET_FLAGS = 0x0f;
const FILL_TYPE = 0x0180;
const BUBBLES = 0x01;
const BUBBLE_SIZES = 3;
const SECOND_PLOT_LINES = 3;

const hex = (data: Uint8Array, at: number): string => [...data.subarray(at, at + 3)].map((value) => value.toString(16).padStart(2, '0')).join('').toUpperCase();
const words = (...values: number[]): ByteWriter => values.reduce((out, value) => out.u16(value), new ByteWriter());

/** Whether the fill of a `GelFrame` is one colour, which the area format has too. */
function isPlain(data: Uint8Array): boolean {
	const view = viewOf(data);
	if (data.length < 8 || view.getUint16(2, true) !== 0xf00b) return true;
	const end = Math.min(data.length, 8 + (view.getUint16(0, true) >> 4) * 6);
	for (let at = 8; at + 6 <= end; at += 6) if ((view.getUint16(at, true) & 0x3fff) === FILL_TYPE) return view.getUint32(at + 2, true) === 0;
	return true;
}

/** Text with one byte for its length and one for its form, in the code page. */
function shortText(data: Uint8Array, at: number, links: Biff5Links): Uint8Array {
	const r = new ByteReader(data, at);
	const length = r.u8();
	const text = links.text.encode(r.chars(length, (r.u8() & 1) !== 0), 255);
	if (r.remaining < 0) refuse('malformed-records');
	return new ByteWriter().u8(text.length).bytes(text).done();
}

export class Biff5ChartWriter {
	constructor(
		private readonly links: Biff5Links,
		private readonly losses: Biff5Losses,
		private readonly tab: number,
		/** Colours of the palette, as `RRGGBB`. */
		private readonly palette: ReadonlySet<string>,
	) {}

	#lose(part: string): void {
		this.losses.add(part, 1, this.tab);
	}

	#nodes(list: readonly ChartNode[]): ChartNode[] {
		return list.flatMap((item) => {
			const own = this.#record(item.rec);
			if (!own) return [];
			return [{ rec: own, tail: [], ...(item.children ? { children: this.#nodes(item.children) } : {}) }];
		});
	}

	#record({ op, data }: XlsRec): XlsRec | undefined {
		if (LOST[op]) {
			this.#lose(LOST[op]);
			return undefined;
		}
		const cut = CUT[op];
		if (cut !== undefined) {
			if (data.length < cut) return refuse('malformed-records');
			if (op === CH.scatter && data.length >= 6 && data[4]! & BUBBLES) this.#lose('sizes of bubbles');
			this.#colors(op, data);
			return rec(op, data.slice(0, cut));
		}
		switch (op) {
			case CH.series:
				if (data.length < 8) refuse('malformed-records');
				return rec(op, new ByteWriter().bytes(data.subarray(0, 8)).u32(0).done());
			case CH.sheetProperties:
				return rec(op, words((data[0] ?? 0) & SHEET_FLAGS, data[2] ?? 0).done());
			case CH.surface:
				return rec(op, words((data[0] ?? 0) & 1).done());
			case CH.seriesText:
				if (data.length < 4) refuse('malformed-records');
				return rec(op, new ByteWriter().bytes(data.subarray(0, 2)).bytes(shortText(data, 2, this.links)).done());
			case CH.reference:
				return this.#reference(data);
			case CH.barOfPie:
				this.#lose('second plots of pie charts');
				return rec(CH.pie, words(0, 0, 0).done());
			case CH.seriesFormat:
				if ((data[0] ?? 0) & 1) this.#lose('smoothed lines');
				return undefined;
			case CH.gelFrame:
				if (!isPlain(data)) this.#lose('gradients and pictures in charts');
				return undefined;
			case CH.barShape:
				if (data[0] || data[1]) this.#lose('shapes of 3-D bars');
				return undefined;
			case CH.chartLine:
				if (data[0] === SECOND_PLOT_LINES) return undefined;
		}
		if (SAME.has(op)) return rec(op, data.slice());
		// Everything after that repeats settings for later versions.
		return op >= 0x1000 && op < 0x1060 ? refuse('chart-record-not-convertible') : undefined;
	}

	/** Excel shows the nearest colours of the palette. */
	#colors(op: number, data: Uint8Array): void {
		const [flags, ...colors] = COLORS[op] ?? [];
		if (flags === undefined || data[flags]! & 1) return;
		// The second colour of an area belongs to its pattern.
		const shown = op === CH.areaFormat && data[8]! < 2 ? colors.slice(0, data[8]) : colors;
		if (shown.some((at) => !this.palette.has(hex(data, at)))) this.#lose(LOST_COLORS);
	}

	#reference(data: Uint8Array): XlsRec | undefined {
		if (data.length < 8) return refuse('malformed-records');
		if (data[0] === BUBBLE_SIZES) return undefined;
		const size = viewOf(data).getUint16(6, true);
		const tokens = size ? biff5Formula(data.subarray(8), size, this.links) : { bytes: new Uint8Array(), size: 0, cut: 0 };
		if (!tokens || tokens.bytes.length !== tokens.size) return refuse('chart-reference-not-convertible');
		if (tokens.cut) this.#lose('references of charts');
		return rec(CH.reference, new ByteWriter().bytes(data.subarray(0, 6)).u16(tokens.size).bytes(tokens.bytes).done());
	}

	/** The chart and its values; `BOF`, settings and `EOF` are left to the caller. */
	convert(records: readonly XlsRec[]): XlsRec[] {
		const root = parseChart(records);
		const source = find(root, CH.chart);
		if (!source?.children) return refuse('chart-layout-not-supported');
		const chart = this.#nodes([source])[0]!;
		const body = chart.children!;
		// The default text, a pair of records, belongs to the first chart group.
		const defaults: ChartNode[] = [];
		for (let at = 0; at < body.length; )
			if (body[at]!.rec.op === CH.defaultText && body[at + 1]?.rec.op === CH.text) {
				const pair = body.splice(at, 2);
				if (pair[0]!.rec.data[0] === 2) defaults.push(...pair);
			} else at++;
		const group = find(find(body, CH.axisParent)?.children ?? [], CH.chartFormat);
		if (!group?.children) return refuse('chart-layout-not-supported');
		group.children.push(...defaults);
		const lists = findAll(chartBody(root), CH.series);
		const rows = longestSeries(lists);
		const cells = this.#cells(root, rows);
		const size = words(0, cells.length ? rows * 2 : 0, 0, cells.length ? lists.length : 0, 0);
		return chartRecords([node(CH.units, words(0)), chart, node(0x0000, size), ...cells]);
	}

	/** Categories, then values, each with as many rows as the longest series. */
	#cells(root: readonly ChartNode[], rows: number): ChartNode[] {
		const parts: ChartNode[][] = [[], []];
		let part: ChartNode[] | undefined;
		for (const { rec: { op, data } } of root) {
			if (op === CH.cacheIndex) part = data[0] === 2 ? parts[0] : data[0] === 1 ? parts[1] : undefined;
			else if (part && CELLS.has(op) && data.length >= 6) {
				const row = viewOf(data).getUint16(0, true);
				if (row >= rows) continue;
				const at = row + (part === parts[1] ? rows : 0);
				if (at > 0xffff) return refuse('chart-layout-not-supported');
				part.push(node(op, words(at).bytes(op === LABEL ? this.#label(data) : data.subarray(2))));
			}
		}
		return parts.flat();
	}

	#label(data: Uint8Array): Uint8Array {
		const r = new ByteReader(data, 6);
		const length = r.u16();
		const text = this.links.text.encode(r.chars(length, (r.u8() & 1) !== 0), 255);
		if (r.remaining < 0) refuse('malformed-records');
		return new ByteWriter().bytes(data.subarray(2, 6)).u16(text.length).bytes(text).done();
	}
}

/**
 * Fill, line and shadow of a chart on a sheet, which this version draws with its
 * object: colours as `RRGGBB` with their pattern, style and width.
 */
export function chartFrame(records: readonly XlsRec[]): { fill?: { color: string; back: string; pattern: number }; line?: { color: string; style: number; width: number }; shadow: boolean } {
	const frame = find(chartBody(parseChart(records)), CH.frame);
	const [line, area] = [CH.lineFormat, CH.areaFormat].map((op) => frame?.children && find(frame.children, op)?.rec.data);
	return {
		shadow: frame !== undefined && field(frame, 0) === 4,
		...(area && area.length >= 12 && !(area[10]! & 1) ? { fill: { color: hex(area, 0), back: hex(area, 4), pattern: area[8]! } } : {}),
		...(line && line.length >= 10 && !(line[8]! & 1) ? { line: { color: hex(line, 0), style: line[4]!, width: viewOf(line).getInt16(6, true) } } : {}),
	};
}
