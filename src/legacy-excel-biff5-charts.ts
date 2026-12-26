/**
 * Charts of Excel 5.0/95 in BIFF8 form. The records are the same; BIFF8 adds colour
 * indexes, text angles and Unicode names, and wants the records in a stricter order.
 *
 * @module legacy-excel-biff5-charts
 */
import { CH, chartBody, field, find, findAll, node, parseChart, type ChartNode } from './legacy-excel-chart-records.js';
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** Automatic colours of `icv` fields: text and lines, and the background. */
const FOREGROUND = 0x4d;
const BACKGROUND = 0x4e;
const [BLACK, WHITE] = [8, 9];
/** Rotation codes of `TEXT` and `TICK`: none, stacked, up and down. */
const ANGLES = [0, 0xff, 90, 180];

/** What the conversion of one record depends on. */
export interface Biff5ChartContext {
	text(bytes: Uint8Array): string;
	/** The palette index of a colour. */
	index(rgb: number): number;
	/** Converted tokens, or undefined when they cannot be decoded. */
	formula(tokens: Uint8Array, size: number): Uint8Array | undefined;
}

/** Records with the same data in BIFF8, padded to the size it has there. */
const SAME: Readonly<Record<number, number>> = {
	[CH.units]: 2,
	[CH.chart]: 16,
	[CH.dataFormat]: 8,
	[CH.pieFormat]: 2,
	[CH.attachedLabel]: 2,
	[CH.chartFormat]: 20,
	[CH.legend]: 20,
	[CH.seriesList]: 2,
	[CH.bar]: 6,
	[CH.line]: 2,
	[CH.pie]: 6,
	[CH.area]: 2,
	[CH.chartLine]: 2,
	[CH.axis]: 18,
	[CH.valueRange]: 42,
	[CH.catSerRange]: 8,
	[CH.axisLine]: 2,
	[CH.crtLink]: 10,
	[CH.defaultText]: 2,
	[CH.fontX]: 2,
	[CH.objectLink]: 6,
	[CH.frame]: 4,
	[CH.begin]: 0,
	[CH.end]: 0,
	[CH.plotArea]: 0,
	[CH.chart3d]: 14,
	[CH.dropBar]: 2,
	[CH.radar]: 4,
	[CH.surface]: 2,
	[CH.radarArea]: 4,
	[CH.axisParent]: 18,
	[CH.seriesToGroup]: 2,
	[CH.axesUsed]: 2,
	[CH.seriesParent]: 2,
	[CH.trendLine]: 28,
	[CH.numberFormat]: 2,
	[CH.position]: 20,
	[CH.textRuns]: 2,
	[CH.errorBars]: 14,
};
const isChartRecord = (op: number): boolean => op >= 0x1000 && op < 0x1100;

/** One chart record in BIFF8 form; a record with an unknown type or a damaged one stops the conversion. */
export function convertChartRecord(op: number, data: Uint8Array, context: Biff5ChartContext): Uint8Array {
	const need = (size: number): DataView => (data.length < size ? refuse('malformed-records') : viewOf(data));
	const out = new ByteWriter().bytes(data);
	const same = SAME[op];
	if (same !== undefined) return out.bytes(new Uint8Array(Math.max(0, same - data.length))).done();
	switch (op) {
		case CH.series:
			// Bubble sizes, which are new, are numbers. Excel refuses the file otherwise.
			need(8);
			return new ByteWriter().bytes(data.subarray(0, 8)).u16(1).u16(0).done();
		case CH.lineFormat: {
			const view = need(10);
			const automatic = (view.getUint16(8, true) & 1) !== 0;
			return out.u16(automatic ? FOREGROUND : context.index(view.getUint32(0, true))).done();
		}
		case CH.areaFormat: {
			const view = need(12);
			const automatic = (view.getUint16(10, true) & 1) !== 0;
			return out
				.u16(automatic ? BACKGROUND : context.index(view.getUint32(0, true)))
				.u16(automatic ? FOREGROUND : context.index(view.getUint32(4, true)))
				.done();
		}
		case CH.markerFormat: {
			const view = need(12);
			const automatic = (view.getUint16(10, true) & 1) !== 0;
			for (const at of [0, 4]) out.u16(automatic ? FOREGROUND : context.index(view.getUint32(at, true)));
			// Markers had one size, 5 points.
			return out.u32(100).done();
		}
		case CH.sheetProperties: {
			// Without the last flag, which is new, Excel takes the place of the plot area for one that someone chose, and moves the shapes in the chart.
			const flags = data[0] ?? 0;
			return new ByteWriter().u16(flags & 0x08 ? flags | 0x10 : flags).u16(data[2] ?? 0).done();
		}
		case CH.scatter:
			return data.length >= 6 ? data : new ByteWriter().u16(100).u16(1).u16(0).done();
		case CH.text: {
			const view = need(26);
			const flags = view.getUint16(24, true);
			const icv = flags & 1 ? FOREGROUND : context.index(view.getUint32(4, true));
			return out.u16(icv).u16(0).u16(ANGLES[(flags >>> 8) & 3]!).done();
		}
		case CH.tick: {
			const view = need(26);
			const flags = view.getUint16(24, true);
			const icv = flags & 1 ? FOREGROUND : context.index(view.getUint32(4, true));
			return out.u16(icv).u16(ANGLES[(flags >>> 2) & 7] ?? 0).done();
		}
		case CH.seriesText: {
			need(3);
			const text = context.text(data.subarray(3, 3 + data[2]!)).slice(0, 255);
			const wide = needsWide(text);
			return new ByteWriter().bytes(data.subarray(0, 2)).u8(text.length).u8(wide ? 1 : 0).chars(text, wide).done();
		}
		case CH.reference: {
			const view = need(8);
			const size = view.getUint16(6, true);
			const tokens = context.formula(data.subarray(8), size);
			if (!tokens) return refuse('chart-reference-not-convertible');
			return new ByteWriter().bytes(data.subarray(0, 6)).u16(tokens.length).bytes(tokens).done();
		}
		default:
			return isChartRecord(op) ? refuse('chart-record-not-convertible') : data;
	}
}

/** Sort by the position of each record type in `order`, keeping the order of equals. */
function arrange(list: ChartNode[], order: readonly number[]): void {
	const place = ({ rec: { op } }: ChartNode): number => {
		const at = order.indexOf(op);
		return at < 0 ? order.length : at;
	};
	list.sort((a, b) => place(a) - place(b));
}

const words = (...values: number[]): ByteWriter => values.reduce((out, value) => out.u16(value), new ByteWriter());

/** Most points of a series. Trendlines and error bars state numbers that mean nothing. */
export const longestSeries = (series: readonly ChartNode[]): number =>
	Math.max(0, ...series.filter(({ children }) => !find(children ?? [], CH.seriesParent)).flatMap((item) => [field(item, 4), field(item, 6)]));

/**
 * A chart substream with records from `convertChartRecord`, in the order of BIFF8
 * (MS-XLS 2.1.7.20.1). The file keeps typed values only; `ChartEditor.refresh` adds
 * those of cells.
 */
export function chartFromBiff5(records: readonly XlsRec[], bof: XlsRec, view: Uint8Array | undefined): ChartNode[] {
	const root = parseChart(records.filter(({ op }) => op !== 0x0809 && op !== 0x000a));
	const chart = find(root, CH.chart);
	if (!chart?.children) return refuse('chart-layout-not-supported');
	const body = chartBody(root);
	for (const list of [CH.dataFormat, CH.series].map((op) => findAll(body, op))) {
		for (const item of list) if (!item.children) refuse('chart-layout-not-supported');
	}
	for (const item of findAll(body, CH.series)) {
		const list = item.children!;
		if (!findAll(list, CH.reference).some(({ rec: { data } }) => data[0] === 3)) {
			const last = list.map(({ rec: { op } }) => op === CH.reference || op === CH.seriesText).lastIndexOf(true);
			list.splice(last + 1, 0, node(CH.reference, words(0x0103, 0, 0, 0)));
		}
	}
	// A default text is a pair of records, and comes before the axes.
	const defaults: ChartNode[] = [];
	for (let at = body.length - 1; at >= 0; at--)
		if (body[at]!.rec.op === CH.defaultText && body[at + 1]?.rec.op === CH.text) defaults.unshift(...body.splice(at, 2));
	arrange(body, [0x00a0, 0x1064, CH.frame, CH.series, CH.dataFormat, CH.sheetProperties, CH.axesUsed, CH.axisParent]);
	if (!find(body, CH.sheetProperties)) refuse('chart-layout-not-supported');
	body.splice(body.findIndex(({ rec: { op } }) => op === CH.sheetProperties) + 1, 0, ...defaults);
	for (const parent of findAll(body, CH.axisParent)) {
		const { children } = parent;
		if (!children) refuse('chart-layout-not-supported');
		arrange(children!, [CH.position, CH.axis, CH.text, CH.plotArea, CH.frame, CH.chartFormat]);
		// Without this record Excel 97 makes a time axis of categories that are dates.
		for (const { children: list } of findAll(children!, CH.axis)) {
			const at = list?.findIndex(({ rec: { op } }) => op === CH.catSerRange) ?? -1;
			if (at >= 0 && !find(list!, CH.axisExtension)) list!.splice(at + 1, 0, node(CH.axisExtension, words(0, 0, 1, 0, 1, 0, 0, 0, 0x6f)));
		}
	}
	const keep = [0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x00a1, 0x0033, 0x0012, CH.units];
	// Excel 5.0 lists categories, values and bubble sizes below each other, each with as
	// many rows as the longest series.
	const rows = longestSeries(findAll(body, CH.series));
	const cached = (part: number): ChartNode[] =>
		root.flatMap(({ rec: { op, data } }) => {
			if (![0x0203, 0x0204, 0x0205].includes(op) || data.length < 8 || !rows) return [];
			const row = viewOf(data).getUint16(0, true);
			if (Math.floor(row / rows) !== part) return [];
			return [node(op, words(row % rows).bytes(data.subarray(2)))];
		});
	const known = (op: number): ChartNode | undefined => find(root, op);
	return [
		node(CH.bof, bof.data),
		...keep.flatMap((op) => known(op) ?? []),
		...(known(CH.units) ? [] : [node(CH.units, words(0))]),
		chart,
		node(CH.dimensions, new Uint8Array(14)),
		...[2, 1, 3].flatMap((id, part) => [node(CH.cacheIndex, words(id)), ...cached(part)]),
		...(view ? [node(0x023e, view)] : []),
		node(CH.eof),
	];
}

/** Excel 5.0 draws the border and background of a chart on a sheet with its object. */
export function frameChart(
	root: readonly ChartNode[],
	{ fill, line, frame }: { fill?: Uint8Array; line?: Uint8Array; frame: number },
	palette: readonly string[],
): void {
	const own = find(chartBody(root), CH.frame);
	if (!own?.children || !fill || !line) return;
	const rgb = (icv: number): number => {
		const text = icv === FOREGROUND ? '000000' : (palette[icv] ?? 'FFFFFF');
		return parseInt(text.slice(4, 6) + text.slice(2, 4) + text.slice(0, 2), 16);
	};
	own.rec = rec(CH.frame, words(frame & 0x02 ? 4 : 0, field(own, 2)).done());
	// What is automatic has some other colour in the object: it is a thin black line around white.
	const [thin, plain] = [(line[3]! & 1) !== 0, (fill[3]! & 1) !== 0];
	const style = thin ? 0 : line[1] === 0xff ? 5 : line[1]! < 5 ? line[1]! : 0;
	const set = (op: number, data: ByteWriter): void => {
		const item = find(own.children!, op);
		if (item) item.rec = rec(op, data.done());
	};
	const color = thin ? BLACK : line[0]!;
	set(
		CH.lineFormat,
		new ByteWriter()
			.u32(rgb(color))
			.u16(style)
			.u16((thin ? -1 : line[2]! - 1) & 0xffff)
			.u16(0)
			.u16(color),
	);
	const [front, back, pattern] = plain ? [WHITE, FOREGROUND, 1] : [fill[1]!, fill[0]!, fill[2]!];
	set(CH.areaFormat, new ByteWriter().u32(rgb(front)).u32(rgb(back)).u16(pattern).u16(0).u16(front).u16(back));
}

/** `BOF` of a chart substream. */
export function chartBof(globals: XlsRec): XlsRec {
	const data = new Uint8Array(globals.data);
	data[2] = 0x20;
	return rec(CH.bof, data);
}
