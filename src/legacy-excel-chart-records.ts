/**
 * The records of a chart substream as a tree: `Begin` and `End` enclose the
 * records that describe the one before them (MS-XLS 2.1.7.20.1).
 *
 * @module legacy-excel-chart-records
 */
import { ByteWriter, needsWide, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** Chart record types used by this package. */
export const CH = {
	bof: 0x0809,
	eof: 0x000a,
	dimensions: 0x0200,
	msoDrawing: 0x00ec,
	units: 0x1001,
	chart: 0x1002,
	series: 0x1003,
	dataFormat: 0x1006,
	lineFormat: 0x1007,
	markerFormat: 0x1009,
	areaFormat: 0x100a,
	pieFormat: 0x100b,
	attachedLabel: 0x100c,
	seriesText: 0x100d,
	chartFormat: 0x1014,
	legend: 0x1015,
	seriesList: 0x1016,
	bar: 0x1017,
	line: 0x1018,
	pie: 0x1019,
	area: 0x101a,
	scatter: 0x101b,
	chartLine: 0x101c,
	axis: 0x101d,
	tick: 0x101e,
	valueRange: 0x101f,
	catSerRange: 0x1020,
	axisLine: 0x1021,
	crtLink: 0x1022,
	defaultText: 0x1024,
	text: 0x1025,
	fontX: 0x1026,
	objectLink: 0x1027,
	frame: 0x1032,
	begin: 0x1033,
	end: 0x1034,
	plotArea: 0x1035,
	chart3d: 0x103a,
	dropBar: 0x103d,
	radar: 0x103e,
	surface: 0x103f,
	radarArea: 0x1040,
	axisParent: 0x1041,
	sheetProperties: 0x1044,
	seriesToGroup: 0x1045,
	axesUsed: 0x1046,
	pivotReference: 0x1048,
	seriesParent: 0x104a,
	trendLine: 0x104b,
	numberFormat: 0x104e,
	position: 0x104f,
	textRuns: 0x1050,
	reference: 0x1051,
	errorBars: 0x105b,
	seriesFormat: 0x105d,
	barShape: 0x105f,
	barOfPie: 0x1061,
	barOfPieCustom: 0x1067,
	axisExtension: 0x1062,
	dataTable: 0x1063,
	cacheIndex: 0x1065,
	gelFrame: 0x1066,
	pivotLink: 0x0858,
	startBlock: 0x0852,
	endBlock: 0x0853,
	continueFrt12: 0x087f,
	layout: 0x089d,
	plotLayout: 0x08a7,
	extension: 0x089e,
	extensionContinue: 0x089f,
	shapeProperties: 0x08a4,
	textProperties: 0x08a5,
	richText: 0x08a6,
	dataLabel: 0x086a,
	dataLabelContents: 0x086b,
} as const;

/** Records that continue the one before them. */
const CONTINUATIONS: ReadonlySet<number> = new Set([
	0x003c,
	CH.continueFrt12,
	CH.extensionContinue,
]);
const MAX_DEPTH = 32;

export interface ChartNode {
	rec: XlsRec;
	/** `Continue` records of `rec`. */
	tail: XlsRec[];
	/** Records between the `Begin` and `End` that follow. */
	children?: ChartNode[];
}

export function node(op: number, data: ByteWriter | ArrayLike<number> = [], children?: ChartNode[]): ChartNode {
	const bytes = data instanceof ByteWriter ? data.done() : data;
	return { rec: rec(op, bytes), tail: [], ...(children ? { children } : {}) };
}

export function parseChart(records: readonly XlsRec[]): ChartNode[] {
	const root: ChartNode[] = [];
	const open: ChartNode[][] = [root];
	for (const record of records) {
		const list = open[open.length - 1]!;
		const last = list[list.length - 1];
		if (record.op === CH.begin) {
			if (!last || last.children || open.length > MAX_DEPTH) refuse('chart-layout-not-supported');
			last.children = [];
			open.push(last.children);
		} else if (record.op === CH.end) {
			if (open.length < 2) refuse('chart-layout-not-supported');
			open.pop();
		} else if (last && !last.children && CONTINUATIONS.has(record.op)) last.tail.push(record);
		else list.push({ rec: record, tail: [] });
	}
	if (open.length !== 1) refuse('chart-layout-not-supported');
	return root;
}

export function chartRecords(nodes: readonly ChartNode[]): XlsRec[] {
	const out: XlsRec[] = [];
	const add = (list: readonly ChartNode[]): void => {
		for (const { rec: record, tail, children } of list) {
			out.push(record, ...tail);
			if (!children) continue;
			out.push(rec(CH.begin, []));
			add(children);
			out.push(rec(CH.end, []));
		}
	};
	add(nodes);
	return out;
}

export const find = (list: readonly ChartNode[] | undefined, op: number): ChartNode | undefined =>
	list?.find((item) => item.rec.op === op);
export const findAll = (list: readonly ChartNode[] | undefined, op: number): ChartNode[] =>
	list?.filter((item) => item.rec.op === op) ?? [];

/** Contents of the `Chart` record. */
export function chartBody(root: readonly ChartNode[]): ChartNode[] {
	return find(root, CH.chart)?.children ?? refuse('chart-layout-not-supported');
}

/** Whole data of a node, continuations included. */
export function nodeData({ rec: record, tail }: ChartNode): Uint8Array {
	if (!tail.length) return record.data;
	const out = new ByteWriter().bytes(record.data);
	for (const part of tail) out.bytes(part.data);
	return out.done();
}

/** Unsigned 16-bit field, 0 past the end of a short record. */
export function field(item: ChartNode | undefined, at: number): number {
	const data = item?.rec.data;
	return data && at + 2 <= data.length ? viewOf(data).getUint16(at, true) : 0;
}

export function setField(item: ChartNode, at: number, value: number): void {
	const data = item.rec.data.slice();
	if (at + 2 > data.length) refuse('malformed-records');
	viewOf(data).setUint16(at, value, true);
	item.rec.data = data;
}

/** What the text of a `Text` record belongs to: 1 chart, 2 value axis, 3 category axis, 4 data, 7 series axis. */
export const textTarget = (item: ChartNode): number | undefined => {
	const link = find(item.children, CH.objectLink);
	return link && field(link, 0);
};

export function readSeriesText(item: ChartNode | undefined): string | undefined {
	const data = item?.rec.data;
	if (!data || data.length < 4) return undefined;
	const wide = (data[3]! & 1) !== 0;
	const count = Math.min(data[2]!, Math.floor((data.length - 4) / (wide ? 2 : 1)));
	const view = viewOf(data);
	let text = '';
	for (let i = 0; i < count; i++)
		text += String.fromCharCode(wide ? view.getUint16(4 + i * 2, true) : data[4 + i]!);
	return text;
}

export function seriesText(text: string): ChartNode {
	const wide = needsWide(text);
	return node(
		CH.seriesText,
		new ByteWriter().u16(0).u8(text.length).u8(wide ? 1 : 0).chars(text, wide),
	);
}
