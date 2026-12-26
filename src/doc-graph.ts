/**
 * Charts of Microsoft Graph, the chart program of Word 97 to 2003: read, write
 * and create their `Workbook` stream, which holds a data sheet and the chart
 * drawn from it ([MS-OGRAPH]).
 *
 * @module doc-graph
 */
import { graphToWorkbook, workbookToGraph } from './chart-picture/graph-workbook.js';
import { refuse } from './doc-edit-error.js';
import { CH, chartRecords, field, find, findAll, node, parseChart, readSeriesText, seriesText, textTarget } from './legacy-excel-chart-records.js';
import type { ChartNode } from './legacy-excel-chart-records.js';
import { ByteWriter, needsWide, rec, viewOf } from './legacy-excel-stream-model.js';
import type { XlsRec } from './legacy-excel-stream-model.js';
import { setChartData } from './ppt/edit/charts.js';

export type DocGraphType = 'column' | 'bar' | 'line' | 'area' | 'pie';

export interface DocGraphSeries {
	readonly name: string;
	/** One value for each category; `undefined` for an empty cell. */
	readonly values: readonly (number | undefined)[];
}

/** Data and main settings of a Microsoft Graph chart. */
export interface DocGraphData {
	/** Type of the first chart group; undefined for one this package does not create. */
	readonly type: DocGraphType | undefined;
	readonly title: string | undefined;
	readonly categories: readonly string[];
	readonly series: readonly DocGraphSeries[];
}

export interface DocNewGraph {
	type: DocGraphType;
	title?: string | undefined;
	categories: readonly string[];
	series: readonly DocGraphSeries[];
	/** Stack the series of a column, bar, line or area chart. */
	stacked?: boolean | undefined;
}

/** Parts left out stay as they are; `title: null` removes the title. */
export interface DocGraphChange {
	title?: string | null | undefined;
	categories?: readonly string[] | undefined;
	series?: readonly DocGraphSeries[] | undefined;
}

export const GR = {
	eof: 0x000a, blank: 0x0001, number: 0x0003, label: 0x0004, dimensions: 0x0200, fontX: 0x1026,
	dataSheet: 0x1052, excludeRows: 0x1053, excludeColumns: 0x1054, orient: 0x1055,
	winDoc: 0x1057, dataWindow: 0x1059, selection: 0x001d, reference: 0x1051,
} as const;
/** Highest number of rows or columns of a data sheet, and of series in a chart. */
const MAX_CELLS = 0x0f9f;
const MAX_SERIES = 255;
const MAX_RECORDS = 200_000;

const words = (...values: number[]): ByteWriter => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value);
	return out;
};

function readRecords(bytes: Uint8Array): XlsRec[] {
	const view = viewOf(bytes);
	const out: XlsRec[] = [];
	let parts = 0;
	for (let at = 0; at + 4 <= bytes.length;) {
		const size = view.getUint16(at + 2, true);
		if (at + 4 + size > bytes.length || out.length >= MAX_RECORDS) return refuse('unsupported-chart');
		out.push(rec(view.getUint16(at, true), bytes.slice(at + 4, at + 4 + size)));
		at += 4 + size;
		// The two parts end with an EOF record each; anything after them is slack.
		if (out.at(-1)!.op === GR.eof && ++parts === 2) break;
	}
	return out;
}

function writeRecords(records: readonly XlsRec[]): Uint8Array {
	const out = new ByteWriter();
	for (const { op, data } of records) out.u16(op).u16(data.length).bytes(data);
	return out.done();
}

export interface Graph {
	globals: XlsRec[];
	root: ChartNode[];
	sheet: ChartNode;
	body: ChartNode[];
}

export function openGraph(bytes: Uint8Array): Graph {
	const records = readRecords(bytes);
	const split = records.findIndex((r) => r.op === GR.eof) + 1;
	if (!split || records[split]?.op !== CH.bof || records.at(-1)!.op !== GR.eof) return refuse('unsupported-chart');
	const root = parseChart(records.slice(split));
	const sheet = find(root, GR.dataSheet);
	const body = find(root, CH.chart)?.children;
	return sheet?.children && body ? { globals: records.slice(0, split), root, sheet, body } : refuse('unsupported-chart');
}

/** Row or column numbers an ExcludeRows or ExcludeColumns record includes. */
function included(item: ChartNode | undefined): number[] {
	const out: number[] = [];
	for (let at = 0; item && at + 4 <= item.rec.data.length; at += 4) {
		const end = Math.min(field(item, at + 2), MAX_CELLS + 1);
		for (let i = field(item, at); i < end && out.length <= MAX_CELLS; i++) out.push(i);
	}
	return out;
}

type Cell = string | number;

function readCells(sheet: ChartNode): Map<number, Cell> {
	const cells = new Map<number, Cell>();
	for (const item of sheet.children!) {
		const { op, data } = item.rec;
		const key = field(item, 0) * 0x10000 + field(item, 2);
		if (op === GR.number && data.length >= 15) cells.set(key, viewOf(data).getFloat64(7, true));
		else if (op === GR.label && data.length >= 9) {
			const wide = (data[8]! & 1) !== 0;
			const count = Math.min(data[7]!, (data.length - 9) >> (wide ? 1 : 0));
			cells.set(key, Array.from({ length: count }, (_, i) => String.fromCharCode(wide ? viewOf(data).getUint16(9 + i * 2, true) : data[9 + i]!)).join(''));
		}
	}
	return cells;
}

const typeOf = (body: readonly ChartNode[]): DocGraphType | undefined => {
	const group = findAll(findAll(body, CH.axisParent)[0]?.children, CH.chartFormat)[0]?.children;
	const bar = find(group, CH.bar);
	if (bar) return field(bar, 4) & 1 ? 'bar' : 'column';
	return find(group, CH.line) ? 'line' : find(group, CH.area) ? 'area' : find(group, CH.pie) && !field(find(group, CH.pie), 2) ? 'pie' : undefined;
};
const titleOf = (body: readonly ChartNode[]) => body.find((n) => n.rec.op === CH.text && textTarget(n) === 1);

export function readData({ sheet, body }: Graph): DocGraphData {
	const cells = readCells(sheet);
	const inRows = (find(sheet.children, GR.orient)?.rec.data[0] ?? 1) !== 0;
	const rows = included(find(sheet.children, GR.excludeRows)), columns = included(find(sheet.children, GR.excludeColumns));
	const lines = (inRows ? rows : columns).filter((i) => i > 0), points = (inRows ? columns : rows).filter((i) => i > 0);
	const cell = (line: number, point: number) => cells.get(inRows ? line * 0x10000 + point : point * 0x10000 + line);
	const label = (value: Cell | undefined) => (value === undefined ? '' : String(value));
	return Object.freeze({
		type: typeOf(body),
		title: readSeriesText(find(titleOf(body)?.children, CH.seriesText)),
		categories: Object.freeze(points.map((p) => label(cell(0, p)))),
		series: Object.freeze(lines.map((line) => Object.freeze({
			name: label(cell(line, 0)),
			values: Object.freeze(points.map((p) => {
				const value = cell(line, p);
				return typeof value === 'number' ? value : undefined;
			})),
		}))),
	});
}

/** Data of a chart, or undefined when the stream is not one. */
export function readGraph(bytes: Uint8Array): DocGraphData | undefined {
	try {
		return readData(openGraph(bytes));
	} catch {
		return undefined;
	}
}

const checkText = (value: unknown): string =>
	typeof value === 'string' && value.length <= 255 && !/[\u0000-\u0008\u000b-\u001f]/u.test(value) ? value : refuse('invalid-chart');

function checkData(categories: readonly string[], series: readonly DocGraphSeries[]): void {
	if (!Array.isArray(categories) || !categories.length || categories.length >= MAX_CELLS) refuse('invalid-chart');
	if (!Array.isArray(series) || !series.length || series.length > MAX_SERIES) refuse('invalid-chart');
	categories.forEach(checkText);
	for (const item of series) {
		checkText(item?.name);
		if (!Array.isArray(item.values) || item.values.length > categories.length) refuse('invalid-chart');
		for (let i = 0; i < item.values.length; i++) if (item.values[i] !== undefined && !Number.isFinite(item.values[i])) refuse('invalid-chart');
	}
}

/** Data sheet cells: categories across the first line, names down the first column, or the other way round. */
function cellNodes(categories: readonly string[], series: readonly DocGraphSeries[], inRows: boolean, format: (line: number, point: number) => number): ChartNode[] {
	const cells: { row: number; col: number; node: ChartNode }[] = [];
	const put = (line: number, point: number, value: Cell | undefined) => {
		if (value === undefined || value === '') return;
		const [row, col] = inRows ? [line, point] : [point, line];
		const out = words(row, col).u8(0).u16(format(line, point));
		if (typeof value === 'number') out.f64(value);
		else out.u8(value.length).u8(needsWide(value) ? 1 : 0).chars(value, needsWide(value));
		cells.push({ row, col, node: node(typeof value === 'number' ? GR.number : GR.label, out) });
	};
	categories.forEach((name, i) => put(0, i + 1, name));
	series.forEach((item, line) => {
		put(line + 1, 0, item.name);
		item.values.forEach((value, i) => put(line + 1, i + 1, value));
	});
	return cells.sort((a, b) => a.row - b.row || a.col - b.col).map((c) => c.node);
}

const reference = (id: number, kind: number, index: number) => node(GR.reference, new ByteWriter().u8(id).u8(kind).u16(2).u16(0).u16(index));

function seriesNode(index: number, categories: number): ChartNode {
	return node(CH.series, words(3, 1, categories, categories, 1, 0), [
		reference(0, 2, index + 1), node(CH.seriesText, words(0).u16(0)), reference(1, 2, index + 1), reference(2, 2, 0), reference(3, 0, 0),
		node(CH.dataFormat, words(0xffff, index, index, 0), [node(CH.seriesFormat, words(0))]),
		node(CH.seriesToGroup, words(0)),
	]);
}

function titleNode(text: string): ChartNode {
	return node(CH.text, new ByteWriter().u8(2).u8(2).u16(1).u32(0).u32(0).u32(0).u32(0).u32(0).u16(0x81).u16(0x4d).u16(0).u16(0), [
		node(CH.position, words(2, 2).bytes(new Uint8Array(16))), node(CH.fontX, words(1)), reference(0, 1, 0), seriesText(text), node(CH.objectLink, words(1, 0, 0)),
	]);
}

/** Whether other records of a chart count its series: trend lines, error bars, or groups on a second axis. */
const hasParts = ({ body }: Graph): boolean => findAll(body, CH.series).some((s) => find(s.children, CH.seriesParent)) || findAll(body, CH.axisParent).length > 1;

/** Add or remove series of a chart with such records, by way of a workbook. Lines and bars go with their series. */
function resizeGraph(bytes: Uint8Array, categories: readonly string[], series: readonly DocGraphSeries[]): Uint8Array {
	try {
		const workbook = graphToWorkbook(bytes);
		setChartData(workbook, { categories: [...categories], series: series.map(({ name, values }) => ({ name, values: categories.map((_, i) => values[i] ?? null) })) });
		return workbookToGraph(bytes, workbook);
	} catch {
		return refuse('unsupported-chart');
	}
}

/** Bring a chart's data sheet, series and title in line with new data. */
function applyData(graph: Graph, categories: readonly string[], series: readonly DocGraphSeries[], title: string | null | undefined): void {
	const { sheet, body } = graph;
	checkData(categories, series);
	const own = sheet.children!;
	const inRows = (find(own, GR.orient)?.rec.data[0] ?? 1) !== 0;
	const isCell = (item: ChartNode) => item.rec.op === GR.number || item.rec.op === GR.label || item.rec.op === GR.blank;
	const old = own.filter(isCell);
	const formats = new Map(old.map((c) => [`${field(c, 0)},${field(c, 2)}`, viewOf(c.rec.data).getUint16(5, true)]));
	const format = (line: number, point: number) => formats.get(inRows ? `${line},${point}` : `${point},${line}`) ?? 0;
	const cells = cellNodes(categories, series, inRows, format);
	const at = old.length ? own.indexOf(old[0]!) : own.findIndex((n) => n.rec.op === GR.orient) + 1;
	if (at < 1) refuse('unsupported-chart');
	const [rows, columns] = inRows ? [series.length, categories.length] : [categories.length, series.length];
	sheet.children = [...own.slice(0, at).filter((n) => !isCell(n)), ...cells, ...own.slice(at).filter((n) => !isCell(n))];
	const replace = (list: ChartNode[], op: number, data: ByteWriter) => {
		const i = list.findIndex((n) => n.rec.op === op);
		if (i < 0) refuse('unsupported-chart');
		list[i] = node(op, data, list[i]!.children);
	};
	replace(sheet.children, GR.excludeRows, words(0, rows + 1));
	replace(sheet.children, GR.excludeColumns, words(0, columns + 1));
	const size = find(graph.root, GR.dimensions);
	if (size) replace(graph.root, GR.dimensions, new ByteWriter().u32(0).u32(inRows ? columns : rows).u16(0).u16(inRows ? rows : columns).u16(0));

	const items = findAll(body, CH.series);
	const main = items.filter((s) => !find(s.children, CH.seriesParent));
	if (series.length !== main.length && hasParts(graph)) refuse('unsupported-chart');
	main.slice(0, series.length).forEach((item, i) => {
		const data = new Uint8Array(item.rec.data);
		viewOf(data).setUint16(4, categories.length, true);
		viewOf(data).setUint16(6, categories.length, true);
		item.rec = rec(CH.series, data);
		const name = item.children!.findIndex((n) => n.rec.op === CH.seriesText);
		if (name >= 0 && series[i]) item.children![name] = seriesText(series[i]!.name);
	});
	const last = items.length ? body.indexOf(items.at(-1)!) + 1 : body.findIndex((n) => n.rec.op === CH.sheetProperties);
	if (last < 0) refuse('unsupported-chart');
	const added = series.slice(main.length).map((item, i) => {
		const made = seriesNode(main.length + i, categories.length);
		made.children![made.children!.findIndex((n) => n.rec.op === CH.seriesText)] = seriesText(item.name);
		return made;
	});
	body.splice(last, 0, ...added);
	for (const gone of main.slice(series.length)) body.splice(body.indexOf(gone), 1);

	if (title === undefined) return;
	if (title !== null) checkText(title);
	const current = titleOf(body);
	if (current) body.splice(body.indexOf(current), 1);
	if (title) {
		const made = current ?? titleNode(title);
		if (current) {
			const i = current.children!.findIndex((n) => n.rec.op === CH.seriesText);
			if (i < 0) refuse('unsupported-chart');
			current.children = current.children!.filter((n) => n.rec.op !== CH.textRuns);
			current.children[current.children.findIndex((n) => n.rec.op === CH.seriesText)] = seriesText(title);
		}
		const place = body.findIndex((n) => n.rec.op === CH.axisParent);
		if (place < 0) refuse('unsupported-chart');
		body.splice(body.reduce((n, item, i) => (item.rec.op === CH.axisParent ? i : n), place) + 1, 0, made);
	}
}

const save = (graph: Graph): Uint8Array => {
	const records = chartRecords(graph.root);
	// The globals name the position where the chart part starts.
	const sheets = graph.globals.find((r) => r.op === 0x0085);
	if (sheets) {
		sheets.data = new Uint8Array(sheets.data);
		viewOf(sheets.data).setUint32(0, graph.globals.reduce((n, r) => n + 4 + r.data.length, 0), true);
	}
	return writeRecords([...graph.globals, ...records]);
};

export function changeGraph(bytes: Uint8Array, change: DocGraphChange): Uint8Array {
	let graph = openGraph(bytes);
	const old = readData(graph);
	const { categories = old.categories, series = old.series, title } = change;
	if (series.length !== old.series.length && hasParts(graph)) {
		checkData(categories, series);
		graph = openGraph(resizeGraph(bytes, categories, series));
	}
	applyData(graph, categories, series, title);
	return save(graph);
}

const TYPES: readonly DocGraphType[] = ['column', 'bar', 'line', 'area', 'pie'];

/** Build the `Workbook` stream of a new chart. */
export function createGraph(options: DocNewGraph, widthTwips: number, heightTwips: number): Uint8Array {
	const { type, title, categories, series, stacked = false } = options ?? refuse('invalid-chart');
	if (!TYPES.includes(type) || (type === 'pie' && stacked)) refuse('invalid-chart');
	checkData(categories, series);
	const bof = (kind: number) => new ByteWriter().u16(0x0680).u16(kind).u16(0x3266).u16(0x07cd).u32(0x000200c9).u32(0x0806);
	const face = 'Arial';
	const font = () => rec(0x0031, new ByteWriter().u16(200).u16(0).u16(0x7fff).u16(400).u16(0).u8(0).u8(0).u8(0).u8(0).u8(face.length).u8(1).chars(face, true).done());
	const line = () => node(CH.lineFormat, new ByteWriter().u32(0x808080).u16(0).u16(0).u16(0).u16(0x17));
	const thin = () => node(CH.lineFormat, new ByteWriter().u32(0).u16(0).u16(0xffff).u16(9).u16(0x4d));
	const fill = (color: number, index: number) => node(CH.areaFormat, new ByteWriter().u32(color).u32(0).u16(1).u16(0).u16(index).u16(0x4d));
	const round = type === 'pie';
	const range = new ByteWriter().bytes(new Uint8Array(40)).u16(0x011f);
	const stack = stacked ? 1 : 0;
	// -100 puts stacked bars on top of each other, as Graph itself writes it.
	const overlap = stacked ? 0xff9c : 0;
	const group = {
		column: () => node(CH.bar, words(overlap, 150, stack << 1)),
		bar: () => node(CH.bar, words(overlap, 150, 1 | (stack << 1))),
		line: () => node(CH.line, words(stack)),
		area: () => node(CH.area, words(stack)),
		pie: () => node(CH.pie, words(0, 0, 0)),
	}[type]();
	const text = () => node(CH.text, new ByteWriter().u8(2).u8(2).u16(1).u32(0).u32(0).u32(0).u32(0).u32(0).u16(0xb1).u16(0x4d).u16(0x1020).u16(0), [
		node(CH.position, words(2, 2).bytes(new Uint8Array(16))), node(CH.fontX, words(1)), reference(0, 1, 0),
	]);
	const legend = node(CH.legend, new ByteWriter().bytes(new Uint8Array(16)).u8(3).u8(1).u16(0x001f), [
		node(CH.position, words(5, 2).bytes(new Uint8Array(16))), text(),
	]);
	const graph: Graph = { globals: [], root: [], sheet: node(GR.dataSheet, words(0, 0), []), body: [] };
	graph.globals = [
		rec(CH.bof, bof(5).done()), rec(0x0042, words(0x04b0).done()), rec(0x0022, words(0).done()), font(), font(),
		rec(0x003d, words(0, 0, 9000, 6000, 0, 0, 1, 0, 0).done()), rec(0x0085, new ByteWriter().u32(0).u16(0x0200).u16(0).done()), rec(GR.eof, []),
	];
	graph.sheet.children = [
		node(GR.fontX, words(0)), node(GR.excludeRows, words(0, 1)), node(GR.excludeColumns, words(0, 1)), node(GR.orient, new ByteWriter().u8(1).u16(0).u16(0).u8(1)),
		node(GR.winDoc, [1]), node(GR.dataWindow, words(300, 300, 8000, 6000)), node(0x003d, words(0, 0, 7600, 3000, 0)),
		node(0x003e, new ByteWriter().u8(1).u8(1).u8(1).u8(0).u8(1).u16(1).u16(1).u8(1).u16(0).u16(0)),
		node(GR.selection, new ByteWriter().u8(3).u16(1).u16(1).u16(0).u16(0).u16(1).u16(1).u16(1).u16(1)),
	];
	graph.body = [
		node(0x1064, new ByteWriter().u32(0x10000).u32(0x10000)),
		node(CH.sheetProperties, words(0, 0)), node(CH.defaultText, words(2)), text(), node(CH.defaultText, words(3)), text(),
		node(CH.axesUsed, words(1)),
		node(CH.axisParent, new Uint8Array(18), [
			node(CH.position, words(2, 2).bytes(new Uint8Array(16))),
			...(round ? [] : [
				node(CH.axis, new Uint8Array(18), [node(CH.catSerRange, words(1, 1, 1, type === 'area' ? 0 : 1)), node(CH.axisExtension, words(0, 0, 1, 0, 1, 0, 0, 0, 0xef)), node(CH.fontX, words(1))]),
				node(CH.axis, [1, ...new Uint8Array(17)], [node(CH.valueRange, range), node(CH.fontX, words(1)), node(CH.axisLine, words(1)), thin()]),
				node(CH.plotArea), node(CH.frame, words(0, 3), [line(), fill(0xffffff, 0x4e)]),
			]),
			node(CH.chartFormat, new ByteWriter().bytes(new Uint8Array(16)).u16(round ? 1 : 0).u16(0), [group, node(CH.crtLink, new Uint8Array(10)), legend]),
		]),
	];
	const points = (twips: number) => Math.round((twips / 20) * 65536);
	graph.root = [
		node(CH.bof, bof(0x8000)),
		...[0, 1].map((i) => node(0x1060, words(widthTwips, heightTwips, 200, 0, i))),
		graph.sheet, node(CH.units, words(0)),
		node(CH.chart, new ByteWriter().u32(0).u32(0).u32(points(widthTwips)).u32(points(heightTwips)), graph.body),
		node(GR.dimensions, new Uint8Array(14)), node(GR.eof),
	];
	applyData(graph, categories, series, title);
	return save(graph);
}
