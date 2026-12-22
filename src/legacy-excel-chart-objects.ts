/**
 * Charts as objects of a workbook: creates them on worksheets and chart sheets,
 * opens one for editing and removes it.
 *
 * @module legacy-excel-chart-objects
 */
import { SheetGrid, writeAnchor } from './legacy-excel-anchor.js';
import {
	positionNode,
	type ChartValues,
	type XlsChartAxisPatch,
	type XlsChartTextInput,
} from './legacy-excel-chart-edit.js';
import {
	ChartPartsEditor,
	type XlsChartFullSeriesInput,
} from './legacy-excel-chart-parts-edit.js';
import {
	kindRecord,
	type XlsChartGroupPatch,
	type XlsNewChartType,
} from './legacy-excel-chart-type-edit.js';
import type {
	XlsChartAxisName,
	XlsChartDataTable,
	XlsChartGrouping,
	XlsLegendPosition,
} from './legacy-excel-chart-read.js';
import { CH, chartRecords, node, parseChart, type ChartNode } from './legacy-excel-chart-records.js';
import { art, XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { CHART_OBJECT, chartSubstream, isChart } from './legacy-excel-object-read.js';
import {
	freeName,
	objectRecord,
	release,
	removeObject,
	setLabels,
	type XlsObjectInput,
} from './legacy-excel-picture-edit.js';
import { insertTab } from './legacy-excel-sheet-edit.js';
import { ByteWriter, refuse, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { atom, container, walk } from './ppt/edit/record-node.js';
import { getProps } from './ppt/edit/shape-props.js';
import { OA } from './ppt/record-types.js';

/** A new chart. Only the type and at least one series are required. */
export interface XlsChartInput {
	type: XlsNewChartType;
	/** Column, bar, line and area charts. */
	grouping?: XlsChartGrouping;
	/** A series with a `type` or `secondary` of its own makes a combined chart. */
	series: readonly Omit<XlsChartFullSeriesInput, 'group'>[];
	title?: XlsChartTextInput;
	/** Defaults to the right; `null` leaves the legend out. */
	legend?: Exclude<XlsLegendPosition, 'manual'> | null;
	axes?: { [K in XlsChartAxisName]?: XlsChartAxisPatch };
	dataTable?: Partial<XlsChartDataTable>;
	/** Settings of the chart type, such as bar gap, pie angle or `view3d`. */
	options?: Omit<XlsChartGroupPatch, 'type' | 'grouping'>;
}

/** Size of a new chart in points, that of Excel. */
const SIZE = { width: 360, height: 216 };
const words = (...values: number[]): ByteWriter => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value);
	return out;
};

const valueRange = (): ChartNode =>
	node(CH.valueRange, new ByteWriter().bytes(new Uint8Array(40)).u16(0x011f));

/** Records of a column chart without series, in the order of MS-XLS 2.1.7.20.1. */
function emptyChart(
	editor: XlsWorkbookEditor,
	size: { width: number; height: number },
	ownSheet: boolean,
): ChartNode[] {
	const head = editor.stream.globals[0]!.data.slice();
	head[2] = 0x20;
	const line = (): ChartNode => node(CH.lineFormat, new ByteWriter().u32(0).u16(0).u16(0xffff).u16(9).u16(0x4d));
	const area = (): ChartNode =>
		node(CH.areaFormat, new ByteWriter().u32(0xffffff).u32(0).u16(1).u16(1).u16(0x4e).u16(0x4d));
	const axes = [
		node(CH.axis, new Uint8Array(18), [
			node(CH.catSerRange, words(1, 1, 1, 1)),
			node(CH.axisExtension, words(0, 0, 1, 0, 1, 0, 0, 0, 0xef)),
		]),
		node(CH.axis, [1, ...new Uint8Array(17)], [valueRange()]),
		node(CH.plotArea),
		node(CH.frame, words(0, 3), [line(), area()]),
	];
	return [
		node(CH.bof, head),
		// Header, footer, centring and page setup.
		node(0x0014),
		node(0x0015),
		node(0x0083, words(0)),
		node(0x0084, words(0)),
		node(
			0x00a1,
			words(0, 100, 1, 1, 1, 4, 0, 0).f64(0.5).f64(0.5).u16(1),
		),
		node(0x0033, words(ownSheet ? 2 : 3)),
		node(0x0012, words(0)),
		node(CH.units, words(0)),
		node(
			CH.chart,
			new ByteWriter()
				.u32(0)
				.u32(0)
				.u32(Math.round(size.width * 65536))
				.u32(Math.round(size.height * 65536)),
			[
				node(0x00a0, words(1, 1)),
				node(0x1064, new ByteWriter().u32(0x10000).u32(0x10000)),
				node(CH.frame, words(0, 2), [line(), area()]),
				node(CH.sheetProperties, words(0x0002, 0)),
				node(CH.axesUsed, words(1)),
				node(CH.axisParent, new Uint8Array(18), [
					positionNode(2, 2),
					...axes,
					node(CH.chartFormat, new Uint8Array(20), [
						kindRecord('column'),
						node(CH.crtLink, new Uint8Array(10)),
					]),
				]),
			],
		),
		node(CH.dimensions, new Uint8Array(14)),
		node(CH.cacheIndex, words(2)),
		node(CH.cacheIndex, words(1)),
		node(CH.cacheIndex, words(3)),
		...(ownSheet ? [node(0x023e, new Uint8Array(10))] : []),
		node(CH.eof),
	];
}

function buildChart(
	editor: XlsWorkbookEditor,
	input: XlsChartInput,
	values: ChartValues,
	size: { width: number; height: number },
	ownSheet: boolean,
): XlsRec[] {
	const { grouping, series, title, legend = 'right', axes = {}, dataTable, options = {} } = input;
	const stock = input.type === 'stock';
	const type = input.type === 'stock' ? 'line' : input.type;
	if (!series?.length) refuse('chart-needs-series');
	// High, low and close, with the opening price before them.
	if (stock && series.length !== 3 && series.length !== 4) refuse('stock-chart-needs-3-or-4-series');
	const chart = new ChartPartsEditor(editor, emptyChart(editor, size, ownSheet), values);
	const { view3d, ...settings } = options;
	chart.setGroup(0, { type, grouping, ...(view3d ? { view3d } : {}) });
	for (const [i, item] of series.entries()) {
		const own = { ...item };
		const kind = own.type ?? type;
		// Without records of their own, lines would get markers and points a line.
		if ((kind === 'line' || kind === 'radar') && own.marker === undefined)
			own.marker = stock && i === series.length - 1 ? { type: 'shortBar', size: 3 } : { type: 'none' };
		if ((kind === 'scatter' || stock) && own.line === undefined) own.line = { style: 'none' };
		chart.addSeries(own);
	}
	if (stock) chart.setGroup(0, { highLowLines: true, ...(series.length === 4 ? { upDownBars: true } : {}) });
	chart.setGroup(0, settings);
	const names = chart.axisNames();
	if (names.includes('value')) chart.setAxis('value', { majorGridlines: true });
	for (const [name, patch] of Object.entries(axes))
		if (patch) chart.setAxis(name as XlsChartAxisName, patch);
	chart.setTitle(title ?? null);
	chart.setLegend(legend);
	if (dataTable) chart.setDataTable(dataTable);
	return chartRecords(chart.finish());
}

/** Put a chart on a worksheet and return its object id. */
export function insertChart(
	editor: XlsWorkbookEditor,
	tab: number,
	input: XlsChartInput,
	place: XlsObjectInput,
	values: ChartValues,
): number {
	const sheet = editor.sheet(tab);
	const grid = new SheetGrid(editor.stream.globals, sheet.records);
	const anchor = grid.place(place, undefined, SIZE);
	const records = buildChart(editor, input, values, grid.bounds(anchor), false);
	const group = new XlsDrawingGroup(editor.stream.globals);
	const drawing = new XlsDrawing(sheet.records);
	const shape = group.reserve(drawing);
	const id = drawing.newObjectId();
	const properties: [number, number][] = [
		// Not to be rotated, grouped by shape text or connected; automatic fill and line; no shadow.
		[0x007f, 0x01040104],
		[0x00bf, 0x00080008],
		[0x0181, 0x0800004e],
		[0x01bf, 0x00100010],
		[0x01c0, 0x0800004d],
		[0x01ff, 0x00080008],
		[0x03bf, 0x00020000],
	];
	const table = new ByteWriter();
	for (const [key, value] of properties) table.u16(key).u32(value);
	const shapeNode = container(OA.SpContainer, [
		atom(OA.FSP, new ByteWriter().u32(shape).u32(0x0a00).done(), 201, 2),
		atom(OA.FOPT, table.done(), properties.length, 3),
		atom(OA.ClientAnchor, writeAnchor(anchor)),
		atom(OA.ClientData, new Uint8Array()),
	]);
	art(() =>
		setLabels(shapeNode, { ...place, name: place.name ?? freeName(drawing, 'Chart', id) }),
	);
	drawing.add(shapeNode, shape, [objectRecord(CHART_OBJECT, id, new ByteWriter()), ...records]);
	drawing.write();
	group.write();
	return id;
}

/** Add a sheet that is a chart. */
export function addChartSheet(
	editor: XlsWorkbookEditor,
	name: string,
	at: number,
	input: XlsChartInput,
	values: ChartValues,
): void {
	const records = buildChart(editor, input, values, { width: 700, height: 480 }, true);
	insertTab(editor, name, at, 2, { kind: 0x20, records });
}

/** Change a chart: the object `id` of a worksheet, or the whole of a chart sheet. */
export function editChart(
	editor: XlsWorkbookEditor,
	tab: number,
	id: number,
	values: ChartValues,
	apply: (chart: ChartPartsEditor) => void,
): void {
	const bound = editor.bounds()[tab];
	const sheet = (bound && editor.stream.bounds.get(bound)) ?? refuse('sheet-not-found');
	const run = (records: readonly XlsRec[]): XlsRec[] => {
		const chart = new ChartPartsEditor(editor, parseChart(records), values);
		apply(chart);
		return chartRecords(chart.finish());
	};
	if (sheet.kind === 0x20) {
		sheet.records = run(sheet.records);
		return;
	}
	const drawing = new XlsDrawing(editor.sheet(tab).records);
	const shape = drawing.find(id);
	if (!shape || !isChart(shape)) refuse('chart-not-found');
	const old = chartSubstream(shape.host);
	const next = run(old);
	const host = [...drawing.hosts.values()].find((list) => list.includes(old[0]!))!;
	host.splice(host.indexOf(old[0]!), old.length, ...next);
	drawing.write();
}

/** Remove a chart from a worksheet, with the shapes drawn inside it. */
export function removeChart(editor: XlsWorkbookEditor, tab: number, id: number): void {
	const shape = new XlsDrawing(editor.sheet(tab).records).find(id);
	if (!shape || !isChart(shape)) refuse('chart-not-found');
	const { root } = new XlsDrawing(chartSubstream(shape.host));
	removeObject(editor, tab, id, isChart);
	if (!root) return;
	const group = new XlsDrawingGroup(editor.stream.globals);
	const shapes = [...walk(root)].map((item) => item.node).filter((item) => item.type === OA.SpContainer);
	group.forget(shapes.length);
	const used = art(() =>
		shapes.flatMap((item) => [260, 390, 453].flatMap((key) => getProps(item, key))),
	);
	for (const index of used) if (index > 0) release(editor, group, index);
	group.write();
}
