/**
 * Charts kept as embedded Excel workbooks or Microsoft Graph objects.
 *
 * @module ppt/edit/charts
 */

import { XlsDocument, type XlsSheetNode } from '../../xls-document.js';
import type { XlsChartNode, XlsNewChartType } from '../../xls-charts.js';
import type { XlsChartInput } from '../../legacy-excel-chart-objects.js';
import type { XlsChart } from '../../legacy-excel-chart-read.js';
import { parseXlsStream, serializeXlsStream, viewOf as recordView } from '../../legacy-excel-stream-model.js';
import { buildCompoundFile } from '../../ole2-tree-write.js';
import { readCompoundFileStream } from '../../ole2-stream-edit.js';
import { createXls } from '../../xls-create.js';
import { chartSource, chartTable, parseReference, type PptChartData } from '../chart/chart-data.js';
import { canRender, renderChart } from '../chart/chart-render.js';
import { graphToWorkbook, workbookToGraph } from '../chart/graph-workbook.js';
import { addStoredPicture } from './pictures.js';
import { describeObject, objectOf, open, readStorage, streamOf, writeStorage } from './objects.js';
import type { PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { setBlip } from './fill-effects.js';
import { PROP } from './shape-props.js';
import { refuse } from './text-body.js';

const WORKBOOK = 'Workbook';
const PRESENTATION = '\u0002OlePres000';

export type ChartProgram = 'excel' | 'graph';
/** Which program's chart an object holds. */
export function chartProgram(object: PptNode): ChartProgram | undefined {
	const { kind, progId = '' } = describeObject(object);
	if (kind !== 'embedded') return undefined;
	return /^Excel\.Chart\b/i.test(progId) ? 'excel' : /^MSGraph\.Chart\b/i.test(progId) ? 'graph' : undefined;
}
/** The chart as an Excel workbook; a copy that can be changed freely. */
export function openChart(session: EditSession, object: PptNode): XlsDocument {
	const storage = readStorage(session, object) ?? refuse('Object has no embedded file');
	const file = open(storage);
	const stream = file && streamOf(file, WORKBOOK);
	if (!stream) refuse('Chart is stored in a format that cannot be read');
	return chartProgram(object) === 'graph' ? graphToWorkbook(stream) : new XlsDocument(storage);
}
/** The chart an object shows: that of the active sheet, or the first one. */
export function findChart(workbook: XlsDocument): { sheet: XlsSheetNode; chart: XlsChartNode } {
	const { activeSheet } = workbook.workbook;
	const { sheets } = workbook;
	for (const sheet of [sheets[activeSheet], ...sheets]) {
		const chart = sheet?.charts[0];
		if (sheet && chart) return { sheet, chart };
	}
	return refuse('Workbook holds no chart that can be decoded');
}

export function storeChart(session: EditSession, shape: PptNode, workbook: XlsDocument | undefined, preview: Uint8Array | undefined): void {
	const object = objectOf(session.editDocument(), shape) ?? refuse('Shape has no object');
	if (!workbook) {
		// Only the picture is drawn again.
	} else if (chartProgram(object) === 'graph') {
		const file = open(readStorage(session, object)!)!;
		file.stream([WORKBOOK]).bytes = workbookToGraph(streamOf(file, WORKBOOK)!, workbook);
		// Graph's own picture of the chart would show the old data; it makes a new one when opened.
		if (streamOf(file, PRESENTATION)) file.delete([PRESENTATION]);
		writeStorage(session, object, file.serialize());
	} else writeStorage(session, object, workbook.serialize());
	if (preview) setBlip(session, shape, PROP.pictureIndex, addStoredPicture(session, preview));
}
export interface ChartSize {
	/** Size of the shape in points. */
	width: number;
	height: number;
	/** Size of the picture shown now, before the shape stretches it. */
	natural?: { width: number; height: number } | undefined;
}
/** Draw the chart for a shape; undefined for surface charts. */
export function drawChart(workbook: XlsDocument, { width, height, natural }: ChartSize): Uint8Array | undefined {
	const chart = findChart(workbook).chart.snapshot as XlsChart;
	if (!canRender(chart)) return undefined;
	// PowerPoint resizes the shape when an opened object returns a picture of
	// another size than the stored one, so the picture keeps the size it had.
	const scale = natural ? natural.width / width : 1;
	return renderChart(chartSource(workbook, chart), width, natural ? natural.height / scale : height, scale);
}
/** Bring formula results and the values stored with the chart up to date after cells changed. */
export function refreshChart(workbook: XlsDocument): void {
	if (workbook.recalculationRequired) workbook.recalculate();
	const { chart } = findChart(workbook);
	const snapshot = chart.snapshot as XlsChart;
	const { values } = chartSource(workbook, snapshot);
	const same = (data: XlsChart['series'][number]['categories']): boolean => {
		if (data?.formula === undefined) return true;
		const now = values(data);
		return Array.from({ length: Math.max(now.length, data.cache.length) }, (_, i) => i).every((i) => JSON.stringify(now[i] ?? null) === JSON.stringify(data.cache[i] ?? null));
	};
	snapshot.series.forEach((series, i) => {
		if (same(series.values) && same(series.categories)) return;
		chart.setSeries(i, { values: series.values.formula!, ...(series.categories?.formula === undefined ? {} : { categories: series.categories.formula }) });
	});
}

/** Put a new table under a chart and make its series follow it. */
export function setChartData(workbook: XlsDocument, data: PptChartData): void {
	const { sheet: own, chart } = findChart(workbook);
	const before = chart.snapshot as XlsChart;
	const used = before.series.flatMap((series) =>
		[series.name?.formula, series.values.formula, series.categories?.formula].flatMap((formula) => (formula === undefined ? [] : (parseReference(formula) ?? []))),
	);
	const named = used.length ? workbook.sheets.find((sheet) => sheet.name.toLowerCase() === used[0]!.sheet.toLowerCase()) : undefined;
	const sheet = named ?? workbook.sheets.find((item) => item !== own && item.snapshot.kind === 'worksheet') ?? workbook.addSheet('Data');
	// Series that ran along rows stay there while they fit.
	const first = parseReference(before.series[0]?.values.formula ?? '')?.[0];
	const across = first !== undefined && first.lastCol > first.firstCol && first.lastRow === first.firstRow;
	const table = chartTable(data, sheet.name, across && data.series.every((series) => series.values.length < 255));
	// Only the cells the chart used are dropped; notes beside the table stay.
	for (const range of used) if (range.sheet.toLowerCase() === sheet.name.toLowerCase()) sheet.clearRange(range);
	const taken = new Set(sheet.cells.filter((cell) => cell.value !== null || cell.formula !== undefined).map((cell) => cell.row * 256 + cell.col));
	if (table.cells.some((cell) => taken.has(cell.row * 256 + cell.col))) refuse(`The new chart data would overwrite other cells of ${sheet.name}`);
	sheet.setCells(table.cells);
	table.series.forEach((series, i) => {
		const patch = { name: null, categories: null, ...series };
		if (i < before.series.length) chart.setSeries(i, patch);
		else chart.addSeries(series);
	});
	for (let i = before.series.length - 1; i >= table.series.length; i--) chart.removeSeries(i);
}

export interface PptChartInput extends Omit<XlsChartInput, 'series' | 'type' | 'title'>, PptChartData {
	readonly type: XlsNewChartType;
	readonly title?: string;
	/** Formatting for the series, in their order. */
	readonly formats?: readonly Omit<XlsChartInput['series'][number], 'name' | 'values' | 'categories'>[];
}
/** A workbook whose active sheet is a new chart of a size in points. */
export function buildChart(input: PptChartInput, width: number, height: number): XlsDocument {
	const { categories, series, formats = [], ...chart } = input;
	const table = chartTable({ ...(categories ? { categories } : {}), series }, 'Sheet1');
	const workbook = createXls();
	workbook.sheets[0]!.setCells(table.cells);
	workbook.addChartSheet('Chart1', { ...chart, series: table.series.map((item, i) => ({ ...formats[i], ...item })) }, 0);
	// Applications show the active sheet of an embedded workbook.
	const model = parseXlsStream(readCompoundFileStream(workbook.serialize(), [WORKBOOK])!);
	const window = model.globals.find((record) => record.op === 0x003d)!;
	const frame = recordView(window.data);
	frame.setUint16(10, 0, true);
	// Excel sizes the picture of an embedded chart by its window; the tabs take 24 points.
	const twips = (points: number): number => Math.max(1000, Math.min(32000, Math.round(points * 20)));
	frame.setUint16(4, twips(width), true);
	frame.setUint16(6, twips(height + 24), true);
	for (const sheet of model.substreams) {
		const area = sheet.kind === 0x20 && sheet.records.find((record) => record.op === 0x1002);
		const print = sheet.records.find((record) => record.op === 0x0033);
		if (area && area.data.length >= 16) {
			recordView(area.data).setInt32(8, Math.round(width * 65536), true);
			recordView(area.data).setInt32(12, Math.round(height * 65536), true);
			if (print) recordView(print.data).setUint16(0, 1, true);
		}
		const view = sheet.records.find((record) => record.op === 0x023e);
		if (!view) continue;
		const flags = recordView(view.data);
		flags.setUint16(0, (flags.getUint16(0, true) & ~0x0600) | (sheet.kind === 0x20 ? 0x0600 : 0), true);
	}
	return new XlsDocument(buildCompoundFile([{ path: [WORKBOOK], data: serializeXlsStream(model) }]));
}
