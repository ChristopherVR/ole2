/** Handles for charts, on worksheets and as chart sheets. */
import type {
	ChartValues,
	XlsChartAxisPatch,
	XlsChartFontPatch,
	XlsChartOptions,
	XlsChartPointPatch,
	XlsChartTextInput,
} from './legacy-excel-chart-edit.js';
import type {
	ChartPartsEditor,
	XlsChartFullPointPatch,
	XlsChartFullSeriesInput,
	XlsChartFullSeriesPatch,
	XlsErrorBarsInput,
	XlsTrendlineInput,
} from './legacy-excel-chart-parts-edit.js';
import type { XlsChartGroupPatch } from './legacy-excel-chart-type-edit.js';
import {
	addChartSheet,
	editChart,
	insertChart,
	removeChart,
	type XlsChartInput,
} from './legacy-excel-chart-objects.js';
import type {
	XlsChart,
	XlsChartAxisName,
	XlsChartAxis,
	XlsChartDataTable,
	XlsChartGroup,
	XlsChartGrouping,
	XlsChartSeries,
	XlsChartText,
	XlsChartType,
	XlsLegendPosition,
} from './legacy-excel-chart-read.js';
import { type XlsAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import { isChart } from './legacy-excel-object-read.js';
import type { XlsObjectInput } from './legacy-excel-object-edit.js';
import { moveObject } from './legacy-excel-shape-edit.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';
import { addPictureNode, boundsOf, detach, XlsPictureNode, type XlsImageSource, type XlsNewObjectInput, type XlsPictureLooks } from './xls-objects.js';
import { addControlNode, XlsControlNode, type XlsNewChartControlInput, type XlsNewControlKind } from './xls-controls.js';
import {
	addConnectorNode,
	addFreeformNode,
	addGroupNode,
	addShapeNode,
	addWordArtNode,
	inChart,
	XlsShapeNode,
	type XlsChartConnectorEnd,
	type XlsChartPlacementInput,
	type XlsConnectorKind,
	type XlsNewChartShapeInput,
	type XlsNewChartWordArtInput,
	type XlsNewConnectorInput,
	type XlsShapePathInput,
} from './xls-shapes.js';

export type {
	XlsChartAxisPatch,
	XlsChartDataInput,
	XlsChartFillInput,
	XlsChartFontPatch,
	XlsChartLineInput,
	XlsChartMarkerInput,
	XlsChartOptions,
	XlsChartTextInput,
} from './legacy-excel-chart-edit.js';
export type {
	XlsChartFullPointPatch as XlsChartPointPatch,
	XlsChartFullSeriesInput as XlsChartSeriesInput,
	XlsChartFullSeriesPatch as XlsChartSeriesPatch,
	XlsChartLabelsInput,
	XlsErrorBarsInput,
	XlsTrendlineInput,
} from './legacy-excel-chart-parts-edit.js';
export type { XlsChartGroupPatch, XlsChartView3dPatch, XlsNewChartType } from './legacy-excel-chart-type-edit.js';
export type { XlsChartInput } from './legacy-excel-chart-objects.js';

/** Looks and place of a picture in a chart, in points from the corner of the chart. */
export type XlsNewChartPictureInput = XlsPictureLooks & XlsChartPlacementInput & { left: number; top: number };

/** A chart. Reads are snapshots; every change commits one document revision. */
export class XlsChartNode {
	readonly #document: XlsDocument;
	readonly #sheet: XlsSheetNode;
	/** Object id, unique on its sheet; 0 for the chart of a chart sheet. */
	readonly id: number;
	constructor(document: XlsDocument, sheet: XlsSheetNode, id: number) {
		this.#document = document;
		this.#sheet = sheet;
		this.id = id;
		Object.freeze(this);
	}
	#edit(apply: (chart: ChartPartsEditor) => void): void {
		const document = this.#document, tab = this.#sheet.index, { id } = this;
		// Refuse a handle of a removed chart before anything runs.
		void this.snapshot;
		const values = valuesOf(document);
		document.editRules(tab, 'charts', (editor) => editChart(editor, tab, id, values, apply),
			(sheet) => sheet.charts.some((item) => item.id === id));
	}
	get snapshot(): XlsReadonly<XlsChart> {
		const found = this.#document.sheetObjects(this.#sheet.index).charts.find((item) => item.id === this.id);
		if (!found) throw new UnsupportedOle2EditError('chart-not-found');
		return found;
	}
	get name(): string | undefined { return this.snapshot.name; }
	set name(name: string) { this.place({ name }); }
	/** Alternative text. */
	get description(): string | undefined { return this.snapshot.description; }
	set description(description: string) { this.place({ description }); }
	/** Type of the first chart group; a combined chart has more in `groups`. */
	get type(): XlsChartType { return this.snapshot.type; }
	get groups(): XlsReadonly<XlsChartGroup[]> { return this.snapshot.groups; }
	get title(): XlsReadonly<XlsChartText> | undefined { return this.snapshot.title; }
	get axes(): { readonly [K in XlsChartAxisName]?: XlsReadonly<XlsChartAxis> } { return this.snapshot.axes; }
	get legend(): XlsLegendPosition | undefined { return this.snapshot.legend?.position; }
	get series(): XlsReadonly<XlsChartSeries[]> { return this.snapshot.series; }
	/** Shapes and text boxes drawn inside the chart. Their positions count in points from its top left corner. */
	get shapes(): readonly XlsShapeNode[] { return Object.freeze(this.snapshot.shapes.map((item) => new XlsShapeNode(this.#document, this.#sheet, item.id, this.id))); }
	/** Draws a preset shape such as `rectangle`, or a `textBox`, inside the chart. */
	insertShape(type: string, input: XlsNewChartShapeInput): XlsShapeNode { return addShapeNode(this.#document, this.#sheet, type, inChart(input), this.id); }
	/** Draws an outline of lines and curves inside the chart. */
	insertFreeform(path: XlsShapePathInput, input: Omit<XlsNewChartShapeInput, 'type' | 'adjustments'>): XlsShapeNode { return addFreeformNode(this.#document, this.#sheet, path, inChart(input), this.id); }
	insertWordArt(text: string, input: XlsNewChartWordArtInput): XlsShapeNode { return addWordArtNode(this.#document, this.#sheet, text, inChart(input), this.id); }
	/** Draws a line, or a connector whose ends can hold on to shapes of the chart. */
	insertConnector(kind: XlsConnectorKind, from: XlsChartConnectorEnd, to: XlsChartConnectorEnd, input: XlsNewConnectorInput = {}): XlsShapeNode { return addConnectorNode(this.#document, this.#sheet, kind, from, to, input, this.id); }
	/** Groups shapes of the chart by object id. */
	groupShapes(ids: readonly number[], name?: string): XlsShapeNode { return addGroupNode(this.#document, this.#sheet, ids, name, this.id); }
	/** Pictures inside the chart. */
	get pictures(): readonly XlsPictureNode[] { return Object.freeze(this.snapshot.pictures.map((item) => new XlsPictureNode(this.#document, this.#sheet, item.id, this.id))); }
	/** Puts a PNG, JPEG, BMP, EMF or placeable WMF image in the chart. */
	insertPicture(image: XlsImageSource, input: XlsNewChartPictureInput): XlsPictureNode { return addPictureNode(this.#document, this.#sheet, image, inChart(input), this.id); }
	/** Form controls on a chart sheet. */
	get controls(): readonly XlsControlNode[] { return Object.freeze(this.snapshot.controls.map((item) => new XlsControlNode(this.#document, this.#sheet, item.id, this.id))); }
	/** Adds a form control to a chart sheet. As in Excel, a chart on a worksheet takes none. */
	insertControl(kind: XlsNewControlKind, input: XlsNewChartControlInput): XlsControlNode { return addControlNode(this.#document, this.#sheet, kind, inChart(input), this.id); }
	/** Parts of the chart this package keeps but does not describe. */
	get unsupported(): readonly string[] { return this.snapshot.unsupported; }
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points; undefined for a chart sheet. */
	get bounds(): XlsBounds | undefined { void this.snapshot; return this.id ? boundsOf(this.#document, this.#sheet.index, this.id) : undefined; }
	/** Sets the title, from text or a cell. `null` removes it. */
	setTitle(title: XlsChartTextInput | null): void { const own = structuredClone(title); this.#edit((chart) => chart.setTitle(own)); }
	/** Shows the legend on one side of the chart. `null` removes it. */
	setLegend(position: Exclude<XlsLegendPosition, 'manual'> | null): void { this.#edit((chart) => chart.setLegend(position)); }
	setAxis(axis: XlsChartAxisName, patch: XlsChartAxisPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setAxis(axis, own)); }
	/** Changes the type, stacking or proportions of a chart group. */
	setGroup(index: number, patch: XlsChartGroupPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setGroup(index, own)); }
	/** Gives all series one type. `setGroup` changes one group of a combined chart. */
	setType(type: XlsChartType, grouping?: XlsChartGrouping): void { this.#edit((chart) => chart.setType(type, grouping)); }
	/** Changes the data, name or formatting of a series by its position in `series`. */
	setSeries(index: number, patch: XlsChartFullSeriesPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setSeries(index, own)); }
	/** Formats one point of a series, such as a slice of a pie. */
	setPoint(series: number, point: number, patch: XlsChartFullPointPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setPoint(series, point, own)); }
	/** Adds a series after the others and returns its position. */
	addSeries(series: XlsChartFullSeriesInput): number {
		const own = structuredClone(series);
		let index = 0;
		this.#edit((chart) => { index = chart.addSeries(own); });
		return index;
	}
	/** Removes a series with its trend lines, error bars and labels. The last one cannot be removed. */
	removeSeries(index: number): void { this.#edit((chart) => chart.removeSeries(index)); }
	/** Formats the background and border of the whole chart, the plot area, or the walls and floor of a 3-D chart. */
	setArea(part: 'chart' | 'plot' | 'walls' | 'floor', patch: Pick<XlsChartPointPatch, 'fill' | 'line'>): void {
		const own = structuredClone(patch);
		this.#edit((chart) => part === 'walls' || part === 'floor' ? chart.setSurface(part, own) : chart.setArea(part, own));
	}
	setFont(part: 'title' | 'legend' | 'dataTable', font: XlsChartFontPatch): void { const own = structuredClone(font); this.#edit((chart) => chart.setFont(part, own)); }
	/** Adds a trend line to a series and returns its position in `trendlines`. */
	addTrendline(series: number, trendline: XlsTrendlineInput): number {
		const own = structuredClone(trendline);
		let index = 0;
		this.#edit((chart) => { index = chart.addTrendline(series, own); });
		return index;
	}
	setTrendline(series: number, index: number, patch: XlsTrendlineInput): void { const own = structuredClone(patch); this.#edit((chart) => chart.setTrendline(series, index, own)); }
	removeTrendline(series: number, index: number): void { this.#edit((chart) => chart.removeTrendline(series, index)); }
	/** Adds, changes or, with `null`, removes the error bars of a series along one axis. */
	setErrorBars(series: number, axis: 'x' | 'y', input: XlsErrorBarsInput | null): void { const own = structuredClone(input); this.#edit((chart) => chart.setErrorBars(series, axis, own)); }
	/** Shows the values in a table below the plot area. `null` removes it. */
	setDataTable(input: Partial<XlsChartDataTable> | null): void { const own = structuredClone(input); this.#edit((chart) => chart.setDataTable(own)); }
	/** Reads the referenced cells again, for the values and texts stored with the chart. */
	refresh(): void { this.#edit((chart) => chart.refresh()); }
	setOptions(options: XlsChartOptions): void { const own = structuredClone(options); this.#edit((chart) => chart.setOptions(own)); }
	/** Moves, resizes or relabels a chart on a worksheet. What `input` leaves out stays. */
	place(input: XlsObjectInput): void {
		const own = detach(input), tab = this.#sheet.index;
		if (!this.id) throw new UnsupportedOle2EditError('chart-sheet-has-no-position');
		this.#document.editRules(tab, 'charts', (editor) => moveObject(editor, tab, this.id, own, isChart));
	}
	/** Removes a chart from its worksheet. A chart sheet is removed as a sheet. */
	remove(): void {
		const tab = this.#sheet.index;
		if (!this.id) throw new UnsupportedOle2EditError('chart-is-a-sheet');
		this.#document.editRules(tab, 'charts', (editor) => removeChart(editor, tab, this.id),
			(sheet) => !sheet.charts.some((item) => item.id === this.id));
	}
}

const valuesOf = (document: XlsDocument): ChartValues => (tab, range) => document.rangeValues(tab, range);

/** Used by `XlsDocument.refreshCharts`. */
export function refreshCharts(document: XlsDocument): void {
	const values = valuesOf(document);
	for (const { index: tab, charts } of document.sheets)
		if (charts.length)
			document.editRules(tab, 'charts', (editor) => {
				for (const { id } of charts) editChart(editor, tab, id, values, (chart) => chart.refresh());
			});
}

/** Used by `XlsSheetNode.insertChart`. */
export function addChartNode(document: XlsDocument, sheet: XlsSheetNode, input: XlsChartInput, position: XlsNewObjectInput): XlsChartNode {
	const own = structuredClone(input), place = detach(position), tab = sheet.index;
	let id = 0;
	document.editRules(tab, 'charts', (editor) => { id = insertChart(editor, tab, own, place, valuesOf(document)); },
		(next) => next.charts.some((item) => item.id === id && item.series.length === own.series.length));
	return new XlsChartNode(document, sheet, id);
}
/** Used by `XlsDocument.addChartSheet`. */
export const chartSheetWriter = (document: XlsDocument, name: string, at: number, input: XlsChartInput) => {
	const own = structuredClone(input);
	return (editor: Parameters<typeof addChartSheet>[0]): void => addChartSheet(editor, name, at, own, valuesOf(document));
};
