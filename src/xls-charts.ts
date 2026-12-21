/** Handles for charts, on worksheets and as chart sheets. */
import type {
	ChartEditor,
	ChartValues,
	XlsChartAxisPatch,
	XlsChartGroupPatch,
	XlsChartOptions,
	XlsChartPointPatch,
	XlsChartSeriesInput,
	XlsChartSeriesPatch,
	XlsChartTextInput,
} from './legacy-excel-chart-edit.js';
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
	XlsChartGroup,
	XlsChartSeries,
	XlsChartText,
	XlsChartType,
	XlsLegendPosition,
} from './legacy-excel-chart-read.js';
import { SheetGrid, type XlsAnchor, type XlsBounds } from './legacy-excel-anchor.js';
import { isChart } from './legacy-excel-object-read.js';
import { placeObject, type XlsObjectInput } from './legacy-excel-picture-edit.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import type { XlsDocument, XlsReadonly, XlsSheetNode } from './xls-document.js';
import { detach, recordsOf, streamOf, type XlsNewObjectInput } from './xls-objects.js';

export type {
	XlsChartAxisPatch,
	XlsChartFillInput,
	XlsChartGroupPatch,
	XlsChartLineInput,
	XlsChartMarkerInput,
	XlsChartOptions,
	XlsChartPointPatch,
	XlsChartSeriesInput,
	XlsChartSeriesPatch,
	XlsChartTextInput,
	XlsNewChartType,
} from './legacy-excel-chart-edit.js';
export type { XlsChartInput } from './legacy-excel-chart-objects.js';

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
	#edit(apply: (chart: ChartEditor) => void): void {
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
	/** Parts of the chart this package keeps but does not describe. */
	get unsupported(): readonly string[] { return this.snapshot.unsupported; }
	get anchor(): XlsReadonly<XlsAnchor> | undefined { return this.snapshot.anchor; }
	/** Position and size in points; undefined for a chart sheet and for a chart in a group. */
	get bounds(): XlsBounds | undefined {
		const { anchor } = this.snapshot;
		if (!anchor) return undefined;
		const stream = streamOf(this.#document);
		return new SheetGrid(stream.globals, recordsOf(stream, this.#sheet.index)).bounds(anchor as XlsAnchor);
	}
	/** Sets the title, from text or a cell. `null` removes it. */
	setTitle(title: XlsChartTextInput | null): void { const own = structuredClone(title); this.#edit((chart) => chart.setTitle(own)); }
	/** Shows the legend on one side of the chart. `null` removes it. */
	setLegend(position: Exclude<XlsLegendPosition, 'manual'> | null): void { this.#edit((chart) => chart.setLegend(position)); }
	setAxis(axis: XlsChartAxisName, patch: XlsChartAxisPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setAxis(axis, own)); }
	/** Changes the type, stacking or proportions of a chart group. */
	setGroup(index: number, patch: XlsChartGroupPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setGroup(index, own)); }
	/** Changes the data, name or formatting of a series by its position in `series`. */
	setSeries(index: number, patch: XlsChartSeriesPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setSeries(index, own)); }
	/** Formats one point of a series, such as a slice of a pie. */
	setPoint(series: number, point: number, patch: XlsChartPointPatch): void { const own = structuredClone(patch); this.#edit((chart) => chart.setPoint(series, point, own)); }
	/** Adds a series after the others and returns its position. */
	addSeries(series: XlsChartSeriesInput): number {
		const own = structuredClone(series);
		let index = 0;
		this.#edit((chart) => { index = chart.addSeries(own); });
		return index;
	}
	/** Removes a series with its trend lines, error bars and labels. The last one cannot be removed. */
	removeSeries(index: number): void { this.#edit((chart) => chart.removeSeries(index)); }
	/** Formats the background and border of the whole chart or of the plot area. */
	setArea(part: 'chart' | 'plot', patch: Pick<XlsChartPointPatch, 'fill' | 'line'>): void { const own = structuredClone(patch); this.#edit((chart) => chart.setArea(part, own)); }
	setOptions(options: XlsChartOptions): void { const own = structuredClone(options); this.#edit((chart) => chart.setOptions(own)); }
	/** Moves, resizes or relabels a chart on a worksheet. What `input` leaves out stays. */
	place(input: XlsObjectInput): void {
		const own = detach(input), tab = this.#sheet.index;
		if (!this.id) throw new UnsupportedOle2EditError('chart-sheet-has-no-position');
		this.#document.editRules(tab, 'charts', (editor) => placeObject(editor, tab, this.id, own, isChart));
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
