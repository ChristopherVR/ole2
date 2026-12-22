/**
 * Handle for a chart on a slide.
 *
 * @module ppt/chart-model
 */

import type { PptShape } from '../ppt-document.js';
import type { XlsChart } from '../legacy-excel-chart-read.js';
import type { XlsChartNode } from '../xls-charts.js';
import type { XlsDocument, XlsReadonly } from '../xls-document.js';
import type { PptChartData } from './chart/chart-data.js';
import { drawChart, findChart, refreshChart, setChartData, type ChartProgram, type ChartSize } from './edit/charts.js';

export type { PptChartData } from './chart/chart-data.js';
export type { PptChartInput } from './edit/charts.js';

export interface ChartHost {
	program: () => ChartProgram;
	revision: () => number;
	open: () => XlsDocument;
	size: () => ChartSize;
	store: (workbook: XlsDocument | undefined, preview: Uint8Array | undefined, revision: number) => void;
}
export interface PptChartEditOptions {
	/** Picture to show instead of the drawn one. */
	readonly preview?: Uint8Array;
}

export class PptChart {
	/** The shape that shows the chart. Delete it to remove the chart. */
	readonly shape: PptShape;
	readonly #host: ChartHost;
	constructor(shape: PptShape, host: ChartHost) {
		this.shape = shape;
		this.#host = host;
		Object.freeze(this);
	}
	/** Program the chart belongs to: Excel, or Microsoft Graph of older versions. */
	get program(): ChartProgram {
		return this.#host.program();
	}
	/** Everything the chart reader knows: type, groups, title, axes, legend, series with formatting. */
	get snapshot(): XlsReadonly<XlsChart> {
		return findChart(this.#host.open()).chart.snapshot;
	}
	get type(): XlsChart['type'] {
		return this.snapshot.type;
	}
	get title(): string | undefined {
		return this.snapshot.title?.text;
	}
	get series(): XlsReadonly<XlsChart['series']> {
		return this.snapshot.series;
	}
	/**
	 * Change the chart and its cells in one step. `change` gets the chart and
	 * the workbook behind it, with the API of the Excel documents; a Graph
	 * chart appears as a workbook with a sheet `Datasheet`. The picture on the
	 * slide is drawn again. If `change` throws, nothing changes.
	 */
	edit(change: (chart: XlsChartNode, workbook: XlsDocument) => void, options: PptChartEditOptions = {}): void {
		const { preview } = options;
		const own = preview && new Uint8Array(preview);
		const revision = this.#host.revision();
		const workbook = this.#host.open();
		const before = workbook.revision;
		change(findChart(workbook).chart, workbook);
		if (workbook.revision === before && !own) return;
		refreshChart(workbook);
		this.#host.store(workbook, own ?? drawChart(workbook, this.#host.size()), revision);
	}
	/** Replace the data. Formatting stays with the series at the same position. */
	setData(data: PptChartData, options: PptChartEditOptions = {}): void {
		const own = structuredClone(data) as PptChartData;
		this.edit((_chart, workbook) => setChartData(workbook, own), options);
	}
	/** Draw the picture again, for example after resizing the shape. Surface charts keep the picture they have. */
	redraw(): void {
		const revision = this.#host.revision();
		const preview = drawChart(this.#host.open(), this.#host.size());
		if (preview) this.#host.store(undefined, preview, revision);
	}
}
