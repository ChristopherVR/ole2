import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, readXlsWorkbook, type XlsChartInput, type XlsDocument } from '../src/index.js';
import { XlsDrawing, XlsDrawingGroup } from '../src/legacy-excel-drawing.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument =>
	parseXls(
		new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-objects.xls', import.meta.url))),
	);
const sheet = (document: XlsDocument, name: string) =>
	document.sheets.find((item) => item.name === name)!;

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

function data(): XlsDocument {
	const document = createXls({ sheets: ['Data', 'Charts'] });
	const rows = [
		['Month', 'North', 'South'],
		['Jan', 10, 4],
		['Feb', 14, 9],
		['Mar', 7, 12],
	];
	document.sheets[0]!.setCells(
		rows.flatMap((row, r) => row.map((value, col) => ({ row: r, col, value }))),
	);
	return document;
}
const series = (col: string) => ({
	name: { formula: `Data!$${col}$1` },
	values: `Data!$${col}$2:$${col}$4`,
	categories: 'Data!$A$2:$A$4',
});
const at = { row: 1, col: 1 };

describe('XLS charts', () => {
	it('reads the charts of an Excel file', () => {
		const document = load();
		const charts = sheet(document, 'Charts').charts;
		expect(
			charts.map(({ name, type, legend, title, series: list }) => [name, type, legend, title?.text, list.length]),
		).toEqual([
			['Columns', 'column', 'bottom', 'Sales by month', 2],
			['Stacked bars', 'bar', undefined, undefined, 2],
			['Lines', 'line', 'right', undefined, 2],
			['Pie', 'pie', 'right', 'Share', 1],
			['Scatter', 'scatter', 'right', undefined, 1],
			['Areas', 'area', 'right', undefined, 2],
			['Mixed', 'column', 'right', undefined, 2],
			['Doughnut', 'doughnut', 'right', undefined, 1],
		]);
		expect(charts[0]!.series[0]).toMatchObject({
			name: { text: 'North', formula: 'Data!$B$1' },
			values: { formula: 'Data!$B$2:$B$5', cache: [10, 14, 7, 18] },
			categories: { formula: 'Data!$A$2:$A$5', cache: ['Jan', 'Feb', 'Mar', 'Apr'] },
			fill: { type: 'solid', rgb: 'FF0000' },
		});
		expect(charts[0]!.axes).toMatchObject({
			category: { kind: 'category', title: { text: 'Month' }, majorGridlines: false },
			value: { title: { text: 'Units' }, min: 0, max: 20, majorUnit: 5, numFmt: '0.0', majorGridlines: true },
		});
		expect(charts[1]!.groups).toMatchObject([{ grouping: 'stacked', overlap: 100, gap: 150 }]);
		expect(charts[6]!.groups).toMatchObject([
			{ type: 'column', secondary: false },
			{ type: 'line', secondary: true },
		]);
		expect(charts[6]!.series[1]!.group).toBe(1);
		expect(charts[7]!.groups[0]!.holeSize).toBe(50);
		expect(charts[0]!.bounds).toMatchObject({ width: expect.closeTo(240, 0), height: expect.closeTo(170, 0) });
		expect(sheet(document, 'Charts').snapshot.unsupported).not.toContain('charts');
		const own = sheet(document, 'Chart sheet').charts;
		expect(own.map(({ id, title, series: list }) => [id, title?.text, list.length])).toEqual([[0, 'Own tab', 2]]);
	});

	it.each(['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as const)('creates a %s chart', (type) => {
		const document = data();
		const chart = document.sheets[1]!.insertChart({ type, series: [series('B')] }, { ...at, name: 'New' });
		expect(chart.snapshot).toMatchObject({ type, name: 'New', legend: { position: 'right' }, unsupported: [] });
		expect(chart.title).toBeUndefined();
		expect(chart.series[0]).toMatchObject({
			name: { text: 'North', formula: 'Data!$B$1' },
			values: { formula: 'Data!$B$2:$B$4', cache: [10, 14, 7] },
			categories: { formula: 'Data!$A$2:$A$4', cache: ['Jan', 'Feb', 'Mar'] },
		});
		reopen(document);
		chart.remove();
		expect(document.sheets[1]!.charts).toHaveLength(0);
		const stream = parseXlsStream(reopen(document).getStream('Workbook')!);
		expect(new XlsDrawing(stream.substreams[1]!.records).shapes()).toHaveLength(0);
		expect(() => new XlsDrawingGroup(stream.globals)).not.toThrow();
	});

	it('creates a chart with all options, and a chart sheet', () => {
		const document = data();
		const input: XlsChartInput = {
			type: 'column',
			grouping: 'percent',
			series: [{ ...series('B'), fill: { rgb: '112233' }, line: { rgb: 'FF0000', weight: 'medium' } }, series('C')],
			title: { formula: 'Data!$A$1' },
			legend: 'top',
			axes: {
				category: { title: 'When', reversed: true },
				value: { title: 'How much', numFmt: '0.0%', majorGridlines: false, minorGridlines: true },
			},
			options: { gap: 40 },
		};
		const chart = document.sheets[1]!.insertChart(input, at);
		expect(chart.snapshot).toMatchObject({
			title: { text: 'Month', formula: 'Data!$A$1' },
			legend: { position: 'top' },
			groups: [{ grouping: 'percent', overlap: 100, gap: 40 }],
			series: [
				{ order: 0, fill: { type: 'solid', rgb: '112233' }, line: { rgb: 'FF0000', weight: 'medium' } },
				{ order: 1 },
			],
			axes: {
				category: { title: { text: 'When' }, reversed: true },
				value: { title: { text: 'How much' }, numFmt: '0.0%', majorGridlines: false, minorGridlines: true },
			},
		});
		const own = document.addChartSheet('Own', input, 0);
		expect([own.kind, own.charts[0]!.series.length]).toEqual(['chart', 2]);
		own.charts[0]!.setTitle('Changed');
		expect(() => own.charts[0]!.remove()).toThrow('chart-is-a-sheet');
		expect(() => own.charts[0]!.place({ width: 10 })).toThrow('chart-sheet-has-no-position');
		const saved = reopen(document);
		expect(saved.sheets[0]!.charts[0]!.title).toEqual({ text: 'Changed' });
		own.remove();
		expect(reopen(document).sheets).toHaveLength(2);
	});

	it('edits the charts of an Excel file and keeps the others', () => {
		const document = load();
		const charts = sheet(document, 'Charts').charts;
		const [columns, bars, lines, pie, scatter, areas, mixed] = charts;
		const untouched = charts[7]!.snapshot;
		columns!.setTitle('New title');
		columns!.setLegend('left');
		columns!.setAxis('value', { min: null, max: 30, title: 'Pieces', majorGridlines: false });
		// Titles of upright axes read upwards, as those Excel adds.
		bars!.setAxis('category', { title: 'Upright' });
		bars!.setAxis('value', { title: 'Level' });
		expect([columns!.snapshot.axes.value, bars!.snapshot.axes.category, bars!.snapshot.axes.value].map((axis) => axis!.titleRotation)).toEqual([90, 90, 0]);
		// A line alone can go, or the whole axis as in Excel.
		columns!.setAxis('category', { line: false });
		expect(columns!.snapshot.axes.category).toMatchObject({ line: false, labels: 'nextToAxis' });
		expect(columns!.snapshot.axes.category).not.toHaveProperty('hidden');
		columns!.setAxis('category', { hidden: true });
		expect(columns!.snapshot.axes.category).toMatchObject({ line: false, hidden: true });
		columns!.setAxis('category', { hidden: false });
		expect(columns!.snapshot.axes.category).toMatchObject({ line: true });
		expect(columns!.snapshot.axes.category).not.toHaveProperty('hidden');
		columns!.setSeries(1, { values: 'Data!$B$2:$B$4', name: 'Renamed', fill: { rgb: '123456' } });
		expect(columns!.addSeries({ values: 'Data!$C$2:$C$5' })).toBe(2);
		expect(columns!.snapshot).toMatchObject({
			title: { text: 'New title' },
			legend: { position: 'left' },
			axes: { value: { max: 30, majorUnit: 5, title: { text: 'Pieces' }, majorGridlines: false } },
			series: [
				{ order: 0 },
				{ name: { text: 'Renamed' }, values: { cache: [10, 14, 7] }, fill: { rgb: '123456' } },
				{ order: 2, values: { cache: [4, 9, 12, 6] } },
			],
		});
		expect(columns!.axes.value!.min).toBeUndefined();
		bars!.setGroup(0, { type: 'column', grouping: 'percent' });
		expect(bars!.groups).toMatchObject([{ type: 'column', grouping: 'percent', overlap: 100 }]);
		lines!.removeSeries(0);
		expect(lines!.series).toMatchObject([
			{ name: { text: 'South' }, order: 0, values: { cache: [4, 9, 12, 6] } },
		]);
		lines!.setSeries(0, {
			line: { rgb: '445566', style: 'dash' },
			marker: { type: 'circle', size: 10, rgb: '12AB56' },
			smooth: true,
		});
		expect(lines!.series[0]).toMatchObject({
			line: { rgb: '445566', style: 'dash' },
			marker: { type: 'circle', size: 10, rgb: '12AB56' },
			smooth: true,
		});
		pie!.setPoint(0, 2, { fill: { rgb: 'ABCDEF' }, explosion: 15 });
		pie!.setTitle(null);
		pie!.setLegend(null);
		expect(pie!.series[0]!.points![2]).toMatchObject({ index: 2, fill: { rgb: 'ABCDEF' }, explosion: 15 });
		expect([pie!.title, pie!.legend]).toEqual([undefined, undefined]);
		scatter!.setAxis('category', { min: 5, logarithmic: true });
		areas!.setArea('plot', { fill: { rgb: 'EEEEEE' }, line: { style: 'dot' } });
		areas!.setArea('chart', { fill: { type: 'none' } });
		areas!.setOptions({ emptyCells: 'zero', visibleOnly: false });
		expect(areas!.snapshot).toMatchObject({
			plotArea: { fill: { rgb: 'EEEEEE' }, line: { style: 'dot' } },
			chartArea: { fill: { type: 'none' } },
			emptyCells: 'zero',
			visibleOnly: false,
		});
		mixed!.setAxis('secondaryValue', { title: 'Second' });
		expect(mixed!.axes.secondaryValue!.title).toEqual({ text: 'Second' });
		columns!.place({ row: 40, col: 0, width: 300, height: 150 });
		expect(columns!.bounds).toMatchObject({ left: 0, width: 300 });
		expect(charts[7]!.snapshot).toEqual(untouched);
		const saved = reopen(document);
		expect(sheet(saved, 'Charts').charts).toHaveLength(8);
	});

	it('follows sheets that are renamed, copied and removed', () => {
		const document = data();
		document.sheets[0]!.insertChart({ type: 'line', series: [series('B')] }, { row: 6, col: 0 });
		document.sheets[1]!.insertChart({ type: 'line', series: [series('B')] }, at);
		const values = (index: number) => document.sheets[index]!.charts[0]!.series[0]!.values.formula;
		document.sheets[0]!.name = 'New name';
		expect([values(0), values(1)]).toEqual(["'New name'!$B$2:$B$4", "'New name'!$B$2:$B$4"]);
		document.sheets[0]!.copy('Copy');
		expect([values(1), values(2)]).toEqual(['Copy!$B$2:$B$4', "'New name'!$B$2:$B$4"]);
		document.sheets[1]!.charts[0]!.setTitle('Only the copy');
		expect(document.sheets[0]!.charts[0]!.title).toBeUndefined();
		document.sheets[0]!.remove();
		expect(values(1)).toContain('#REF!');
		reopen(document);
	});

	it('accepts names and several areas, and stores current values', () => {
		const document = data();
		document.defineName('Sales', 'Data!$C$2:$C$4');
		const chart = document.sheets[1]!.insertChart(
			{ type: 'column', series: [{ values: 'Sales' }, { values: '(Data!$B$2,Data!$C$3:$C$4)', name: 'Two areas' }] },
			at,
		);
		expect(chart.series).toMatchObject([
			{ values: { formula: 'Sales', cache: [4, 9, 12] } },
			{ values: { formula: '(Data!$B$2,Data!$C$3:$C$4)', cache: [10, 9, 12] } },
		]);
		chart.setSeries(0, { values: 'Data!B2:B3', name: null, categories: null });
		expect(chart.series[0]!.values).toEqual({ formula: 'Data!$B$2:$B$3', cache: [10, 14] });
		reopen(document);
	});

	it('refuses what it cannot do and changes nothing', () => {
		const document = data();
		const chart = document.sheets[1]!.insertChart({ type: 'column', series: [series('B')] }, at);
		const pie = document.sheets[1]!.insertChart({ type: 'pie', series: [series('B')] }, at);
		const before = document.serialize();
		const { revision } = document;
		const cases: [() => void, string][] = [
			[() => chart.setSeries(0, { values: 'SUM(Data!$B$2:$B$4)' }), 'invalid-chart-reference'],
			[() => chart.setSeries(0, { values: '$B$2:$B$4' }), 'invalid-chart-reference'],
			[() => chart.setSeries(0, { values: 'Data!$B:$B' }), 'chart-range-too-large'],
			[() => chart.setSeries(0, { marker: { type: 'circle' } }), 'series-has-no-markers'],
			[() => chart.setSeries(4, { name: 'x' }), 'chart-series-not-found'],
			[() => chart.setSeries(0, { fill: { rgb: 'red' } }), 'invalid-color'],
			[() => chart.removeSeries(0), 'last-chart-series'],
			[() => chart.setAxis('secondaryValue', { min: 1 }), 'axis-not-found'],
			[() => chart.setAxis('value', { min: 5, max: 1 }), 'invalid-chart-value'],
			[() => chart.setAxis('category', { min: 5 }), 'not-a-value-axis'],
			[() => pie.setAxis('value', { min: 5 }), 'axis-not-found'],
			[() => pie.setGroup(0, { holeSize: 30 }), 'not-a-doughnut-chart'],
			[() => chart.setTitle('x'.repeat(256)), 'invalid-chart-text'],
			[() => document.sheets[1]!.insertChart({ type: 'column', series: [] }, at), 'chart-needs-series'],
			[() => document.sheets[1]!.insertChart({ type: 'funnel' as 'line', series: [series('B')] }, at), 'chart-type-not-supported'],
			[() => document.addChartSheet('Data', { type: 'line', series: [series('B')] }), 'duplicate-sheet-name'],
		];
		for (const [run, reason] of cases) expect(run, reason).toThrow(reason);
		expect(document.revision).toBe(revision);
		expect(document.serialize()).toEqual(before);
		pie.remove();
		expect(() => pie.setTitle('gone')).toThrow('chart-not-found');
	});

	it('survives damaged chart records', () => {
		const source = load().getStream('Workbook')!;
		let state = 7;
		const random = (limit: number): number => {
			state = (Math.imul(state, 1103515245) + 12345) >>> 0;
			return Math.floor((state / 2 ** 32) * limit);
		};
		for (let round = 0; round < 60; round++) {
			const bytes = new Uint8Array(source);
			for (let i = 0; i < 20; i++) bytes[26000 + random(bytes.length - 26000)] = random(256);
			try {
				readXlsWorkbook(bytes);
			} catch (error) {
				expect((error as Error).name).toBe('XlsReadError');
			}
		}
	});
});
