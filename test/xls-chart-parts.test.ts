import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	createXls,
	parseOle2,
	parseXls,
	readXlsWorkbook,
	type XlsChartInput,
	type XlsChartNode,
	type XlsChartType,
	type XlsDocument,
} from '../src/index.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const rows = [
	['Month', 'North', 'South', 'West', 'Size'],
	['Jan', 10, 4, 12, 3],
	['Feb', 14, 9, 16, 5],
	['Mar', 7, 12, 14, 2],
	['Apr', 18, 6, 20, 8],
];
function data(): XlsDocument {
	const document = createXls({ sheets: ['Data', 'Charts'] });
	document.sheets[0]!.setCells(
		rows.flatMap((row, r) => row.map((value, col) => ({ row: r, col, value }))),
	);
	return document;
}
const S = (col: string, rest: object = {}) => ({
	name: { formula: `Data!$${col}$1` },
	values: `Data!$${col}$2:$${col}$5`,
	categories: 'Data!$A$2:$A$5',
	...rest,
});
const at = { row: 1, col: 1 };
const insert = (document: XlsDocument, input: XlsChartInput): XlsChartNode =>
	document.sheets[1]!.insertChart(input, at);

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

const TYPES: XlsChartType[] = [
	'column',
	'bar',
	'line',
	'area',
	'pie',
	'doughnut',
	'scatter',
	'bubble',
	'radar',
	'filledRadar',
	'surface',
	'pieOfPie',
	'barOfPie',
];

describe('XLS chart types', () => {
	it('creates every type and turns each into every other', { timeout: 30_000 }, () => {
		const document = data();
		for (const type of TYPES) {
			const chart = insert(document, { type, series: [S('B'), S('C')] });
			expect(chart.type).toBe(type);
			for (const next of TYPES) {
				chart.setType(next);
				expect(chart.groups).toHaveLength(1);
				expect([next, chart.type, chart.series.length]).toEqual([next, next, 2]);
			}
		}
		reopen(document);
	});

	it('creates 3-D charts and makes them flat again', () => {
		const document = data();
		for (const type of ['column', 'bar', 'line', 'area', 'pie'] as const) {
			const chart = insert(document, {
				type,
				series: [S('B'), S('C')],
				options: { view3d: { rotation: 30, elevation: 20 } },
			});
			expect(chart.groups[0]!.view3d).toMatchObject({ rotation: 30, elevation: 20 });
			if (type !== 'pie') chart.setArea('walls', { fill: { rgb: 'FFFF99' } });
			chart.setGroup(0, { view3d: null });
			expect(chart.groups[0]!.view3d).toBeUndefined();
		}
		reopen(document);
	});

	it('combines types and uses secondary axes', () => {
		const document = data();
		const chart = insert(document, {
			type: 'column',
			series: [S('B'), S('C', { type: 'line' }), S('D', { type: 'area', secondary: true })],
			axes: { secondaryValue: { max: 40 } },
		});
		const shape = () => chart.groups.map((group) => `${group.type}${group.secondary ? 2 : 1}`);
		expect(shape()).toEqual(['column1', 'line1', 'area2']);
		expect(chart.series.map((item) => item.group)).toEqual([0, 1, 2]);
		expect(chart.axes.secondaryValue).toMatchObject({ max: 40 });
		chart.setSeries(2, { secondary: false });
		expect(shape()).toEqual(['area1', 'column1', 'line1']);
		expect(chart.series.map((item) => item.group)).toEqual([1, 2, 0]);
		expect(chart.axes.secondaryValue).toBeUndefined();
		chart.setSeries(1, { type: 'scatter' });
		expect(shape()).toEqual(['area1', 'column1', 'scatter2']);
		chart.removeSeries(1);
		expect(shape()).toEqual(['area1', 'column1']);
		reopen(document);
	});

	it('writes stock, bubble and pie-of-pie settings', () => {
		const document = data();
		const stock = insert(document, { type: 'stock', series: [S('B'), S('D'), S('C'), S('E')] });
		expect(stock.groups[0]).toMatchObject({ type: 'line', highLowLines: {}, upDownBars: { gap: 150 } });
		const bubble = insert(document, {
			type: 'bubble',
			series: [S('B', { categories: 'Data!$C$2:$C$5', bubbleSizes: 'Data!$E$2:$E$5' })],
			options: { bubbleScale: 50, bubbleSizeIs: 'width' },
		});
		expect(bubble.groups[0]).toMatchObject({ bubbleScale: 50, bubbleSizeIs: 'width' });
		expect(bubble.series[0]!.bubbleSizes).toMatchObject({ cache: [3, 5, 2, 8] });
		const pies = insert(document, {
			type: 'barOfPie',
			series: [S('B')],
			options: { split: { by: 'custom', points: [0, 3] }, secondSize: 60 },
		});
		expect(pies.groups[0]).toMatchObject({ split: { by: 'custom', points: [0, 3] }, secondSize: 60 });
		pies.setGroup(0, { split: { by: 'value', amount: 12 } });
		expect(pies.groups[0]!.split).toEqual({ by: 'value', amount: 12 });
		reopen(document);
	});
});

describe('XLS chart parts', () => {
	it('adds, changes and removes trend lines', () => {
		const document = data();
		const chart = insert(document, { type: 'column', series: [S('B'), S('C')] });
		expect(chart.addTrendline(0, { type: 'polynomial', order: 3, showEquation: true })).toBe(0);
		expect(chart.addTrendline(0, { type: 'movingAverage', period: 2, name: 'Average' })).toBe(1);
		chart.addTrendline(1, { forward: 1, intercept: 0, line: { rgb: 'FF0000' } });
		expect(chart.series).toHaveLength(2);
		expect(chart.series[0]!.trendlines).toMatchObject([
			{ type: 'polynomial', order: 3, showEquation: true },
			{ type: 'movingAverage', period: 2, name: 'Average' },
		]);
		chart.setTrendline(0, 0, { type: 'exponential', showEquation: false });
		chart.removeTrendline(0, 1);
		expect(chart.series[0]!.trendlines).toHaveLength(1);
		expect(chart.series[1]!.trendlines).toMatchObject([{ type: 'linear', forward: 1, intercept: 0 }]);
		chart.setType('pie');
		expect(chart.series.some((item) => item.trendlines)).toBe(false);
		reopen(document);
	});

	it('stores as many x lengths as the points have', () => {
		const document = createXls({ sheets: ['Data'] });
		[1, 2, 3].forEach((value, row) => document.sheets[0]!.setCells([{ row, col: 0, value }, { row, col: 1, value: value * 2 }]));
		const chart = document.sheets[0]!.insertChart({ type: 'scatter', series: [{ categories: 'Data!$A$1:$A$3', values: 'Data!$B$1:$B$3' }] }, { row: 5, col: 0 });
		chart.setErrorBars(0, 'x', { type: 'custom', plus: [1, 2, 3], minus: [3, 2, 1] });
		const stream = parseOle2(document.serialize()).getStream('Workbook')!;
		const view = new DataView(stream.buffer, stream.byteOffset, stream.length);
		const series: number[][] = [];
		for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true))
			if (view.getUint16(at, true) === 0x1003) series.push([view.getUint16(at + 8, true), view.getUint16(at + 10, true)]);
		// Excel reads only as many x lengths as the number of x values says.
		expect(series.slice(1).map((counts) => counts[0])).toEqual([3, 3]);
	});

	it('reads the chart parts Excel writes', () => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-chart-parts.xls', import.meta.url))));
		const charts = document.workbook.sheets[1]!.charts;
		expect(charts.map((chart) => [chart.name, chart.type, chart.unsupported])).toEqual([
			['Trends', 'scatter', []], ['Labels', 'column', []], ['Lines', 'line', []], ['Stock', 'line', []], ['Radar', 'radar', []],
			['Surface', 'surface', []], ['Pie of pie', 'pieOfPie', []], ['Columns 3-D', 'column', []], ['Bubbles', 'bubble', []],
		]);
		const [trends, labels, lines, stock, , , , columns, bubbles] = charts;
		expect(trends!.series[0]).toMatchObject({
			trendlines: [{ type: 'polynomial', order: 2, forward: 1, showEquation: true, showRSquared: true, name: 'Curve' }],
			errorBars: { y: { amount: 2 }, x: { type: 'custom', plus: { formula: 'Data!$D$2:$D$6', cache: [2, 5, 7, 6, 9] } } },
		});
		expect(labels!.dataTable).toBeDefined();
		expect(labels!.series[0]!.labels).toMatchObject({ value: true, category: true });
		expect(lines!.groups[0]).toMatchObject({ dropLines: {}, highLowLines: {}, upDownBars: { gap: 150 } });
		expect(stock!.series).toHaveLength(4);
		expect(columns!.groups[0]!.view3d).toMatchObject({ rotation: 30, elevation: 20 });
		expect(bubbles!.series[0]!.bubbleSizes).toMatchObject({ formula: 'Data!$C$2:$C$6', cache: [9, 11, 12, 14, 15] });
		reopen(document);
	});

	it('follows a renamed sheet in the lengths of error bars', () => {
		const document = data();
		const chart = insert(document, {
			type: 'scatter',
			series: [S('B', { categories: 'Data!$D$2:$D$5', errorBars: { y: { amount: 2, cap: false } } })],
		});
		chart.setErrorBars(0, 'x', { type: 'custom', plus: 'Data!$E$2:$E$5', minus: [1, 2, 3, 4] });
		document.sheets[0]!.name = 'Numbers';
		expect(chart.series[0]!.errorBars).toMatchObject({
			x: { plus: { formula: 'Numbers!$E$2:$E$5', cache: [3, 5, 2, 8] }, minus: { cache: [1, 2, 3, 4] } },
			y: { type: 'fixed', amount: 2, cap: false },
		});
		document.sheets[0]!.setCell(1, 4, 6);
		chart.refresh();
		expect(chart.series[0]!.errorBars!.x!.plus!.cache).toEqual([6, 5, 2, 8]);
		chart.setErrorBars(0, 'y', { include: 'plus', type: 'percent', amount: 5 });
		expect(chart.series[0]!.errorBars!.y).toMatchObject({ include: 'plus', type: 'percent', amount: 5 });
		chart.setErrorBars(0, 'x', null);
		expect(chart.series[0]!.errorBars!.x).toBeUndefined();
		reopen(document);
	});

	it('labels series and points, and shows a data table', () => {
		const document = data();
		const chart = insert(document, { type: 'column', series: [S('B', { labels: {} }), S('C')] });
		chart.setSeries(1, {
			labels: { seriesName: true, value: true, separator: '; ', position: 'center', numFmt: '0.00' },
		});
		chart.setPoint(1, 1, { labels: { text: 'Own' } });
		chart.setPoint(1, 2, { labels: null });
		expect(chart.series[0]!.labels).toMatchObject({ value: true, category: false });
		expect(chart.series[1]!.labels).toMatchObject({ seriesName: true, separator: '; ', position: 'center' });
		expect(chart.series[1]!.points).toHaveLength(2);
		chart.setDataTable({ outline: false });
		expect(chart.snapshot.dataTable).toMatchObject({ outline: false, legendKeys: true });
		chart.setSeries(1, { labels: null });
		chart.setDataTable(null);
		expect([chart.series[1]!.labels, chart.snapshot.dataTable]).toEqual([undefined, undefined]);
		reopen(document);
	});

	it('takes literal data and reads changed cells again', () => {
		const document = data();
		const chart = insert(document, {
			type: 'column',
			series: [S('B'), { name: 'Own', values: [5, null, 7], categories: ['x', 'y', 'z'] }],
		});
		expect(chart.series[1]!.values).toEqual({ cache: [5, null, 7] });
		document.sheets[0]!.setCell(1, 1, 99);
		expect(chart.series[0]!.values!.cache![0]).toBe(10);
		document.refreshCharts();
		expect(chart.series[0]!.values!.cache).toEqual([99, 14, 7, 18]);
		expect(chart.series[1]!.values).toEqual({ cache: [5, null, 7] });
		reopen(document);
	});

	it('adds and removes series beside trend lines, error bars and a second axis', () => {
		const document = data();
		const chart = insert(document, {
			type: 'column',
			series: [S('B', { trendlines: [{}] }), S('C', { errorBars: { y: {} } }), S('D', { type: 'line', secondary: true, trendlines: [{}] })],
		});
		chart.addSeries(S('E'));
		const shown = () => chart.series.map(({ name, group, trendlines, errorBars }) => [name!.text, chart.groups[group]!.secondary, trendlines?.length ?? 0, errorBars !== undefined]);
		expect(shown()).toEqual([['North', false, 1, false], ['South', false, 0, true], ['West', true, 1, false], ['Size', false, 0, false]]);
		chart.removeSeries(0);
		chart.removeSeries(2);
		chart.removeSeries(0);
		// The last series moves to the primary axes, which stay.
		expect(shown()).toEqual([['West', false, 1, false]]);
		expect(chart.groups).toMatchObject([{ type: 'line', secondary: false }]);
		expect(chart.axes.value).toBeDefined();
		expect(chart.axes.secondaryValue).toBeUndefined();
		reopen(document);
	});

	it('survives a protected save, and copying its sheet', () => {
		const document = data();
		insert(document, {
			type: 'line',
			series: [S('B', { labels: {}, trendlines: [{}], errorBars: { y: {} } }), S('C', { secondary: true })],
		});
		document.sheets[1]!.copy('Again');
		const password = 'Test-Pass-1';
		const again = parseXls(document.serialize({ password }), { password });
		expect(again.workbook.sheets[2]!.charts[0]!.series).toEqual(document.workbook.sheets[1]!.charts[0]!.series);
	});

	it('refuses what Excel does not offer and changes nothing', () => {
		const document = data();
		const pie = insert(document, { type: 'pie', series: [S('B')] });
		const chart = insert(document, { type: 'column', series: [S('B'), S('C')] });
		const surface = insert(document, { type: 'surface', series: [S('B'), S('C')] });
		const before = document.serialize();
		const cases: [() => void, string][] = [
			[() => pie.addTrendline(0, {}), 'trend-line-not-supported'],
			[() => pie.setErrorBars(0, 'y', {}), 'error-bars-not-supported'],
			[() => pie.setDataTable({}), 'data-table-not-supported'],
			[() => chart.setErrorBars(0, 'x', {}), 'error-bars-not-supported'],
			[() => chart.setErrorBars(0, 'y', { type: 'custom' }), 'custom-error-bars-need-values'],
			[() => chart.addTrendline(0, { type: 'polynomial', order: 9 }), 'invalid-chart-value'],
			[() => chart.setTrendline(0, 0, {}), 'trend-line-not-found'],
			[() => chart.setSeries(0, { labels: { percentage: true } }), 'not-a-pie-chart'],
			[() => chart.setSeries(0, { labels: { position: 'left' } }), 'label-position-not-supported'],
			[() => chart.setSeries(0, { type: 'bubble' }), 'chart-types-cannot-be-combined'],
			[() => chart.setGroup(0, { upDownBars: true }), 'up-down-bars-not-supported'],
			[() => surface.setGroup(0, { view3d: null }), '3-d-not-supported'],
			[() => insert(document, { type: 'stock', series: [S('B')] }), 'stock-chart-needs-3-or-4-series'],
		];
		for (const [run, reason] of cases) expect(run, reason).toThrow(reason);
		expect(document.serialize()).toEqual(before);
	});

	it('combines bars with other types on the other axes', { timeout: 30_000 }, () => {
		const document = data();
		const others = ['line', 'column', 'area', 'scatter', 'pie', 'radar'] as const;
		for (const type of others) insert(document, { type: 'bar', series: [S('B'), S('C', { type, secondary: true })] });
		insert(document, { type: 'column', series: [S('B'), S('C', { type: 'bar', secondary: true })] });
		const bubble = { categories: 'Data!$B$2:$B$5', bubbleSizes: 'Data!$E$2:$E$5' };
		insert(document, { type: 'bubble', series: [S('C', bubble), S('D', { ...bubble, secondary: true })] });
		const later = insert(document, { type: 'bar', series: [S('B'), S('C')] });
		// A type that cannot share the axes of the bars moves to the free ones.
		later.setSeries(1, { type: 'line' });
		const groups = reopen(document).sheets[1]!.charts.map(({ snapshot }) =>
			snapshot.groups.map(({ type, secondary }) => `${type}${secondary ? '*' : ''}`).join(),
		);
		expect(groups).toEqual([
			...others.map((type) => `bar,${type}*`),
			'column,bar*',
			'bubble,bubble*',
			'bar,line*',
		]);
		const before = document.serialize();
		expect(() => later.setSeries(1, { type: 'line', secondary: false })).toThrow('chart-types-cannot-be-combined');
		expect(document.serialize()).toEqual(before);
	});

	it('puts the second value axis on the far side of the category axis', () => {
		const document = data();
		insert(document, { type: 'column', series: [S('B'), S('C', { type: 'line', secondary: true })] });
		const stream = document.getStream('Workbook')!;
		const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
		const flags: number[] = [];
		for (let at = 0; at + 4 <= stream.length; at += 4 + view.getUint16(at + 2, true)) {
			if (view.getUint16(at, true) === 0x1020) flags.push(view.getUint16(at + 10, true));
		}
		// Bit 1 of CatSerRange is fMaxCross.
		expect(flags.map((value) => (value & 2) !== 0)).toEqual([false, true]);
	});

	it('survives damaged records', { timeout: 30_000 }, () => {
		const document = data();
		insert(document, {
			type: 'line',
			series: [S('B', { labels: { separator: '/' }, trendlines: [{ name: 'T' }], errorBars: { y: {} } }), S('C')],
			options: { dropLines: true, upDownBars: true },
			dataTable: {},
		});
		insert(document, { type: 'barOfPie', series: [S('B')], options: { split: { by: 'custom', points: [1] } } });
		const source = document.getStream('Workbook')!;
		let state = 11;
		const random = (limit: number): number => {
			state = (Math.imul(state, 1103515245) + 12345) >>> 0;
			return Math.floor((state / 2 ** 32) * limit);
		};
		const start = Math.floor(source.length / 4);
		for (let round = 0; round < 80; round++) {
			const bytes = new Uint8Array(source);
			for (let i = 0; i < 12; i++) bytes[start + random(bytes.length - start)] = random(256);
			try {
				readXlsWorkbook(bytes);
			} catch (error) {
				expect((error as Error).name).toBe('XlsReadError');
			}
		}
	});

	it('edits the charts of an Excel file', () => {
		const url = new URL('./fixtures/xls/workbook-objects.xls', import.meta.url);
		const document = parseXls(new Uint8Array(readFileSync(url)));
		const { charts } = document.sheets.find((item) => item.name === 'Charts')!;
		const chart = charts.find((item) => item.name === 'Mixed')!;
		expect(chart.groups).toHaveLength(2);
		chart.setSeries(1, { secondary: false, labels: { value: true } });
		chart.addTrendline(0, { type: 'power' });
		expect(chart.groups.map((group) => group.secondary)).toEqual([false, false]);
		for (const item of charts) item.setType('radar');
		expect(charts.map((item) => item.type)).toEqual(charts.map(() => 'radar'));
		reopen(document);
	});
});
