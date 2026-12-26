import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createPpt, parsePpt, parseXls } from '../src/index.js';
import { PptDocument, type PptChart, type PptChartOptions } from '../src/ppt-document.js';
import { niceScale } from '../src/chart-picture/axis-scale.js';
import { parseReference } from '../src/chart-picture/references.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { metafileSize } from '../src/ppt/edit/pictures.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { describeSlide, expectRefusal, fixture, reopen } from './ppt-editing-helpers.js';

const charts = () => new PptDocument(fixture('ppt/charts.ppt'), { ooxmlMirror: 'discard' });
const blank = () => {
	const document = createPpt();
	if (!document.slides.length) document.addSlide();
	return document;
};
const png = new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-a.png', import.meta.url)));
const bounds = { x: 400, y: 400, width: 4600, height: 3000 };
const data = { categories: ['Aa', 'Bb', 'Cc'], series: [{ name: 'One', values: [1, 2, 3] }, { name: 'Zwei é', values: [3, null, 1] }] };
const table = (chart: PptChart) => chart.series.map((series) => [series.name?.text, series.categories?.cache, series.values.cache]);
const picture = (document: PptDocument, chart: PptChart) => document.pictures.find((item) => item.index === chart.shape.pictureIndex)!;
const image = (document: PptDocument, chart: PptChart) => picture(document, chart).image!.data;
/** Text a metafile draws, in order. */
function drawn(emf: Uint8Array): string[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	const out: string[] = [];
	for (let at = 0; at + 8 <= emf.length; at += view.getUint32(at + 4, true)) {
		if (view.getUint32(at, true) !== 84) continue;
		const [count, offset] = [view.getUint32(at + 44, true), view.getUint32(at + 48, true)];
		out.push(Array.from({ length: count }, (_, i) => String.fromCharCode(view.getUint16(at + offset + i * 2, true))).join(''));
	}
	return out;
}

describe('PPT charts', () => {
	it('reads Excel and Microsoft Graph charts with one model', () => {
		const document = charts();
		const [rows, columns, excel] = document.slides.map((slide) => slide.charts[0]!);
		expect([rows!.program, columns!.program, excel!.program]).toEqual(['graph', 'graph', 'excel']);
		expect([rows!.type, rows!.title, rows!.snapshot.legend?.position]).toEqual(['column', 'Regions', 'right']);
		const quarters = ['1st Qtr', '2nd Qtr', '3rd Qtr', '4th Qtr'];
		expect(table(rows!)).toEqual([
			['East', quarters, [12.5, 27.4, 90, 20.4]],
			['West', quarters, [30.6, 38.6, 34.6, 31.6]],
			['North', quarters, [45.9, 46.9, 45, 43.9]],
		]);
		expect(rows!.series[1]!.values.formula).toBe('Datasheet!$B$3:$E$3');
		expect(table(columns!)[1]).toEqual(['2nd Qtr', ['East', 'West', 'North'], [27.4, 38.6, 46.9]]);
		expect(table(excel!)[0]).toEqual(['Food', ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun'], [12, 17, 22, 14, 12, 19]]);
		expect(rows!.shape.chart).toBe(rows);
		expect(document.slides[0]!.objects[0]!.shape.chart).toBe(rows);
	});

	it.each([0, 1, 2])('replaces the data of chart %i and draws its picture again', (index) => {
		const document = charts();
		const others = document.slides.filter((_, i) => i !== index).map(describeSlide);
		const chart = document.slides[index]!.charts[0]!;
		const before = picture(document, chart).index;
		chart.setData(data);
		chart.edit((node) => {
			node.setTitle('Größe');
			node.setAxis('value', { title: 'Units', max: 10 });
			node.setSeries(0, { fill: { rgb: '00AA00' } });
		});
		const after = reopen(document);
		const saved = after.slides[index]!.charts[0]!;
		expect(table(saved)).toEqual(data.series.map(({ name, values }) => [name, data.categories, values]));
		expect([saved.title, saved.snapshot.axes.value]).toMatchObject(['Größe', { max: 10, title: { text: 'Units' } }]);
		expect(saved.series[0]!.fill).toEqual({ type: 'solid', rgb: '00AA00' });
		const text = drawn(image(after, saved));
		expect(text).toEqual(expect.arrayContaining(['Größe', 'Units', 'Aa', 'Cc', 'One', 'Zwei é', '10']));
		expect(saved.shape.pictureIndex).not.toBe(before);
		expect(after.slides.filter((_, i) => i !== index).map(describeSlide)).toEqual(others);
	}, 30000);

	it('keeps the size and the direction of the data that a Graph chart had', () => {
		const document = charts();
		const size = (chart: PptChart) => {
			const session = new EditSession(new PptPackage(document.serialize()), true);
			const { width, height } = metafileSize(session.document, session.pictures, chart.shape.pictureIndex!)!;
			return [width, height];
		};
		for (const slide of document.slides.slice(0, 2)) {
			const chart = slide.charts[0]!;
			const old = size(chart);
			const rows = chart.series[0]!.values.formula!.startsWith('Datasheet!$B$2:$E');
			chart.edit((_node, workbook) => workbook.sheets.find((sheet) => sheet.name === 'Datasheet')!.setCell(1, 1, 99));
			for (const [i, value] of size(chart).entries()) expect(Math.abs(value - old[i]!)).toBeLessThan(old[i]! * 0.01);
			expect(chart.series[0]!.values.cache[0]).toBe(99);
			chart.setData(data);
			expect(chart.series[1]!.values.formula).toBe(rows ? 'Datasheet!$B$3:$D$3' : 'Datasheet!$C$2:$C$4');
		}
	}, 30000);

	it('adds each kind of chart with its workbook and a drawn picture', () => {
		const document = blank();
		const types = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'scatter'] as const;
		for (const type of types) {
			const options: PptChartOptions = { ...data, type, title: `A ${type}`, bounds, name: type, legend: 'bottom', formats: type === 'column' ? [{ fill: { rgb: '123456' } }] : [] };
			const { categories: _, ...plain } = options;
			document.slides[0]!.addChart(type === 'scatter' ? { ...plain, categories: [1, 2.5, 4] } : options);
		}
		const after = reopen(document);
		const found = after.slides[0]!.charts;
		expect(found.map((chart) => [chart.type, chart.title, chart.shape.name])).toEqual(types.map((type) => [type, `A ${type}`, type]));
		for (const chart of found) {
			expect(chart.shape.bounds).toEqual(bounds);
			expect(chart.series[1]!.values.cache).toEqual([3, null, 1]);
			expect(drawn(image(after, chart))).toEqual(expect.arrayContaining([`A ${chart.type}`]));
			const workbook = parseXls(chart.shape.object!.file!.data);
			expect(workbook.sheets[workbook.workbook.activeSheet]!.charts).toHaveLength(1);
		}
		expect(found[0]!.series[0]!.fill).toEqual({ type: 'solid', rgb: '123456' });
		expect(drawn(image(after, found[4]!))).toEqual(['A pie', 'Aa', 'Bb', 'Cc']);
	}, 30000);

	it('adds and edits the newer chart types with their labels, trend lines and axes', () => {
		const document = blank();
		const slide = document.slides[0]!;
		const four = { categories: ['Mo', 'Tu', 'We'], series: [[5, 6, 7], [9, 8, 9], [2, 3, 4], [6, 5, 8]].map((values, i) => ({ name: `S${i}`, values })) };
		slide.addChart({ type: 'bubble', name: 'bubble', bounds, categories: [1, 2, 4], series: [{ name: 'Size', values: [3, 5, 4], sizes: [10, 40, 20] }] });
		for (const type of ['radar', 'filledRadar', 'stock', 'surface', 'pieOfPie', 'barOfPie'] as const) slide.addChart({ ...four, type, name: type, bounds });
		slide.addChart({ ...four, type: 'column', name: 'solid', bounds, options: { view3d: { rotation: 30 } } });
		slide.addChart({
			...data, type: 'column', name: 'mixed', bounds, dataTable: { legendKeys: true },
			formats: [{ labels: { value: true }, trendlines: [{ type: 'linear' }], errorBars: { y: { type: 'fixed', amount: 1 } } }, { type: 'line', secondary: true }],
		});
		const after = reopen(document);
		const by = (name: string) => after.slides[0]!.charts.find((chart) => chart.shape.name === name)!;
		expect(by('bubble').series[0]).toMatchObject({ values: { cache: [3, 5, 4] }, categories: { cache: [1, 2, 4] }, bubbleSizes: { formula: 'Sheet1!$C$2:$C$4', cache: [10, 40, 20] } });
		expect(['radar', 'filledRadar', 'surface', 'pieOfPie', 'barOfPie'].map((name) => by(name).type)).toEqual(['radar', 'filledRadar', 'surface', 'pieOfPie', 'barOfPie']);
		expect(by('stock').snapshot.groups[0]).toMatchObject({ type: 'line', highLowLines: {}, upDownBars: {} });
		expect(by('solid').snapshot.groups[0]!.view3d).toMatchObject({ rotation: 30 });
		const mixed = by('mixed');
		expect(mixed.snapshot.groups.map((group) => [group.type, group.secondary])).toEqual([['column', false], ['line', true]]);
		expect(mixed.series[0]).toMatchObject({ labels: { value: true }, trendlines: [{ type: 'linear' }], errorBars: { y: { amount: 1 } } });
		expect(drawn(image(after, mixed))).toContain('Linear (One)');
		by('bubble').setData({ categories: [1, 2], series: [{ name: 'Size', values: [6, 7], sizes: [1, 2] }, { name: 'More', values: [8, 9], sizes: [3, 4] }] });
		expect(by('bubble').series.map((series) => series.bubbleSizes!.cache)).toEqual([[1, 2], [3, 4]]);
		by('bubble').edit((_node, workbook) => workbook.sheets.find((sheet) => sheet.name === 'Sheet1')!.setCell(1, 2, 50));
		expect(by('bubble').series[0]!.bubbleSizes!.cache).toEqual([50, 2]);
		const old = by('surface').shape.pictureIndex;
		by('surface').redraw();
		expect(by('surface').shape.pictureIndex).not.toBe(old);
		expectRefusal(after, () => by('bubble').setData({ series: [{ values: [1], sizes: [1, 2] }] }), /more bubble sizes/);
	}, 30000);

	it('stores labels, trend lines and data tables in a Microsoft Graph chart', () => {
		const document = charts();
		const chart = document.slides[0]!.charts[0]!;
		// The chart is a 3-D column chart, and Graph and Excel allow no trend lines or error bars in those.
		expect(chart.snapshot.groups[0]!.view3d).toBeDefined();
		expectRefusal(document, () => chart.edit((node) => node.addTrendline(1, { type: 'linear' })), /trend-line-not-supported/);
		expectRefusal(document, () => chart.edit((node) => node.setErrorBars(2, 'y', { type: 'percent', amount: 10 })), /error-bars-not-supported/);
		chart.edit((node) => {
			node.setGroup(0, { view3d: null });
			node.setSeries(0, { labels: { value: true, seriesName: true, separator: '; ' } });
			node.addTrendline(1, { type: 'linear', showEquation: true });
			node.setErrorBars(2, 'y', { type: 'percent', amount: 10 });
			node.setDataTable({});
		});
		const saved = reopen(document).slides[0]!.charts[0]!;
		expect(saved.series).toHaveLength(3);
		expect(saved.series[0]!.labels).toMatchObject({ value: true, seriesName: true, separator: '; ' });
		expect(saved.series[1]!.trendlines).toMatchObject([{ type: 'linear', showEquation: true }]);
		expect(saved.series[2]!.errorBars!.y).toMatchObject({ type: 'percent', amount: 10 });
		expect(saved.snapshot.dataTable).toBeDefined();
		expectRefusal(document, () => chart.edit((node) => node.setErrorBars(0, 'y', { type: 'custom', plus: [1, 2], minus: [1, 2] })), /custom lengths/);
	}, 30000);

	it('takes categories and X values of a Graph chart from the first row only', () => {
		const document = charts();
		const chart = document.slides[0]!.charts[0]!;
		const row = (number: number) => `Datasheet!$B$${number}:$E$${number}`;
		// Graph draws 1, 2, 3 or the first row for every other row that a series names.
		expectRefusal(document, () => chart.edit((node) => node.setSeries(0, { categories: row(3) })), /Categories of a Graph chart must be in the first row/);
		chart.edit((node, workbook) => {
			const sheet = workbook.sheets.find(({ name }) => name === 'Datasheet')!;
			[1, 2, 4, 7].forEach((value, i) => sheet.setCell(0, i + 1, value));
			node.setGroup(0, { view3d: null });
			node.removeSeries(2);
			node.removeSeries(1);
			node.setType('bubble');
			node.setSeries(0, { categories: row(1), bubbleSizes: row(3) });
		});
		const [saved] = reopen(document).slides[0]!.charts[0]!.series;
		expect(saved).toMatchObject({ categories: { cache: [1, 2, 4, 7] }, values: { cache: [12.5, 27.4, 90, 20.4] }, bubbleSizes: { formula: row(3), cache: [30.6, 38.6, 34.6, 31.6] } });
	}, 30000);

	it('knows the size of texts without a font of their own', () => {
		// Graph reports 18 points for the title of this chart and 15 for its axes.
		const { titleFont, font, axes } = charts().slides[0]!.charts[0]!.snapshot;
		expect([titleFont?.size, axes.value?.labelFont, font?.size]).toEqual([18, undefined, 15]);
	});

	it('recalculates formulas behind the chart and redraws after resizing', () => {
		const document = blank();
		const shape = document.slides[0]!.addChart({ ...data, type: 'column', bounds });
		const chart = shape.chart!;
		chart.edit((_node, workbook) => workbook.sheets.find((sheet) => sheet.name === 'Sheet1')!.setFormula(3, 1, 'B2*40'));
		expect(chart.series[0]!.values.cache).toEqual([1, 2, 40]);
		expect(drawn(image(document, chart))).toContain('40');
		const old = shape.pictureIndex;
		shape.bounds = { ...bounds, width: 2300 };
		chart.redraw();
		expect(shape.pictureIndex).not.toBe(old);
		chart.edit((node) => node.setTitle('Own picture'), { preview: png });
		expect(picture(document, chart).image!.format).toBe('png');
	}, 30000);

	it('survives a protected save, a slide copy and deletion', () => {
		const document = blank();
		document.slides[0]!.addChart({ ...data, type: 'line', bounds });
		document.slides[0]!.duplicate();
		document.slides[1]!.charts[0]!.setData({ categories: ['x'], series: [{ name: 'only', values: [5] }] });
		const after = parsePpt(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(after.slides.map((slide) => table(slide.charts[0]!).length)).toEqual([2, 1]);
		after.slides[0]!.charts[0]!.shape.delete();
		expect(after.slides.map((slide) => slide.charts.length)).toEqual([0, 1]);
	}, 30000);

	it('refuses what a chart cannot hold and leaves the file as it was', () => {
		const document = charts();
		const [rows, , excel] = document.slides.map((slide) => slide.charts[0]!);
		expectRefusal(document, () => rows!.edit((_node, workbook) => void workbook.addSheet('More')), /no other sheets/);
		expectRefusal(document, () => rows!.edit((node) => node.setSeries(0, { values: 'Datasheet!$C$2:$D$2' })), /whole row or column/);
		expectRefusal(document, () => rows!.edit((node) => node.setTitle({ formula: 'Datasheet!$A$2' })), /linked to cells/);
		expectRefusal(document, () => excel!.setData({ series: [] }), /1 to 254 series/);
		expectRefusal(document, () => excel!.setData({ series: [{ values: [Number.NaN] }] }), /finite/);
		expectRefusal(document, () => excel!.setData({ categories: ['a', 'b'], series: [{ values: [1] }] }), /more categories/);
		expectRefusal(document, () => excel!.edit(() => { throw new Error('own'); }), /own/);
	}, 30000);

	it('picks round axis limits and resolves references', () => {
		const room = { room: 200, spacing: 13 };
		expect(niceScale(3, 20, undefined, room)).toEqual({ min: 0, max: 25, step: 5 });
		expect(niceScale(95, 100, undefined, room).min).toBeGreaterThan(80);
		expect(niceScale(-3, 20, undefined, room)).toMatchObject({ min: -5, max: 25 });
		expect(niceScale(0, 0, undefined, room)).toMatchObject({ min: 0 });
		expect(niceScale(Infinity, -Infinity, undefined, room)).toMatchObject({ min: 0 });
		expect(niceScale(1, 5000, { logarithmic: true } as never, room)).toEqual({ min: 1, max: 10000, step: 10 });
		expect(parseReference("('My ''A'''!$B$2:$C$9,Data!$AA$1)")).toEqual([
			{ sheet: "My 'A'", firstRow: 1, lastRow: 8, firstCol: 1, lastCol: 2 },
			{ sheet: 'Data', firstRow: 0, lastRow: 0, firstCol: 26, lastCol: 26 },
		]);
		expect(parseReference('Sales')).toBeUndefined();
	});
});
