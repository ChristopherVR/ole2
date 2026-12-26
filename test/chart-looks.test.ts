import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsChart } from '../src/index.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { paintChart } from '../src/chart-picture/index.js';
import { chartSource } from '../src/chart-picture/source.js';
import { read } from './helpers/emf.js';

type Place = [number, number, number, number];
interface Measured {
	plot: Place;
	legend: Place;
	title?: Place;
	labels?: Place[];
}
const file = (name: string): URL => new URL(`./fixtures/xls/${name}`, import.meta.url);
/** Where Excel 16 put the parts of the charts; it counts from a corner about 7.7 points inside the page. */
const measured = JSON.parse(readFileSync(file('workbook-chart-looks.json'), 'utf8')) as Record<string, Measured>;
const document = parseXls(new Uint8Array(readFileSync(file('workbook-chart-looks.xls'))));
const chartOf = (name: string): XlsChart => document.sheets.find((sheet) => sheet.name === name)!.charts[0]!.snapshot;
function paint(name: string) {
	const chart = chartOf(name);
	const { width, height } = chart.size!;
	const canvas = new EmfCanvas(width, height);
	const boxes = paintChart(canvas, { ...chartSource(document, chart), sheet: true }, width, height);
	const items = read(canvas.toBytes());
	/** Distance of the nearest text from the corner of its box in Excel, without the distance all texts have. */
	const away = (text: string, [x, y]: Place, [dx, dy]: [number, number]): number =>
		Math.min(...items.filter((item) => item.text === text).map(({ at }) => Math.hypot(at![0] - x - dx, at![1] - y - dy)));
	return { chart, boxes, items, away };
}

describe('pictures of charts Excel formatted', () => {
	it.each(['Gradient', 'Pattern', 'Moved', 'Pie', 'Solid', 'Axes'])('puts the parts of "%s" where Excel does', (name) => {
		const { boxes, away } = paint(name);
		const { plot, legend, title, labels = [] } = measured[name]!;
		const { x, y, w, h } = boxes.inner;
		[x - 7.7, y - 7.7, w, h].forEach((value, i) => expect(Math.abs(value - plot[i]!), `plot area ${i}`).toBeLessThan(1.7));
		// The first entry follows its sample.
		expect(away(name === 'Pie' ? 'Cat 1' : 'One', legend, [20.4, 20.4])).toBeLessThan(name === 'Solid' ? 2 : 0.6);
		if (title) expect(away({ Gradient: 'A chart title', Moved: 'Moved', Pie: 'One' }[name]!, title, [11, 26.8])).toBeLessThan(1.1);
		// Excel tells the place of the labels it chose itself for a pie before it settled them.
		labels.forEach((label, i) => {
			if (name !== 'Pie' || i === 1) expect(away(String([12, 25, 40, 18][i]), label, [11, 18.7]), `label ${i}`).toBeLessThan(0.6);
		});
	});

	it('reads gradients, patterns and pictures', () => {
		expect(chartOf('Gradient').series[0]!.fill).toEqual({ type: 'gradient', rgb: 'FF0000', gradient: { angle: 90, stops: [{ position: 0, rgb: 'FF0000' }, { position: 1, rgb: 'FFFF00' }] } });
		const [pattern, picture] = chartOf('Pattern').series;
		expect(pattern!.fill).toEqual({ type: 'pattern', rgb: 'FF0000', backRgb: 'FFFFFF', pattern: [17, 34, 68, 136, 17, 34, 68, 136] });
		expect([...picture!.fill!.picture!.data.slice(1, 4)]).toEqual([...'PNG'].map((char) => char.charCodeAt(0)));
		expect(chartOf('Pattern').plotArea.fill!.picture!.tile).toBe(true);
	});

	it('draws them as they are', () => {
		// Gradient: strips from red to yellow. Pattern and pictures: bitmaps.
		const colors = paint('Gradient').items.filter(({ type }) => type === 39).map(({ rgb }) => rgb!);
		expect(new Set(colors.filter((rgb) => /^FF..00$/.test(rgb))).size).toBeGreaterThan(20);
		const bitmaps = paint('Pattern').items.filter(({ type }) => type === 81);
		expect(bitmaps.length).toBeGreaterThanOrEqual(8);
	});

	it('tells a deleted axis from one without a line', () => {
		const { chart, items } = paint('Axes');
		expect(chart.axes.value).toMatchObject({ hidden: true, line: false });
		expect(chart.axes.category).toMatchObject({ line: false, labels: 'nextToAxis' });
		expect(chart.axes.category).not.toHaveProperty('hidden');
		expect(items.flatMap(({ text }) => text ?? [])).toEqual(['Cat 1', 'Cat 2', 'Cat 3', 'Cat 4', 'One', 'Two']);
	});

	it('draws a 3-D view in perspective', () => {
		const { chart, boxes, items } = paint('Solid');
		expect(chart.groups[0]!.view3d).toMatchObject({ rotation: 40, elevation: 25, perspective: 90 });
		// The first polygon is the chart area.
		const points = items.filter(({ type }) => type === 3).slice(1).flatMap((item) => item.points ?? []);
		const { x, y, w, h } = boxes.inner;
		// The scene fills the plot area and stays inside.
		const reach = [Math.min(...points.map((p) => p[0])) - x, Math.min(...points.map((p) => p[1])) - y];
		for (const [px, py] of points.filter((p) => p[0] < x + w + 3)) {
			expect(px).toBeGreaterThan(x - 2);
			expect(py).toBeGreaterThan(y - 2);
			expect(py).toBeLessThan(y + h + 2);
		}
		expect(Math.min(...reach)).toBeLessThan(w * 0.1);
	});
});
