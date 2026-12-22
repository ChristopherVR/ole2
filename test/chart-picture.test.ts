import { describe, expect, it } from 'vitest';
import { createXls } from '../src/index.js';
import { drawWorkbookChart } from '../src/chart-picture/index.js';
import { secondPlot } from '../src/chart-picture/round-plots.js';
import { errorRanges, fitTrend, trendName } from '../src/chart-picture/trend.js';
import type { XlsChartInput } from '../src/xls-charts.js';

type Series = Partial<XlsChartInput['series'][number]>;
const line = { forward: 0, backward: 0, showEquation: true, showRSquared: true };
const size = { width: 480, height: 320 };
const table = [
	['', 'One', 'Two', 'Three', 'Four'],
	['Aa', 5, 8, 2, 6],
	['Bb', 7, 9, 3, 4],
	['Cc', 6, 12, 5, 11],
	['Dd', 9, 10, 7, 8],
	['Ee', 11, 14, 9, 10],
] as const;
/** Draw a chart over `count` columns of the table. */
function draw(input: Omit<XlsChartInput, 'series'>, count = 2, formats: readonly Series[] = [], first = 1): Uint8Array {
	const workbook = createXls();
	workbook.sheets[0]!.setCells(table.flatMap((cells, row) => cells.map((value, col) => ({ row, col, value }))));
	const series = Array.from({ length: count }, (_, i) => {
		const column = 'BCDE'[i + first - 1];
		return { name: { formula: `Sheet1!$${column}$1` }, values: `Sheet1!$${column}$2:$${column}$6`, categories: 'Sheet1!$A$2:$A$6', ...formats[i] };
	});
	workbook.addChartSheet('Picture', { ...input, series }, 0);
	return drawWorkbookChart(workbook, size);
}
interface Item {
	type: number;
	text?: string;
	points?: [number, number][];
}
/** Records of a metafile; coordinates are points. Also checks its structure. */
function read(emf: Uint8Array): Item[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	expect([view.getUint32(0, true), view.getUint32(48, true)]).toEqual([1, emf.length]);
	const out: Item[] = [];
	let at = 0;
	for (; at + 8 <= emf.length; at += view.getUint32(at + 4, true)) {
		const type = view.getUint32(at, true);
		const item: Item = { type };
		if (type === 84) {
			const [count, offset] = [view.getUint32(at + 44, true), view.getUint32(at + 48, true)];
			item.text = Array.from({ length: count }, (_, i) => String.fromCharCode(view.getUint16(at + offset + i * 2, true))).join('');
		}
		if (type === 3 || type === 4)
			item.points = Array.from({ length: view.getUint32(at + 24, true) }, (_, i) => [view.getInt32(at + 28 + i * 8, true) / 20, view.getInt32(at + 32 + i * 8, true) / 20]);
		out.push(item);
	}
	expect(at).toBe(emf.length);
	expect(out.length).toBe(view.getUint32(52, true));
	return out;
}
const texts = (emf: Uint8Array) => read(emf).flatMap((item) => item.text ?? []);
const shapes = (emf: Uint8Array, type: 3 | 4) => read(emf).filter((item) => item.type === type).length;
/** Nothing may be drawn far outside the picture. */
function expectInside(emf: Uint8Array): void {
	for (const { points = [] } of read(emf))
		for (const [x, y] of points) {
			expect(x).toBeGreaterThan(-60);
			expect(x).toBeLessThan(size.width + 60);
			expect(y).toBeGreaterThan(-60);
			expect(y).toBeLessThan(size.height + 60);
		}
}

describe('trend lines and error bars', () => {
	it('fits each kind of trend line', () => {
		const xs = [1, 2, 3, 4, 5];
		const fit = (type: Parameters<typeof fitTrend>[0]['type'], of: (x: number) => number, more = {}) => fitTrend({ ...line, type, ...more }, xs, xs.map(of))!;
		expect(fit('linear', (x) => 2 * x + 3)).toMatchObject({ equation: 'y = 2x + 3', from: 1, to: 5 });
		expect(fit('linear', (x) => 2 * x).equation).toBe('y = 2x');
		expect(fit('polynomial', (x) => x * x - 4 * x + 1, { order: 2 }).equation).toBe('y = x\u00b2 - 4x + 1');
		expect(fit('exponential', (x) => 3 * Math.exp(0.5 * x)).at(6)).toBeCloseTo(3 * Math.exp(3), 6);
		expect(fit('logarithmic', (x) => 2 * Math.log(x) + 1).equation).toBe('y = 2ln(x) + 1');
		expect(fit('power', (x) => 2 * x ** 1.5).at(9)).toBeCloseTo(54, 6);
		expect(fit('movingAverage', (x) => x * 10, { period: 2 }).corners).toEqual([[2, 15], [3, 25], [4, 35], [5, 45]]);
		expect(fit('linear', (x) => 2 * x + 3, { intercept: 0 }).at(0)).toBe(0);
		expect(fit('linear', (x) => 2 * x + 3, { forward: 2, backward: 0.5 })).toMatchObject({ from: 0.5, to: 7 });
		expect(fit('linear', (x) => 2 * x + 3).rSquared).toBeCloseTo(1, 9);
	});
	it('stays exact for years and gives up where there is no line', () => {
		const years = [2001, 2002, 2003, 2004, 2005];
		expect(fitTrend({ ...line, type: 'polynomial', order: 2 }, years, years.map((x) => (x - 2003) ** 2))!.at(2006)).toBeCloseTo(9, 4);
		expect(fitTrend({ ...line, type: 'power' }, [1, 2, 3], [1, -2, 3])).toBeUndefined();
		expect(fitTrend({ ...line, type: 'linear' }, [1], [1])).toBeUndefined();
		expect(fitTrend({ ...line, type: 'linear' }, [2, 2, 2], [1, 2, 3])?.at(2) ?? 2).toBeCloseTo(2, 6);
		expect(trendName({ ...line, type: 'movingAverage', period: 3 }, 'One')).toBe('3 per. Mov. Avg. (One)');
	});
	it('measures error bars', () => {
		const none = { plus: [], minus: [] };
		const bars = (type: Parameters<typeof errorRanges>[0]['type'], more = {}) => ({ type, include: 'both' as const, cap: true, ...more });
		expect(errorRanges(bars('fixed', { amount: 2 }), [5, undefined], none)).toEqual([[3, 7], undefined]);
		expect(errorRanges(bars('percent', { amount: 10, include: 'plus' }), [-20], none)).toEqual([[-20, -18]]);
		expect(errorRanges(bars('standardDeviation', { amount: 1 }), [1, 2, 3], none)).toEqual([[1, 3], [1, 3], [1, 3]]);
		expect(errorRanges(bars('custom'), [10, 20], { plus: [1], minus: [2, 3] })).toEqual([[8, 11], [17, 21]]);
	});
	it('chooses the points of a second plot', () => {
		const group = (split?: object) => ({ split }) as never;
		const numbers = [50, 30, 10, 6, 4];
		expect([...secondPlot(group(), numbers)]).toEqual([3, 4]);
		expect([...secondPlot(group({ by: 'position', amount: 1 }), numbers)]).toEqual([4]);
		expect([...secondPlot(group({ by: 'percent', amount: 11 }), numbers)]).toEqual([2, 3, 4]);
		expect([...secondPlot(group({ by: 'value', amount: 5 }), numbers)]).toEqual([4]);
		expect([...secondPlot(group({ by: 'custom', points: [0] }), numbers)]).toEqual([0]);
	});
});

describe('chart pictures', () => {
	const types = ['column', 'bar', 'line', 'area', 'pie', 'doughnut', 'radar', 'filledRadar', 'surface', 'pieOfPie', 'barOfPie'] as const;
	it.each(types)('draws a %s chart inside its picture', (type) => {
		const emf = draw({ type, title: 'Title here' }, 3);
		expect(texts(emf)).toContain('Title here');
		expectInside(emf);
		if (type !== 'surface') expect(texts(emf)).toContain('Aa');
	}, 30000);
	it('turns both plots of a pie of pie alike, as Graph does', () => {
		const slices = read(draw({ type: 'pieOfPie' }, 1)).filter((item) => item.type === 3 && item.points!.length > 6);
		const start = ({ points: [middle, from] = [] }: Item) => Math.atan2(from![1] - middle![1], from![0] - middle![0]);
		// Three slices and the rest, and then the two slices of the rest.
		expect(slices).toHaveLength(6);
		expect(slices[4]!.points![0]![0]).toBeGreaterThan(slices[0]!.points![0]![0] + 50);
		expect(start(slices[4]!)).toBeCloseTo(start(slices[0]!), 1);
	});
	it.each([{}, { options: { view3d: {} } }])('ends the axis of shares at 100%% (%j)', (options) => {
		const shown = texts(draw({ type: 'column', grouping: 'percent', ...options }, 3));
		expect(shown).toContain('100%');
		expect(shown.filter((text) => /^1[1-9]\d%$/u.test(text))).toEqual([]);
	}, 30000);
	it.each(['column', 'bar', 'line', 'area', 'pie'] as const)('draws a 3-D %s chart', (type) => {
		const flat = draw({ type }, 2);
		const solid = draw({ type, options: { view3d: { rotation: 20, elevation: 15 } } }, 2);
		expectInside(solid);
		expect(shapes(solid, 3)).toBeGreaterThan(shapes(flat, 3));
	}, 30000);
	it('draws round and pointed 3-D columns from any side', () => {
		for (const shape of ['cylinder', 'cone', 'pyramidToMax'] as const)
			for (const rotation of [0, 100, 200, 300]) expectInside(draw({ type: 'column', options: { view3d: { rotation, elevation: 30, clustered: false } } }, 3, [{ shape }, { shape }, { shape }]));
	}, 30000);
	it('draws points and bubbles with numbers on both axes', () => {
		const categories = 'Sheet1!$B$2:$B$6';
		const scatter = draw({ type: 'scatter' }, 1, [{ categories, errorBars: { x: { type: 'fixed', amount: 1 }, y: { type: 'percent', amount: 10 } }, trendlines: [{ type: 'linear', showEquation: true, showRSquared: true }] }], 2);
		expect(texts(scatter)).toEqual(expect.arrayContaining([expect.stringMatching(/^y = /), expect.stringMatching(/^R\u00b2 = 0\./), 'Linear (Two)']));
		// Four strokes for the caps and two for the bars of each point.
		expect(shapes(scatter, 4)).toBeGreaterThan(30);
		const bubble = draw({ type: 'bubble' }, 1, [{ categories, bubbleSizes: 'Sheet1!$D$2:$D$6', labels: { bubbleSize: true, value: false } }], 2);
		expect(read(bubble).filter((item) => item.points?.length === 24)).toHaveLength(5);
		expect(texts(bubble)).toEqual(expect.arrayContaining(['2', '3', '5', '7', '9']));
		expectInside(bubble);
	}, 30000);
	it('shows data labels with their parts, format and own text', () => {
		const emf = draw({ type: 'column', legend: null }, 1, [{ labels: { value: true, category: true, separator: ': ', numFmt: '0.0' } }]);
		expect(texts(emf)).toEqual(expect.arrayContaining(['Aa: 5.0', 'Ee: 11.0']));
		const pie = draw({ type: 'pie', legend: null }, 1, [{ labels: { category: true, percentage: true } }]);
		// Values 5, 7, 6, 9 and 11 of 38, name and share on two lines.
		expect(texts(pie)).toEqual(['Aa', '13%', 'Bb', '18%', 'Cc', '16%', 'Dd', '24%', 'Ee', '29%']);
	}, 30000);
	it('draws a stock chart, drop lines and series lines', () => {
		const plain = draw({ type: 'line' }, 4, [], 1);
		const stock = draw({ type: 'stock' }, 4, [], 1);
		// Bars between the first and last series.
		expect(shapes(stock, 3)).toBeGreaterThanOrEqual(5);
		const drops = draw({ type: 'line', options: { dropLines: true } }, 4, [], 1);
		expect(shapes(drops, 4)).toBe(shapes(plain, 4) + 5);
		const stacked = (seriesLines: boolean) => shapes(draw({ type: 'column', grouping: 'stacked', options: { seriesLines } }, 2), 4);
		expect(stacked(true)).toBe(stacked(false) + 8);
	}, 30000);
	it('puts the values into a data table', () => {
		const emf = draw({ type: 'column', legend: null, dataTable: { legendKeys: true } }, 2);
		const found = texts(emf);
		for (const row of table.slice(1)) expect(found).toEqual(expect.arrayContaining([row[0], String(row[1]), String(row[2])]));
		expect(found.filter((text) => text === 'Aa')).toHaveLength(1);
		expectInside(emf);
	}, 30000);
	it('combines types and gives the secondary axis a scale of its own', () => {
		const emf = draw({ type: 'column', axes: { secondaryValue: { title: 'Share', max: 400, numFmt: '0"%"' } } }, 2, [{}, { type: 'line', secondary: true }]);
		expect(texts(emf)).toEqual(expect.arrayContaining(['400%', 'Share', 'One', 'Two']));
		expectInside(emf);
	}, 30000);
	it('names the colours of a surface by their range', () => {
		expect(texts(draw({ type: 'surface', axes: { value: { min: 0, max: 15, majorUnit: 5 } } }, 4))).toEqual(expect.arrayContaining(['0-5', '5-10', '10-15']));
	}, 30000);
	it('states the natural size of a picture that is shown scaled', () => {
		const workbook = createXls();
		workbook.sheets[0]!.setCells([{ row: 0, col: 0, value: 1 }]);
		workbook.addChartSheet('Picture', { type: 'column', series: [{ values: 'Sheet1!$A$1' }] }, 0);
		const emf = drawWorkbookChart(workbook, { width: 400, height: 300, natural: { width: 200, height: 150 } });
		const view = new DataView(emf.buffer, emf.byteOffset);
		expect(Math.abs(view.getInt32(32, true) - (200 / 72) * 2540)).toBeLessThan(2);
		expect(() => drawWorkbookChart(createXls(), size)).toThrow(/no chart/);
	});
});
