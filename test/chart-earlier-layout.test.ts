import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, type XlsChartInput } from '../src/index.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { paintChart } from '../src/chart-picture/index.js';
import { chartSource } from '../src/chart-picture/source.js';

interface Case {
	type: string;
	/** Rotation and elevation of a 3-D chart. */
	view?: [number, number];
	legend: 'left' | 'right' | 'top' | 'bottom' | 'corner' | null;
	title?: string;
	titles?: true;
	grouping?: 'standard' | 'stacked' | 'percent';
	names: string[];
	cats: string[];
	data: number[][];
	/** Of the chart as it is on the screen of the Excel that measured it. */
	size: [number, number];
	/** Of the plot area without its labels. */
	plot: [number, number, number, number];
}
/** Charts with random names, sizes and settings, and where Excel 16 put their plot areas on a screen of 192 dpi. */
const cases = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-chart-earlier.json', import.meta.url), 'utf8')) as Case[];

/** The same on a screen of 96 dpi: one chart per rule for long names, and random charts made after these rules were found. */
const long = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-chart-earlier-long.json', import.meta.url), 'utf8')) as { rules: (Case & { rule: string })[]; fresh: Case[] };

/** Charts made after the rules for names counted in pixels were found, on a screen of 96 dpi. */
const counted = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-chart-earlier-names.json', import.meta.url), 'utf8')) as Case[];

/** Paint the chart of a case, and tell where its plot area is. */
function paint({ type, view, legend, title, titles, grouping, names, cats, data, size: [width, height] }: Case, canvas = new EmfCanvas(width, height), dpi = 96): { x: number; y: number; w: number; h: number } {
	const document = createXls({ sheets: ['Data'] });
	document.screenDpi = dpi;
	const sheet = document.sheets[0]!;
	sheet.setCells([['', ...names], ...cats.map((cat, i) => [cat, ...data[i]!])].flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
	const series = names.map((_, i) => {
		const col = String.fromCharCode(66 + i);
		return { name: { formula: `Data!$${col}$1` }, values: `Data!$${col}$2:$${col}$${cats.length + 1}`, categories: `Data!$A$2:$A$${cats.length + 1}` };
	});
	const input = { type, legend, series, ...(title && { title }), ...(grouping && { grouping }), ...(view && { options: { view3d: { rotation: view[0], elevation: view[1] } } }) } as XlsChartInput;
	const chart = sheet.insertChart(input, { row: 30, col: 0, width, height });
	if (titles) {
		chart.setAxis('value', { title: 'Value title' });
		chart.setAxis('category', { title: 'Category title' });
	}
	return paintChart(canvas, chartSource(document, chart.snapshot), width, height).inner;
}
/** Largest distance of a side of the plot area from its place in Excel. */
function away(item: Case, dpi = 96): number {
	const { plot } = item;
	const inner = paint(item, undefined, dpi);
	const [x, y, w, h] = [plot[0] + 4, plot[1] + 4, plot[2], plot[3]];
	return Math.max(Math.abs(inner.x - x), Math.abs(inner.y - y), Math.abs(inner.x + inner.w - x - w), Math.abs(inner.y + inner.h - y - h));
}
/** The same for the charts measured at 192 dpi. */
const awayAt192 = (item: Case): number => away(item, 192);
const share = (values: readonly number[], limit: number): number => values.filter((value) => value < limit).length / values.length;

describe('charts that no newer Excel has saved', () => {
	it('puts flat plot areas where Excel does, whatever stands around them', () => {
		const found = cases.filter(({ type, view }) => !view && type !== 'radar').map(awayAt192);
		expect(found.length).toBeGreaterThan(35);
		expect(share(found, 1.5)).toBeGreaterThan(0.5);
		expect(share(found, 4)).toBeGreaterThan(0.85);
	});
	it.each([
		['flat charts with axes', ({ type, view }: Case) => !view && ['bar', 'column', 'line', 'area', 'scatter'].includes(type), 60, 0.6, 0.75],
		['pies and doughnuts', ({ type, view }: Case) => !view && ['pie', 'doughnut'].includes(type), 24, 0.9, 0.95],
		['radar charts', ({ type }: Case) => type === 'radar', 12, 0.55, 0.7],
		['3-D bars and columns', ({ type, view }: Case) => !!view && type !== 'pie', 24, 0.25, 0.4],
	] as const)('counts the room for names of %s in pixels', (_, wanted, count, near, close) => {
		const found = counted.filter(wanted).map((item) => away(item));
		expect(found).toHaveLength(count);
		expect(share(found, 3)).toBeGreaterThan(near);
		expect(share(found, 8)).toBeGreaterThan(close);
	});
	it.each(long.rules.map((item) => [item.rule, item] as const))('%s', (_, item) => {
		expect(away(item)).toBeLessThan(5);
	});
	it.each([[70, 'right'], [110, 'right'], [200, 'right'], [290, 'left'], [20, 'left']] as const)('draws the values of columns turned by %d degrees on the %s', (rotation, side) => {
		const places = new Map<string, number>();
		class Recorder extends EmfCanvas {
			override text(...args: Parameters<EmfCanvas['text']>): void {
				places.set(args[0], args[1]);
				super.text(...args);
			}
		}
		const item = { ...long.rules.at(-1)!, view: [rotation, 30] as [number, number] };
		const { x, w } = paint(item, new Recorder(...item.size));
		expect(places.get('20')! > x + w / 2 ? 'right' : 'left').toBe(side);
	});
	it.each([
		['charts with axes', (item: Case) => !item.view && !['radar', 'pie', 'doughnut'].includes(item.type), [[10, 0.75], [20, 0.88]]],
		['radar charts', (item: Case) => item.type === 'radar', [[5, 0.45], [30, 0.75]]],
		['3-D charts with axes', (item: Case) => item.view !== undefined && item.type !== 'pie', [[30, 0.7], [40, 0.8]]],
	] as const)('keeps most %s with long names near their place', (_, isKind, limits) => {
		const found = long.fresh.filter(isKind).map((item) => away(item));
		for (const [limit, least] of limits) expect(share(found, limit)).toBeGreaterThan(least);
	});
	it('puts pies, also in perspective, there', () => {
		const found = cases.filter(({ type }) => type === 'pie' || type === 'doughnut').map(awayAt192);
		expect(share(found, 2.5)).toBeGreaterThan(0.9);
	});
	it('comes near them with 3-D and radar charts', () => {
		const found = cases.filter(({ type, view }) => (view !== undefined && type !== 'pie') || type === 'radar').map(awayAt192);
		expect(share(found, 15)).toBeGreaterThan(0.75);
	});
	it('counts in pixels at 96 dpi only', () => {
		const [item] = counted;
		const places = [96, 120, 144, 192].map((dpi) => JSON.stringify(paint(item!, undefined, dpi)));
		expect(places[1]).not.toBe(places[0]);
		expect(new Set(places.slice(1)).size).toBe(1);
	});
	it('keeps every plot area inside its chart, however long its names are', () => {
		for (const item of cases) {
			const long = item.cats.map((cat) => `${cat} ${'Incomprehensibilities '.repeat(3)}`);
			for (const dpi of [96, 192]) expect(away({ ...item, cats: long, plot: [0, 0, item.size[0] - 4, item.size[1] - 4] }, dpi)).toBeLessThan(Math.max(...item.size));
		}
	});
});
