import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsChart } from '../src/index.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { paintChart } from '../src/chart-picture/index.js';
import { chartSource } from '../src/chart-picture/source.js';
import { read, texts } from './helpers/emf.js';

const at = (name: string): URL => new URL(`./fixtures/xls/workbook-chart-lines.${name}`, import.meta.url);
const document = parseXls(new Uint8Array(readFileSync(at('xls'))));
/** What Excel 16 shows: plot areas in points, scales, and colours every 18 points. */
const excel = JSON.parse(readFileSync(at('expected.json'), 'utf8')) as Record<string, { plot: number[]; scale?: number[]; colors: string[] }>;
const chartOf = (name: string): XlsChart => document.sheets[0]!.charts.find((chart) => chart.name === name)!.snapshot;
function paint(name: string): { emf: Uint8Array; inner: number[] } {
	const canvas = new EmfCanvas(288, 216);
	const { inner } = paintChart(canvas, chartSource(document, chartOf(name)), 288, 216);
	return { emf: canvas.toBytes(), inner: [inner.x - 4, inner.y - 4, inner.w, inner.h] };
}
const inside = ([x, y]: [number, number], points: readonly [number, number][]): boolean =>
	points.reduce((odd, [ax, ay], i) => {
		const [bx, by] = points[(i + 1) % points.length]!;
		return ay > y !== by > y && x < ax + ((y - ay) / (by - ay)) * (bx - ax) ? !odd : odd;
	}, false);
/** The polygons of a picture in the order they are painted, with their colours. */
function facesOf(emf: Uint8Array): { points: [number, number][]; rgb: string }[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	const brushes = new Map<number, string>();
	const items = read(emf);
	const faces: { points: [number, number][]; rgb: string }[] = [];
	let brush: string | undefined;
	for (let at = 0, i = 0; at + 8 <= emf.length && i < items.length; at += view.getUint32(at + 4, true), i++) {
		const { type, points, rgb } = items[i]!;
		const handle = view.getUint32(at + 8, true);
		if (type === 39) brushes.set(handle, rgb!);
		if (type === 37 && (brushes.has(handle) || handle === 0x80000005)) brush = brushes.get(handle);
		if (type === 40) brushes.delete(handle);
		if (type === 3 && points && brush) faces.push({ points, rgb: brush });
	}
	return faces;
}
const channels = (rgb: string): number[] => [0, 2, 4].map((i) => parseInt(rgb.slice(i, i + 2), 16));

describe('charts of Excel 2007 and later in the binary format', () => {
	it('reads the exact lines, which older records only hold in palette colours and whole widths', () => {
		const [first, second] = chartOf('line').series;
		expect(first!.line).toMatchObject({ style: 'solid', rgb: '156082', width: 2.25 });
		expect(second!.line).toMatchObject({ style: 'dash', rgb: '137F2A', width: 4.5, dash: 'dash' });
	});
	it('knows titles without a text and those that lie over the plot area', () => {
		expect(chartOf('line').placeholderTitle).toBe(true);
		expect(texts(paint('line').emf)).toContain('Chart Title');
		expect(chartOf('over')).toMatchObject({ title: { text: 'over' }, titleOverlay: true, legend: { overlay: true } });
		expect(chartOf('blocks').placeholderTitle).toBeUndefined();
		expect(chartOf('line').titleOverlay).toBeUndefined();
	});
	it.each(['line', 'over', 'pie', 'ring', 'radar', 'outer', 'blocks', 'bars'])('puts the plot area of %s where Excel does', (name) => {
		paint(name).inner.forEach((value, i) => expect(Math.abs(value - excel[name]!.plot[i]!)).toBeLessThan(1.6));
	});
	it.each(['line', 'over', 'radar', 'outer', 'blocks', 'bars'])('divides the values of %s as Excel does', (name) => {
		const [min, max, step] = excel[name]!.scale as [number, number, number];
		const wanted = Array.from({ length: Math.round((max - min) / step) + 1 }, (_, i) => String(min + i * step));
		expect(texts(paint(name).emf).filter((text) => /^-?\d+$/.test(text))).toEqual(wanted);
	});
	it.each(['blocks', 'bars', 'disc'])('lights the bodies of %s as Excel does', (name) => {
		const faces = facesOf(paint(name).emf);
		let compared = 0;
		let far = 0;
		excel[name]!.colors.forEach((line, row) => line.split(' ').forEach((rgb, col) => {
			const place: [number, number] = [18 + col * 18, 18 + row * 18];
			const face = faces.findLast(({ points }) => inside(place, points));
			if (!face || face.rgb === 'FFFFFF' || rgb === 'D9D9D9') return;
			compared++;
			if (Math.max(...channels(rgb).map((value, i) => Math.abs(value - channels(face.rgb)[i]!))) > 10) far++;
		}));
		expect(compared).toBeGreaterThan(name === 'disc' ? 20 : 8);
		// Some places lie on an edge or on a label.
		expect(far / compared).toBeLessThan(0.25);
	});
});
