import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsChart } from '../src/index.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { surfaceOf } from '../src/chart-picture/lighting.js';
import { paintChart } from '../src/chart-picture/index.js';
import { chartSource } from '../src/chart-picture/source.js';
import { read, sizeOf } from './helpers/emf.js';

const bytes = new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-chart-effects.xls', import.meta.url)));
const document = parseXls(bytes);
const chartOf = (name: string): XlsChart => document.sheets[0]!.charts.find(({ snapshot }) => snapshot.title?.text === name)!.snapshot;
function paint(name: string): Uint8Array {
	const chart = chartOf(name);
	const canvas = new EmfCanvas(280, 210);
	paintChart(canvas, chartSource(document, chart), 280, 210);
	const emf = canvas.toBytes();
	read(emf);
	return emf;
}
interface Blend {
	x: number;
	y: number;
	width: number;
	height: number;
	/** Colour and opacity (0 to 255) at a place in points. */
	at(x: number, y: number): number[];
}
/** The bitmaps with transparency of a picture. */
function blends(emf: Uint8Array): Blend[] {
	const view = new DataView(emf.buffer, emf.byteOffset, emf.byteLength);
	const out: Blend[] = [];
	let window = [1, 1];
	const size = sizeOf(emf);
	for (let at = 0; at + 8 <= emf.length; at += view.getUint32(at + 4, true)) {
		const type = view.getUint32(at, true);
		if (type === 9) window = [view.getInt32(at + 8, true), view.getInt32(at + 12, true)];
		if (type !== 114) continue;
		const [kx, ky] = [size.width / window[0]!, size.height / window[1]!];
		const [x, y, width, height] = [24, 28, 32, 36].map((part, i) => view.getInt32(at + part, true) * (i % 2 ? ky : kx)) as [number, number, number, number];
		const [columns, rows] = [view.getInt32(at + 100, true), view.getInt32(at + 104, true)];
		const bits = at + view.getUint32(at + 92, true);
		expect(view.getUint32(at + 96, true)).toBe(columns * rows * 4);
		out.push({ x, y, width, height, at: (px, py) => {
			const [col, row] = [Math.floor(((px - x) / width) * columns), Math.floor(((py - y) / height) * rows)];
			if (col < 0 || row < 0 || col >= columns || row >= rows) return [0, 0, 0, 0];
			const place = bits + ((rows - 1 - row) * columns + col) * 4;
			return [emf[place + 2]!, emf[place + 1]!, emf[place]!, emf[place + 3]!];
		} });
	}
	return out;
}

describe('effects of charts from Excel 2007 and later', () => {
	it('reads shadows, glow, soft edges, bevels, materials and lights', () => {
		const [shadow, glow, bevel, inner] = ['shadow', 'glow', 'bevel', 'inner'].map((name) => chartOf(name).series) as [XlsChart['series'], XlsChart['series'], XlsChart['series'], XlsChart['series']];
		expect(shadow[0]!.effects!.shadow).toMatchObject({ blur: 6, distance: 5, rgb: '000000' });
		expect(shadow[0]!.effects!.shadow!.direction).toBeCloseTo(53.13, 2);
		expect(shadow[0]!.effects!.shadow!.transparency).toBeCloseTo(0.4, 6);
		// The colour is the second accent of the theme that the workbook holds.
		expect(glow.map(({ effects }) => effects)).toEqual([{ glow: { radius: 8, rgb: 'E97132', transparency: 0.25 } }, { softEdge: 5 }]);
		expect(bevel.map(({ effects }) => effects)).toEqual([
			{ bevel: { type: 'circle', width: 8, height: 6 }, material: 'warmMatte', light: 'threePt' },
			{ bevel: { type: 'relaxedInset', width: 6, height: 6 }, material: 'metal', light: 'sunrise' },
		]);
		expect(inner[0]!.effects!.shadow).toMatchObject({ inner: true, blur: 5 });
		expect(chartOf('marker').series[0]!.markerEffects!.shadow).toMatchObject({ blur: 4 });
	});
	it('reads what one can see through', () => {
		const [first] = chartOf('clear').series;
		expect(first).toMatchObject({ fill: { rgb: 'FF0000', transparency: 0.5 }, line: { rgb: '000000' } });
		expect(first!.line!.transparency).toBeCloseTo(0.4, 6);
		expect(chartOf('fade').series[0]!.fill!.gradient!.stops).toMatchObject([{ rgb: 'FF0000' }, { rgb: 'FFFFFF', transparency: 0.8 }]);
		const title = chartOf('title');
		expect(title.titleFormat).toMatchObject({ fill: { rgb: 'FFFFCC' }, effects: { shadow: { blur: 4 } } });
		expect(title.titleFont!.effects!.transparency).toBeCloseTo(0.4, 6);
		// Lines and markers have the colours of the theme and not the nearest ones of the palette.
		expect(chartOf('line').series.map(({ line }) => line!.rgb)).toEqual(['156082', 'E97132']);
		expect(chartOf('marker').series.map(({ marker }) => marker!.borderRgb)).toEqual(['156082', 'E97132']);
	});
	it('blurs shadows and glow as Excel does', () => {
		// Shades of gray and of blue that Excel 16 drew beside the bar over "two", by the distance from its edge.
		const measured = {
			shadow: [[1.25, 131], [2.24, 156], [3.24, 186], [4.24, 214], [5.23, 235], [6.23, 247], [8.22, 254]],
			glow: [[1.25, 104], [2.24, 116], [3.24, 145], [4.24, 190], [5.23, 228], [6.23, 249], [8.22, 255]],
		} as const;
		for (const [name, shades] of Object.entries(measured)) {
			const emf = paint(name);
			// The tallest bar is the fourth of the outlines filled with the colour of the series.
			const bars = read(emf).filter(({ type, points }) => type === 3 && points!.length === 4).map(({ points }) => points!);
			const tall = bars.filter((points) => Math.abs(points[1]![0] - points[0]![0]) < 30).sort((a, b) => Math.abs(b[2]![1] - b[1]![1]) - Math.abs(a[2]![1] - a[1]![1]))[0]!;
			const edge = Math.max(...tall.map(([x]) => x));
			const behind = blends(emf);
			for (const [distance, shade] of shades) {
				const [, , blue, opacity] = behind.map((item) => item.at(edge + distance, 92)).find((item) => item[3]! > 0) ?? [0, 0, 0, 0];
				expect(Math.abs(255 - opacity! + blue! - shade), `${name} at ${distance}`).toBeLessThan(14);
			}
		}
	});
	it('draws shadows of all series behind every bar, and none in legends', () => {
		const items = read(paint('shadow'));
		const last = items.findLastIndex(({ type }) => type === 114);
		const bars = items.flatMap(({ type, points }, i) => (type === 3 && points!.length === 4 && points![0]![1] > 40 && Math.abs(points![1]![0] - points![0]![0]) < 30 ? [i] : []));
		expect(blends(paint('shadow'))).toHaveLength(3);
		expect(bars.length).toBeGreaterThan(5);
		expect(Math.min(...bars)).toBeGreaterThan(last);
	});
	it('lights flat surfaces as Excel does', () => {
		// Middle of a dome of colour 3CB428, as Excel 16 drew it.
		const cases = [
			['legacyMatte', 'threePt', '3EBA29'], ['plastic', 'threePt', '45C130'], ['metal', 'threePt', '4CC737'], ['softmetal', 'threePt', '4FD339'],
			['legacyMetal', 'threePt', '309320'], ['translucentPowder', 'threePt', 'A9FA9A'], ['softEdge', 'threePt', '3EBB29'],
		] as const;
		for (const [material, light, rgb] of cases) {
			const shade = surfaceOf({ material, light })([0x3c / 255, 0xb4 / 255, 0x28 / 255], 0, 0, 1);
			shade.forEach((part, i) => expect(Math.abs(part * 255 - Number.parseInt(rgb.slice(i * 2, i * 2 + 2), 16)), `${material} ${i}`).toBeLessThan(12));
		}
	});
	it.each(['clear', 'glow', 'bevel', 'inner', 'line', 'title', 'fade', 'box', 'pie', 'marker'])('draws "%s"', (name) => {
		const emf = paint(name);
		expect(emf.length).toBeLessThan(1_000_000);
		if (name !== 'pie') expect(blends(emf).length).toBeGreaterThan(0);
	});
	it('takes damaged effects for none', { timeout: 60_000 }, () => {
		const text = new TextDecoder('latin1').decode(bytes);
		const places = [...text.matchAll(/<a:(?:effectLst|sp3d|outerShdw|bevelT|glow|alpha)/g)].map(({ index }) => index);
		expect(places.length).toBeGreaterThan(20);
		let seed = 7;
		const random = (below: number): number => (seed = (seed * 48271) % 2147483647) % below;
		for (let round = 0; round < 40; round++) {
			const damaged = bytes.slice();
			for (let i = 0; i < 12; i++) damaged[places[random(places.length)]! + random(120)] = 32 + random(90);
			const other = parseXls(damaged);
			for (const { snapshot } of other.sheets[0]!.charts) {
				const canvas = new EmfCanvas(280, 210);
				paintChart(canvas, chartSource(other, snapshot), 280, 210);
				expect(canvas.toBytes().length).toBeLessThan(8_000_000);
			}
		}
	});
});
