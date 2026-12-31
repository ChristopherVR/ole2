import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls, type XlsChart } from '../src/index.js';
import { EmfCanvas } from '../src/chart-picture/emf-canvas.js';
import { flatLook, reliefOf, surfaceOf } from '../src/chart-picture/lighting.js';
import { effectsOf } from '../src/legacy-excel-chart-effects.js';
import { parseXml } from '../src/ppt/ooxml/xml.js';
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
	const partsOf = (rgb: string) => [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) / 255) as unknown as readonly [number, number, number];
	/** Colour of a surface on white paper; tilt and turn of the slope in degrees, the turn anticlockwise from the right. */
	const shown = (look: Parameters<typeof surfaceOf>[0], rgb: string, tilt = 0, turn = 0, opacity = 1): number[] => {
		const [t, a] = [(tilt * Math.PI) / 180, (turn * Math.PI) / 180];
		const [red, green, blue, seen] = surfaceOf(look)(partsOf(rgb), Math.sin(t) * Math.cos(a), Math.sin(t) * Math.sin(a), Math.cos(t), opacity);
		return [red, green, blue].map((part) => (part * seen + 1 - seen) * 255);
	};
	const furthest = (found: readonly number[], rgb: string): number => Math.max(...partsOf(rgb).map((part, i) => Math.abs(part * 255 - found[i]!)));
	it('lights flat surfaces as Excel does', () => {
		// Discs of colour 3CB428 without a bevel, as Excel 16 drew them.
		const cases = [
			['matte', 'threePt', '3EBB2A'], ['metal', 'threePt', '42BF2E'], ['translucentPowder', 'threePt', 'A8FF99'], ['clear', 'threePt', 'ECF8EA'], ['powder', 'balanced', 'C0FAB6'], ['warmMatte', 'soft', '3CAF28'],
			['powder', 'chilly', '9FDB9B'], ['translucentPowder', 'contrasting', '7BCE6D'], ['metal', 'brightRoom', '3CB328'], ['translucentPowder', 'legacyFlat1', 'B5FFA1'], ['flat', 'legacyFlat1', 'B2FF9E'],
		] as const;
		for (const [material, light, rgb] of cases) expect(furthest(shown({ material, light }, '3CB428'), rgb), material).toBeLessThan(6);
		// Materials that show the plain colour, and the ones that take nothing from the opacity of the fill.
		for (const light of ['threePt', 'flat', 'chilly', 'sunset', 'brightRoom']) expect(furthest(shown({ material: 'flat', light }, '3264B4'), '3264B3'), light).toBeLessThan(2);
		expect(flatLook({ material: 'translucentPowder', light: 'soft' }, 0.4).opacity).toBeCloseTo(0.7);
		expect(flatLook({ material: 'clear', light: 'soft' }, 0.4).opacity).toBeCloseTo(0.1);
		expect(flatLook({ material: 'powder', light: 'soft' }, 0.4).opacity).toBeCloseTo(0.7);
		expect(flatLook({ material: 'metal', light: 'soft' }, 0.4).opacity).toBeCloseTo(0.4);
	});
	it('lights slopes as Excel does', () => {
		// Cones that Excel 16 drew: colour, tilt, and at two directions the colour that it shows.
		const cases = [
			['metal', 'twoPt', 'A55D34', 22, 274, 'D38F6B', 138, '9E5832'],
			['softEdge', 'legacyNormal3', 'FEA712', 58, 355, '865D15', 302, '755113'],
			['plastic', 'threePt', '512447', 22, 36, '4E2244', 217, '4C2243'],
			['clear', 'legacyHarsh4', '493533', 45, 114, 'A3A3A3', 218, 'FFFFFF'],
			['warmMatte', 'chilly', '1942B6', 45, 66, '18378B', 14, '1D3985'],
			['dkEdge', 'morning', '126E5C', 22, 166, '147C5F', 191, '188D6B'],
			['softEdge', 'legacyFlat3', '3A8B9C', 45, 286, '2A626D', 134, '337785'],
			['dkEdge', 'sunset', 'F72C86', 45, 62, '7C1428', 237, 'FF3070'],
			['softmetal', 'legacyFlat2', '2C3B38', 22, 353, '202C2A', 63, '24302E'],
			['legacyMetal', 'legacyFlat1', '9A5527', 22, 339, '975425', 271, '975425'],
			['metal', 'brightRoom', '2B8843', 45, 192, '50F97C', 341, '40C964'],
			['plastic', 'soft', '119CBA', 45, 55, '14ABCD', 163, '0E89A3'],
			['powder', 'flood', 'AC970D', 45, 288, '8D8761', 272, 'B7B07F'],
			['matte', 'glow', 'C57D2F', 45, 52, 'FFA13C', 300, 'F49B3A'],
			['powder', 'legacyNormal1', '613658', 45, 2, 'AC9AA8', 242, 'AC9AA8'],
			['clear', 'legacyHarsh1', 'FB059C', 22, 73, 'FED6EE', 120, 'FED6EE'],
			['legacyMetal', 'freezing', 'ED6E67', 22, 199, 'B05963', 22, '4F2C2D'],
			['flat', 'balanced', '4C1ED7', 22, 269, '4E20D7', 47, '4C1ED5'],
			['warmMatte', 'legacyNormal2', '52BB30', 45, 288, '204A12', 50, '2D671A'],
			['softmetal', 'harsh', 'C2C451', 58, 337, '363616', 192, 'FFFF84'],
			['translucentPowder', 'legacyFlat4', 'ACF6FA', 58, 91, 'D3E1E2', 12, 'DFF1F3'],
			['legacyMatte', 'flat', '2CB6D3', 22, 174, '2CB5D1', 62, '2CB5D1'],
			['matte', 'sunrise', 'F610B0', 45, 13, 'FB0E7A', 58, 'C30A62'],
			['flat', 'legacyHarsh2', 'AC4463', 58, 344, 'A3405E', 246, 'A3405E'],
			['translucentPowder', 'contrasting', '6D1637', 58, 356, 'FFF4FE', 145, 'E7CDD7'],
			['legacyMatte', 'legacyHarsh3', '960F65', 58, 296, '160210', 153, '6D0A48'],
		] as const;
		for (const [material, light, rgb, tilt, first, one, second, two] of cases) {
			expect(furthest(shown({ material, light }, rgb, tilt, first), one), `${material} ${light} ${first}`).toBeLessThan(7);
			expect(furthest(shown({ material, light }, rgb, tilt, second), two), `${material} ${light} ${second}`).toBeLessThan(7);
		}
	});
	it('bends bevels as Excel does', () => {
		// Shades of gray at parts of the width, on the left side of a disc of colour 969696 whose bevel is 100 points wide and high.
		const places = [0.05, 0.2, 0.35, 0.65, 0.8, 0.95];
		const shades = {
			relaxedInset: [86, 111, 138, 80, 119, 151], circle: [86, 115, 136, 155, 158, 156], slope: [88, 124, 156, 105, 24, 134], cross: [147, 155, 155, 155, 155, 155],
			angle: [129, 129, 130, 130, 130, 130], softRound: [88, 72, 61, 122, 142, 154], convex: [154, 157, 149, 122, 103, 153], coolSlant: [84, 93, 124, 155, 155, 155],
			divot: [85, 107, 142, 155, 155, 157], riblet: [86, 112, 127, 157, 155, 150], hardEdge: [88, 151, 155, 89, 133, 153], artDeco: [107, 153, 87, 147, 157, 157],
		};
		for (const [type, wanted] of Object.entries(shades)) {
			const relief = reliefOf({ type, width: 100, height: 100 });
			wanted.forEach((shade, i) => {
				const tilt = (Math.atan(relief(places[i]! * 100)) * 180) / Math.PI;
				expect(Math.abs(shown({ material: 'matte', light: 'threePt' }, '969696', tilt, 180)[0]! - shade), `${type} ${places[i]}`).toBeLessThan(7);
			});
			expect(relief(100.1)).toBe(0);
		}
	});
	it('turns the lights as their direction says', () => {
		const turned = (rig: string) => effectsOf(parseXml(`<a:spPr xmlns:a="a"><a:scene3d><a:camera prst="orthographicFront"/>${rig}</a:scene3d><a:sp3d prstMaterial="plastic"><a:bevelT w="76200" h="76200"/></a:sp3d></a:spPr>`).root)!;
		expect(turned('<a:lightRig rig="threePt" dir="t"/>')).toEqual({ bevel: { type: 'circle', width: 6, height: 6 }, material: 'plastic', light: 'threePt' });
		expect(turned('<a:lightRig rig="threePt" dir="tr"/>').lightTurn).toBe(45);
		expect(turned('<a:lightRig rig="threePt" dir="l"/>').lightTurn).toBe(270);
		// An angle of its own counts instead of the side.
		expect(turned('<a:lightRig rig="threePt" dir="l"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig>').lightTurn).toBe(20);
		expect(turned('<a:lightRig rig="threePt" dir="constructor"/>').lightTurn).toBeUndefined();
		const look = { material: 'plastic', light: 'sunrise' };
		const [plain, moved] = [shown(look, '969696', 40, 100), shown({ ...look, lightTurn: 90 }, '969696', 40, 10)];
		moved.forEach((part, i) => expect(part).toBeCloseTo(plain[i]!, 6));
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
