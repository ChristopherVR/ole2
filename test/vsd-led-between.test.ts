import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { vsdMazeRoute } from '../src/vsd-route-maze.js';
import { vsdRoute, type VsdBox, type VsdRouteTarget } from '../src/vsd-route.js';

/** Cells of the page in inches, boxes as x, y, width and height, and the path. The first two boxes are joined; one can
 * name a point in shares of its size, or be the place of an end that is not glued. */
type Sample = readonly [cells: string, shapes: string, path: string, kind?: string];
const read = (name: string): Sample[] =>
	JSON.parse(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url), 'utf8')) as Sample[];

const target = (box: VsdBox): VsdRouteTarget => {
	const { left, right, bottom, top } = box;
	const corners = [[left, bottom], [right, bottom], [right, top], [left, top]].map(([x, y]) => ({ x: x!, y: y! }));
	return { box, outline: { corners }, upright: true, group: false, exact: true };
};

const boxOf = ([x, y, width = 0, height = 0]: readonly number[]): VsdBox =>
	({ left: x! - width / 2, right: x! + width / 2, bottom: y! - height / 2, top: y! + height / 2 });

/** What an end is glued to. */
function endOf(numbers: readonly number[]): VsdRouteTarget {
	const box = boxOf(numbers);
	if (numbers.length === 2) return { ...target(box), free: true };
	if (numbers.length < 6) return target(box);
	const [width, height, across, up] = numbers.slice(2) as [number, number, number, number];
	const point = { x: box.left + width * across, y: box.bottom + height * up };
	return { ...target(boxOf([point.x, point.y])), exact: false, at: { box, point } };
}

/** Paths that are Visio's, and those that are not known. */
function compare(samples: readonly Sample[]) {
	const counts = { right: 0, unknown: 0 };
	for (const [cells, shapes, expected] of samples) {
		const cell = Object.fromEntries(cells.split(' ').filter(Boolean).map((item) => item.split('=')).map(([key, value]) => [key, Number(value)]));
		const pair = (key: string, usual: number) => ({ x: cell[`${key}X`] ?? usual, y: cell[`${key}Y`] ?? usual });
		const [a, b, ...others] = shapes.split(' ').map((item) => item.split(',').map(Number));
		const spacing = { avenueSize: pair('AvenueSize', 0.375), blockSize: pair('BlockSize', 0.25), lineToNode: pair('LineToNode', 0.125) };
		const route = vsdRoute(endOf(a!), endOf(b!), cell['RouteStyle'] ?? 0, others.map(boxOf), spacing);
		if (!route?.known) {
			counts.unknown++;
			continue;
		}
		const actual = route.path.flatMap(({ x, y }) => [x, y]);
		const numbers = expected.split(' ').flatMap((point) => point.split(',').map(Number));
		expect(actual, shapes).toHaveLength(numbers.length);
		actual.forEach((value, i) => expect(Math.abs(value - numbers[i]!), shapes).toBeLessThan(1.1e-4));
		counts.right++;
	}
	return counts;
}

describe('VSD connectors between two points', () => {
	const samples = read('led-points.json');
	it.each([
		['alone', { right: 223, unknown: 27 }],
		['ties', { right: 265, unknown: 15 }],
		['others', { right: 117, unknown: 33 }],
		['spacing', { right: 81, unknown: 39 }],
		['close', { right: 22, unknown: 11 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD connectors between a point and a whole shape', () => {
	const samples = read('led-point-shape.json');
	it.each([
		['any', { right: 176, unknown: 74 }],
		['facing', { right: 152, unknown: 98 }],
		['close', { right: 129, unknown: 71 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD connectors with other shapes in the way', () => {
	it('take the widest gap, or are refused', () => {
		expect(compare(read('shapes-between.json'))).toEqual({ right: 410, unknown: 30 });
	});
});

describe('VSD connectors with points, loose ends and shapes over each other', () => {
	const samples = read('led-routes.json');
	it.each([
		['points', { right: 69, unknown: 21 }],
		['point and shape', { right: 38, unknown: 12 }],
		['loose and shape', { right: 33, unknown: 7 }],
		['loose and point', { right: 22, unknown: 8 }],
		['loose', { right: 18, unknown: 12 }],
		['overlap', { right: 25, unknown: 15 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});

	it('stop where two ways mirror each other or numbers make no sense', () => {
		const side = (x: number, y: number, up: boolean) => {
			const box = boxOf([x, y, 1, 1]);
			return { box, point: { x, y: up ? box.top : box.bottom }, side: up ? 'T' as const : 'B' as const };
		};
		expect(vsdMazeRoute(side(10, 10, true), side(10, 7, false), [boxOf([10, 8.5, 0.6, 0.3])])).toBeUndefined();
		const nowhere = { left: NaN, right: NaN, bottom: NaN, top: NaN };
		const wall = { left: -1e300, right: 1e300, bottom: 11.5, top: 12.5 };
		for (const others of [[nowhere], [wall], [wall, nowhere], [{ ...wall, top: Infinity }]]) {
			expect(() => vsdMazeRoute(side(10, 10, true), side(14, 14, false), others)).not.toThrow();
		}
	});

	it('are led fast among many shapes', () => {
		const many = Array.from({ length: 4000 }, (_, i) => boxOf([(i % 80) * 2, Math.floor(i / 80) * 2, 0.8, 0.8]));
		const start = performance.now();
		for (let i = 0; i < 300; i++) vsdRoute(endOf([41, 41 + (i % 7), 0.4, 0.4, 1, 0.5]), endOf([47, 45, 0.4, 0.4, 0, 0.5]), 0, many);
		expect(performance.now() - start).toBeLessThan(5000);
	});
});
