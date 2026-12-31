import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { vsdRoute, type VsdBox, type VsdRouteTarget } from '../src/vsd-route.js';

/** Cells of the page in inches, boxes as x, y, width and height (the two joined shapes first), and the path. */
type Sample = readonly [cells: string, shapes: string, path: string];
const read = (name: string): Sample[] =>
	JSON.parse(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url), 'utf8')) as Sample[];

const target = (box: VsdBox): VsdRouteTarget => {
	const { left, right, bottom, top } = box;
	const corners = [[left, bottom], [right, bottom], [right, top], [left, top]].map(([x, y]) => ({ x: x!, y: y! }));
	return { box, outline: { corners }, upright: true, group: false, exact: true };
};

/** Paths that are Visio's, and those that are not known. */
function compare(name: string) {
	const counts = { right: 0, unknown: 0 };
	for (const [cells, shapes, expected] of read(name)) {
		const cell = Object.fromEntries(cells.split(' ').filter(Boolean).map((item) => item.split('=')).map(([key, value]) => [key, Number(value)]));
		const pair = (key: string, usual: number) => ({ x: cell[`${key}X`] ?? usual, y: cell[`${key}Y`] ?? usual });
		const [a, b, ...others] = shapes.split(' ').map((item): VsdBox => {
			const [x, y, width, height] = item.split(',').map(Number) as [number, number, number, number];
			return { left: x - width / 2, right: x + width / 2, bottom: y - height / 2, top: y + height / 2 };
		});
		const spacing = { avenueSize: pair('AvenueSize', 0.375), blockSize: pair('BlockSize', 0.25), lineToNode: pair('LineToNode', 0.125) };
		const route = vsdRoute(target(a!), target(b!), cell['RouteStyle'] ?? 0, others, spacing);
		if (!route?.known) {
			counts.unknown++;
			continue;
		}
		const actual = route.path.flatMap(({ x, y }) => [x, y]);
		const numbers = expected.split(' ').flatMap((point) => point.split(',').map(Number));
		expect(actual, shapes).toHaveLength(numbers.length);
		actual.forEach((value, i) => expect(Math.abs(value - numbers[i]!), shapes).toBeLessThan(1e-4));
		counts.right++;
	}
	return counts;
}

describe('VSD connectors with other shapes in the way', () => {
	it('take the widest gap, or are refused', () => {
		expect(compare('shapes-between.json')).toEqual({ right: 410, unknown: 30 });
	});
});
