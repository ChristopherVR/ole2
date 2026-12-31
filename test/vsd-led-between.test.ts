import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd } from '../src/index.js';
import { vsdMazeRoute } from '../src/vsd-route-maze.js';
import { isVsdSideCrossed, vsdRoute, vsdRoutePast, type VsdBox, type VsdRouteTarget } from '../src/vsd-route.js';

/** Cells of the page in inches, boxes as x, y, width and height, and the path. The first two boxes are joined; one can
 * name a point in shares of its size, or be the place of an end that is not glued. A box after `~` keeps `ObjType` 0. */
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
		const boxes = shapes.split(' ').map((item) => ({ isPassed: item.startsWith('~'), numbers: item.replace('~', '').split(',').map(Number) }));
		const [a, b] = boxes.map(({ numbers }) => numbers);
		const others = (isPassed: boolean) => boxes.slice(2).filter((item) => item.isPassed === isPassed).map(({ numbers }) => boxOf(numbers));
		const spacing = { avenueSize: pair('AvenueSize', 0.375), blockSize: pair('BlockSize', 0.25), lineToNode: pair('LineToNode', 0.125) };
		const route = vsdRoutePast(endOf(a!), endOf(b!), cell['RouteStyle'] ?? 0, others(false), others(true), spacing);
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
		['alone', { right: 222, unknown: 28 }],
		['ties', { right: 264, unknown: 16 }],
		['others', { right: 116, unknown: 34 }],
		['spacing', { right: 81, unknown: 39 }],
		['close', { right: 22, unknown: 11 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD connectors between two points that other shapes or narrow lanes may turn', () => {
	const samples = read('led-points-turned.json');
	it('are refused where earlier rules wrote another path than Visio', () => {
		const turned = samples.filter((sample) => sample[3] === 'turned');
		expect(compare(turned)).toEqual({ right: 0, unknown: turned.length });
	});
	it('are written where the version before wrote the path of Visio', () => {
		const kept = samples.filter((sample) => sample[3] === 'kept');
		expect(kept.length).toBeGreaterThan(100);
		expect(compare(kept)).toEqual({ right: kept.length, unknown: 0 });
	});
});

describe('VSD connectors beside a shape that nothing is glued to', () => {
	const samples = read('led-past.json');
	it('pass it while they need one bend at most, and are led around it otherwise', () => {
		expect(compare(samples)).toEqual({ right: 252, unknown: 252 });
	});
	it('would take another path if it always counted, or never', () => {
		const paths = (isAlways: boolean) => samples.map(([cells, shapes, path, kind]): Sample =>
			[cells, isAlways ? shapes.replaceAll('~', '') : shapes.split(' ').filter((item) => !item.startsWith('~')).join(' '), path, kind]);
		expect(() => compare(paths(true))).toThrow();
		expect(() => compare(paths(false))).toThrow();
	});
});

describe('VSD connectors between points that go around a shape that sticks out', () => {
	const samples = read('led-points-around.json');
	it.each([
		['around', { right: 62, unknown: 64 }],
		['near', { right: 92, unknown: 75 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD connectors with an end that is not glued, networks and nearly level sides', () => {
	const samples = read('led-loose.json');
	it.each([
		['loose', { right: 289, unknown: 443 }],
		['network', { right: 108, unknown: 128 }],
		['near', { right: 76, unknown: 69 }],
		['wider', { right: 0, unknown: 3 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD lines of others in front of a whole shape', () => {
	const path = [{ x: 7, y: 13 }, { x: 7, y: 10 }, { x: 9, y: 10 }];
	const shape = boxOf([10, 10, 2, 1]);
	it('count where they lie before the side at which a line with a loose end arrives', () => {
		// Visio moved this line to y = 9.859375.
		expect(isVsdSideCrossed(path, shape, false, [boxOf([8.25, 10.875, 0, 1.25])])).toBe(true);
		expect(isVsdSideCrossed(path, shape, false, [boxOf([8.25, 11.5, 0, 1])])).toBe(false);
		expect(isVsdSideCrossed([...path].reverse(), shape, true, [boxOf([8.25, 10.875, 0, 1.25])])).toBe(true);
	});
});

describe('VSD connectors between a point and a whole shape', () => {
	const samples = read('led-point-shape.json');
	it.each([
		['any', { right: 173, unknown: 77 }],
		['facing', { right: 147, unknown: 103 }],
		['close', { right: 129, unknown: 71 }],
		['inside', { right: 136, unknown: 7 }],
		['away', { right: 37, unknown: 123 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});
});

describe('VSD connectors between shapes that overlap or are thin', () => {
	const samples = read('led-overlaps.json');
	it.each([
		['over', { right: 255, unknown: 6 }],
		['straight', { right: 120, unknown: 0 }],
		['thin', { right: 100, unknown: 0 }],
		['styles', { right: 165, unknown: 118 }],
	])('%s: take the path of Visio, or are refused', (kind, expected) => {
		expect(compare(samples.filter((sample) => sample[3] === kind))).toEqual(expected);
	});

	const path = (style: number, a: number[], b: number[]) => {
		const route = vsdRoute(endOf(a), endOf(b), style);
		return route?.known ? route.path.map(({ x, y }) => `${+x.toFixed(6)},${+y.toFixed(6)}`).join(' ') : undefined;
	};

	it('go out and back where the middles are level', () => {
		expect(path(17, [10, 10, 1, 2], [11, 10, 2, 1])).toBe('10.5,10 12.125,10 12.125,10 12,10');
		expect(path(0, [10, 10, 1, 2], [10, 10.5, 2, 1])).toBe('10,11 10,11.125 10,11.125 10,11');
	});

	it('join the nearest middles instead of the corners within a degree of level', () => {
		expect(path(2, [10, 10, 2, 2], [14, 12.034, 2, 2])).toBe('11,10 13,12.034');
		expect(path(2, [10, 10, 2, 2], [14, 12.036, 2, 2])).toBe('11,11 13,11.036');
	});

	it('begin at the back where the line between the centres ends on the edge of the first shape', () => {
		expect(path(16, [10, 10, 3, 2], [11, 9, 2, 2])).toBe('9,11 10,10');
		expect(path(16, [10, 10, 3, 2], [12, 8, 2, 3])).toBe('11,9 13,7');
	});

	it('go around the first free corner in flowcharts', () => {
		expect(path(3, [10, 10, 2, 2], [11, 9, 1, 1])).toBe('10,9 10,8.3125 11.6875,8.3125 11.6875,9 11.5,9');
		expect(path(4, [10, 10, 2.5, 2.5], [9.5, 8, 1.5, 2.5])).toBe('10,11.25 10,11.4375 8.5625,11.4375 8.5625,8 8.75,8');
	});

	it('are refused where Visio draws a line without a length', () => {
		expect(path(2, [10, 10, 3.25, 1.75], [12, 10.25, 0.75, 2])).toBeUndefined();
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
		['points', { right: 68, unknown: 22 }],
		['point and shape', { right: 38, unknown: 12 }],
		['loose and shape', { right: 33, unknown: 7 }],
		['loose and point', { right: 22, unknown: 8 }],
		['loose', { right: 18, unknown: 12 }],
		['overlap', { right: 26, unknown: 14 }],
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

describe('VSD drawings with a shape that nothing is glued to', () => {
	const setUp = (style: number, shapes: readonly (readonly [number, number, number, number])[]) => {
		const doc = createVsd();
		const page = doc.pages[0]!;
		page.setFormula('RouteStyle', String(style));
		const ids = shapes.map(([pinX, pinY, width, height]) => page.addShape({ kind: 'rectangle', pinX, pinY, width, height }).id);
		return { page, ids };
	};
	it('let a straight line pass through it, also after a shape at its end moved', () => {
		const { page, ids } = setUp(0, [[6, 8, 1.124, 1.013], [11.356, 7.193, 1.158, 1.132], [9.465, 7.478, 0.803, 1.244]]);
		const { id } = page.addConnector(ids[0]!, ids[1]!);
		const height = () => page.shape(id).transform!.pinY;
		expect(height()).toBeCloseTo(7.62625, 4);
		page.shape(ids[0]!).transform = { ...page.shape(ids[0]!).transform!, pinX: 6.422, pinY: 7.85 };
		expect(height()).toBeCloseTo(7.55125, 4);
	});
	it('do not get a line with two bends through it', () => {
		const shapes = [[6, 8, 1, 1], [12, 6.5, 1, 1], [9, 7.25, 1, 1]] as const;
		const { page, ids } = setUp(3, shapes);
		expect(() => page.addConnector(ids[0]!, ids[1]!)).toThrowError(expect.objectContaining({ reason: 'obstructed-connector' }));
		const free = setUp(3, shapes.slice(0, 2));
		expect(() => free.page.addConnector(free.ids[0]!, free.ids[1]!)).not.toThrow();
	});
});
