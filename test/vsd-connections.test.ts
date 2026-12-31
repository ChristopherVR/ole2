import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdPage } from '../src/index.js';

const rich = new Uint8Array(
	readFileSync(new URL('./fixtures/vsd/native-rich.vsd', import.meta.url)),
);
const open = (): VsdDocument => new VsdDocument(new Uint8Array(rich));
const reopen = (doc: VsdDocument, page: VsdPage): VsdPage =>
	new VsdDocument(doc.getBytes()).page(page.id);
const box = (page: VsdPage, pinX: number, pinY: number, width = 2, height = 1): number =>
	page.addShape({ kind: 'rectangle', pinX, pinY, width, height }).id;

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.getBytes();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(doc.getBytes(), before)).toBe(0);
	expect(doc.revision).toBe(revision);
}

const path = (page: VsdPage, id: number): number[][] =>
	page.shape(id).geometrySections[0]!.rows.map((row: any) => [row.x, row.y]);

describe('VSD dynamic connectors', () => {
	it('reads connections', () => {
		expect(open().page(4).connections).toEqual([
			{ connectorId: 4, end: 'begin', shapeId: 2 },
			{ connectorId: 4, end: 'end', shapeId: 3 },
		]);
	});

	// Expected values are those of Visio 16 after the same moves.
	it.each([
		[3, { pinX: 7, pinY: 8.25 }, [3, 8.125, 5.5, 8.125], [[0, 0.125], [2.5, 0.125]]],
		[3, { pinX: 2.25, pinY: 5 }, [2, 7.5, 2, 5.5], [[0.125, 0], [0.125, -2]]],
		[3, { pinX: 7, pinY: 10 }, [2, 8.5, 5.5, 10], [[0, 0], [0, 1.5], [3.5, 1.5]]],
		[2, { pinX: 9, pinY: 11 }, [9, 10.5, 6.5, 8], [[0, 0], [0, -2.5], [-2.5, -2.5]]],
	] as const)('follows shape %i to %o', (id, move, ends, points) => {
		const doc = open();
		const shape = doc.page(4).shape(id);
		shape.transform = { ...shape.transform!, ...move };
		const page = reopen(doc, doc.page(4));
		const [beginX, beginY, endX, endY] = ends;
		expect(page.shape(4).endpoints).toEqual({ beginX, beginY, endX, endY });
		expect(path(page, 4)).toEqual(points);
		expect(page.connections).toHaveLength(2);
	});

	it('keeps following after several moves and a new size', () => {
		const doc = open();
		const page = doc.page(4);
		const shape = page.shape(3);
		shape.transform = { ...shape.transform!, pinX: 7, pinY: 10 };
		shape.transform = { ...shape.transform!, pinX: 7, pinY: 8, height: 2, localPinY: 1 };
		expect(page.shape(4).endpoints).toEqual({ beginX: 3, beginY: 8, endX: 5.5, endY: 8 });
	});

	it('draws connectors between new shapes', () => {
		const doc = open();
		const page = doc.addPage({ name: 'Links' });
		const [a, b, c] = [box(page, 2, 2), box(page, 6, 2), box(page, 8, 6)];
		const straight = page.addConnector(a, b);
		expect(straight.endpoints).toEqual({ beginX: 3, beginY: 2, endX: 5, endY: 2 });
		const bent = page.addConnector(a, c);
		expect(path(page, bent.id)).toEqual([[0, 0], [0, 3.5], [5, 3.5]]);
		const { connections } = reopen(doc, page);
		expect(connections).toEqual([
			{ connectorId: straight.id, end: 'begin', shapeId: a },
			{ connectorId: straight.id, end: 'end', shapeId: b },
			{ connectorId: bent.id, end: 'begin', shapeId: a },
			{ connectorId: bent.id, end: 'end', shapeId: c },
		]);
		page.shape(b).delete();
		expect(page.shape(straight.id).connections).toEqual([
			{ connectorId: straight.id, end: 'begin', shapeId: a },
		]);
	});

	it('disconnects one end or both', () => {
		const doc = open();
		const page = doc.page(4);
		const connector = page.shape(4);
		const before = connector.endpoints;
		connector.disconnect('begin');
		expect(connector.connections).toEqual([{ connectorId: 4, end: 'end', shapeId: 3 }]);
		connector.disconnect();
		expect(connector.connections).toEqual([]);
		expect(connector.endpoints).toEqual(before);
		const shape = page.shape(3);
		shape.transform = { ...shape.transform!, pinX: 8 };
		expect(reopen(doc, page).shape(4).endpoints).toEqual(before);
		expectRefusal(doc, 'missing-connection', () => connector.disconnect());
	});

	it('refuses paths that Visio would choose differently', () => {
		const doc = open();
		const page = doc.page(4);
		const shape = page.shape(3);
		const move = (values: object) => () => {
			shape.transform = { ...shape.transform!, ...values };
		};
		// Along an edge that both share, and too little in common for any path that was measured.
		page.setFormula('RouteStyle', '2');
		expectRefusal(doc, 'glued-connector', move({ pinX: 4.5, pinY: 8.2 }));
		page.setFormula('RouteStyle', '6');
		expectRefusal(doc, 'glued-connector', move({ pinX: 4, pinY: 8.9 }));
		page.setFormula('RouteStyle', '0');
		// A shape in the way counts only once connectors may be led around it.
		const block = page.addShape({ kind: 'rectangle', pinX: 5, pinY: 10.5, width: 0.5, height: 3 });
		move({ pinX: 9 })();
		move({ pinX: 9, pinY: 11 })();
		move({ pinX: 9, pinY: 8 })();
		block.setFormula('ObjType', '1');
		move({ pinX: 9, pinY: 11 })();
		// In the very middle it leaves two equal gaps, and rounding decides which one Visio takes.
		const { pinY } = page.shape(2).transform!;
		block.transform = { ...block.transform!, pinY, height: 0.3, localPinY: 0.15 };
		expectRefusal(doc, 'obstructed-connector', move({ pinX: 9, pinY }));
		expectRefusal(doc, 'glued-connector', () => page.addConnector(2, 2));
		expectRefusal(doc, 'missing-shape', () => page.addConnector(2, 99));
	});
});

interface Sample {
	readonly style: number;
	readonly shapes: string;
	readonly path: string | null;
	/** Cells of the page, as `Name=value_unit`. */
	readonly cells?: string;
}

const POLYGONS: Record<string, readonly (readonly [number, number])[]> = {
	d: [[0, 0.5], [0.5, 1], [1, 0.5], [0.5, 0]],
	t: [[0, 0], [0.5, 1], [1, 0]],
	l: [[0, 0], [0, 1], [0.4, 1], [0.4, 0.4], [1, 0.4], [1, 0]],
	u: [[0, 0], [0, 1], [0.3, 1], [0.3, 0.4], [0.7, 0.4], [0.7, 1], [1, 1], [1, 0]],
	s: [[0, 0.5], [0.35, 0.65], [0.5, 1], [0.65, 0.65], [1, 0.5], [0.65, 0.35], [0.5, 0], [0.35, 0.35]],
};
const CENTRE = [0.5, 0.5] as const;
const MIDDLES = [[0.5, 0], [1, 0.5], [0.5, 1], [0, 0.5]] as const;

/** Draw the shapes of a sample: `r` rectangle, `e` ellipse, `d` diamond, `t` triangle, `l`, `u` and
 * `s` (star), then x, y, width, height and angle. `p`, `q`, `c` and a `+` stand for connection
 * points. Those from the third on are shapes that connectors are led around. */
function drawSample({ style, shapes, cells }: Sample) {
	const doc = open();
	const page = doc.addPage({ name: 'Sample' });
	const ids = shapes.split(' ').map((item) => {
		const [kind, ...values] = item.split(',');
		const [x, y, width, height, angle = 0] = values.map(Number) as [number, number, number, number];
		const polygon = POLYGONS[kind![0]!];
		const shape = polygon
			? page.addShape({
					kind: 'polyline',
					closed: true,
					points: polygon.map(([u, v]) => ({ x: x + (u - 0.5) * width, y: y + (v - 0.5) * height })),
				})
			: page.addShape({
					kind: kind![0] === 'e' ? 'ellipse' : 'rectangle',
					pinX: x,
					pinY: y,
					width,
					height,
				});
		const sides = kind![1] || kind === 'p' || kind === 'q' ? MIDDLES : [];
		for (const [u, v] of kind === 'q' || kind === 'c' ? [...sides, CENTRE] : sides) {
			shape.addConnectionPoint({ x: u * width, y: v * height });
		}
		if (angle) shape.transform = { ...shape.transform!, angle };
		return shape.id;
	});
	if (style) page.setFormula('RouteStyle', String(style));
	for (const cell of cells?.split(' ') ?? []) {
		const [name, value] = cell.split('=') as [string, string];
		page.setFormula(name, value.replace('_', ' '));
	}
	for (const id of ids.slice(2)) page.shape(id).setFormula('ObjType', '1');
	return { doc, page, from: ids[0]!, to: ids[1]! };
}

describe('VSD connector routes', () => {
	const read = (name: string): Sample[] =>
		(
			JSON.parse(
				readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url), 'utf8'),
			) as [number, string, string | null, string?][]
		).map(([style, shapes, path, cells]) => ({ style, shapes, path, cells }));
	const samples = read('routes.json');
	/** Angles are in degrees here. */
	const close = read('close-routes.json').map((sample) => ({
		...sample,
		shapes: sample.shapes.replace(
			/(^| )(([^, ]+,){5})([^, ]+)/g,
			(_, space, rest, _last, angle) => `${space}${rest}${(Number(angle) * Math.PI) / 180}`,
		),
	}));

	const PART = 40;
	const parts = Object.entries({ usual: samples, 'close, turned, curved, pinned or obstructed': close }).flatMap(([name, list]) => {
		const known = list.filter((sample) => sample.path);
		return Array.from({ length: Math.ceil(known.length / PART) }, (_, i) =>
			[name, i * PART, known.slice(i * PART, (i + 1) * PART)] as const);
	});

	it.each([[samples], [close]])('are measured in more than ten styles', (list) => {
		expect(new Set(list.filter((sample) => sample.path).map((sample) => sample.style)).size).toBeGreaterThan(10);
	});

	it.each(parts)('draws the paths that Visio 16 drew: %s, from %i', { timeout: 30_000 }, (_, _from, known) => {
		for (const sample of known) {
			const { page, from, to } = drawSample(sample);
			const { id } = page.addConnector(from, to);
			const { pinX, pinY, localPinX, localPinY } = page.shape(id).transform!;
			const drawn = path(page, id).map(([x, y]) => [
				x! + pinX - localPinX,
				y! + pinY - localPinY,
			]);
			const expected = sample.path!.split(' ').map((point) => point.split(',').map(Number));
			expect(drawn, sample.shapes).toHaveLength(expected.length);
			drawn.flat().forEach((value, i) => {
				expect(value, `${sample.style} ${sample.shapes}`).toBeCloseTo(expected.flat()[i]!, 3);
			});
		}
	});

	it('finds the paths in a drawing of Visio 16 again', { timeout: 30_000 }, () => {
		const file = readFileSync(new URL('./fixtures/vsd/native-routes.vsd', import.meta.url));
		const doc = new VsdDocument(new Uint8Array(file));
		expect(doc.pages).toHaveLength(43);
		for (const page of doc.pages) {
			const [{ connectorId }, { shapeId }] = page.connections as [any, any];
			const drawn = (): number[] => {
				const { pinX, pinY, localPinX, localPinY } = page.shape(connectorId).transform!;
				return path(page, connectorId).flatMap(([x, y]) => [x! + pinX - localPinX, y! + pinY - localPinY]);
			};
			const before = drawn();
			const shape = page.shape(shapeId);
			const place = shape.transform!;
			// Moving is refused unless the stored path is the one that the rules give.
			shape.transform = { ...place, pinX: place.pinX + 0.01 };
			expect(drawn()).not.toEqual(before);
			shape.transform = place;
			drawn().forEach((value, i) => expect(value, page.name).toBeCloseTo(before[i]!, 5));
		}
	});

	it('draws a simple path on request where Visio may choose another', { timeout: 30_000 }, () => {
		for (const sample of samples.filter((item) => !item.path)) {
			const { doc, page, from, to } = drawSample(sample);
			expectRefusal(doc, 'glued-connector', () => page.addConnector(from, to));
			expect(doc.simpleRoutes).toEqual([]);
			doc.connectorRouting = 'simple';
			const { id } = page.addConnector(from, to);
			const pageId = page.id;
			const report = { pageId, connectorId: id, reason: 'glued-connector' };
			expect(doc.simpleRoutes).toEqual([report]);
			expect(reopen(doc, page).shape(id).connections).toHaveLength(2);
		}
	});

	it('reports a simple path until the route is known again', () => {
		const doc = open();
		const page = doc.page(4);
		const shape = page.shape(3);
		const before = shape.transform!;
		page.setFormula('RouteStyle', '6');
		expect(doc.connectorRouting).toBe('exact');
		doc.connectorRouting = 'simple';
		shape.transform = { ...before, pinX: 4, pinY: 8.9 };
		expect(doc.simpleRoutes).toEqual([
			{ pageId: 4, connectorId: 4, reason: 'glued-connector' },
		]);
		expect(page.shape(4).endpoints).toMatchObject({ beginX: 3 });
		const { connections } = reopen(doc, page);
		expect(connections).toHaveLength(2);
		page.shape(4).delete();
		expect(doc.simpleRoutes).toEqual([]);
		expect(() => {
			doc.connectorRouting = 'other' as 'exact';
		}).toThrow('invalid-connector-routing');
	});
});

describe('VSD lines glued to connection points', () => {
	const setup = () => {
		const doc = open();
		const page = doc.addPage({ name: 'Lines' });
		const target = page.shape(box(page, 4, 4));
		target.addConnectionPoint({ x: 2, y: 0.5 });
		target.addConnectionPoint({ x: 0, y: 0.5 });
		const line = page.addShape({ kind: 'line', beginX: 0, beginY: 0, endX: 1, endY: 1 });
		return { doc, page, target, line };
	};

	it('moves the glued end with the shape', () => {
		const { doc, page, target, line } = setup();
		line.connect('end', target.id, 0);
		expect(line.endpoints).toEqual({ beginX: 0, beginY: 0, endX: 5, endY: 4 });
		target.transform = { ...target.transform!, pinX: 6, width: 4, angle: Math.PI / 2 };
		const saved = reopen(doc, page).shape(line.id);
		expect(saved.connections).toEqual([
			{ connectorId: line.id, end: 'end', shapeId: target.id, pointIndex: 0 },
		]);
		expect(saved.endpoints!.endX).toBeCloseTo(6, 12);
		expect(saved.endpoints!.endY).toBeCloseTo(6, 12);
		expect(saved.transform!.width).toBeCloseTo(Math.hypot(6, 6), 12);
		// The free end can still be moved, and the point as well.
		line.endpoints = { ...line.endpoints!, beginX: 1 };
		target.setConnectionPoint(0, { x: 2, y: 0.5 });
		expect(line.endpoints!.beginX).toBe(1);
		expect(line.endpoints!.endY).toBeCloseTo(4, 12);
	});

	it('follows a group that holds the shape', () => {
		const doc = open();
		const page = doc.page(0);
		const line = page.addShape({ kind: 'line', beginX: 0, beginY: 0, endX: 1, endY: 1 });
		page.shape(12).addConnectionPoint({ x: 0, y: 0 });
		line.connect('begin', 12, 0);
		const before = line.endpoints!;
		const group = page.shape(14);
		group.transform = { ...group.transform!, pinX: group.transform!.pinX + 1 };
		expect(line.endpoints!.beginX).toBeCloseTo(before.beginX + 1, 12);
		expect(line.endpoints!.beginY).toBeCloseTo(before.beginY, 12);
	});

	it('refuses what would dangle', () => {
		const { doc, target, line } = setup();
		line.connect('begin', target.id, 1);
		expectRefusal(doc, 'referenced-connection-point', () => target.deleteConnectionPoint(1));
		expectRefusal(doc, 'missing-connection-point', () => line.connect('end', target.id, 2));
		expectRefusal(doc, 'invalid-connection', () => line.connect('end', line.id, 0));
		expectRefusal(doc, 'two-dimensional-shape', () => target.connect('end', line.id, 0));
		expectRefusal(doc, 'glued-endpoint', () => {
			line.endpoints = { ...line.endpoints!, beginX: 0 };
		});
	});

	it('connects again and renumbers points', () => {
		const { doc, page, target, line } = setup();
		line.connect('begin', target.id, 0);
		line.connect('begin', target.id, 1);
		expect(line.endpoints).toMatchObject({ beginX: 3, beginY: 4 });
		// The first point goes, and the line refers to the second by its new index.
		target.deleteConnectionPoint(0);
		expect(reopen(doc, page).shape(line.id).connections[0]!.pointIndex).toBe(0);
		target.transform = { ...target.transform!, pinY: 5 };
		expect(line.endpoints).toMatchObject({ beginX: 3, beginY: 5 });
		line.disconnect('begin');
		target.deleteConnectionPoint(0);
		expect(target.connectionPoints).toEqual([]);
	});
});
