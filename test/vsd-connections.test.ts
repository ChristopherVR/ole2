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
		// Too close for a straight line, and too little in common.
		expectRefusal(doc, 'glued-connector', move({ pinX: 4.6 }));
		expectRefusal(doc, 'glued-connector', move({ pinX: 7, pinY: 8.95 }));
		// A shape in the way counts only once connectors may be led around it.
		const block = page.addShape({ kind: 'rectangle', pinX: 5, pinY: 10.5, width: 0.5, height: 3 });
		move({ pinX: 9 })();
		move({ pinX: 9, pinY: 11 })();
		move({ pinX: 9, pinY: 8 })();
		block.setFormula('ObjType', '1');
		expectRefusal(doc, 'obstructed-connector', move({ pinX: 9, pinY: 11 }));
		expectRefusal(doc, 'glued-connector', () => page.addConnector(2, 2));
		expectRefusal(doc, 'missing-shape', () => page.addConnector(2, 99));
	});
});

interface Sample {
	readonly style: number;
	readonly shapes: string;
	readonly path: string | null;
}

/** Draw the shapes of a sample: `r` rectangle, `e` ellipse, `d` diamond, then x, y, width, height
 * and angle. The third is one that connectors are led around. */
function drawSample({ style, shapes }: Sample) {
	const doc = open();
	const page = doc.addPage({ name: 'Sample' });
	const ids = shapes.split(' ').map((item) => {
		const [kind, ...values] = item.split(',');
		const [x, y, width, height, angle = 0] = values.map(Number) as [number, number, number, number];
		const corners = [
			{ x: x - width / 2, y },
			{ x, y: y + height / 2 },
			{ x: x + width / 2, y },
			{ x, y: y - height / 2 },
		];
		const shape =
			kind === 'd'
				? page.addShape({ kind: 'polyline', closed: true, points: corners })
				: page.addShape({
						kind: kind === 'e' ? 'ellipse' : 'rectangle',
						pinX: x,
						pinY: y,
						width,
						height,
					});
		if (angle) shape.transform = { ...shape.transform!, angle };
		return shape.id;
	});
	if (style) page.setFormula('RouteStyle', String(style));
	if (ids[2] !== undefined) page.shape(ids[2]).setFormula('ObjType', '1');
	return { doc, page, from: ids[0]!, to: ids[1]! };
}

describe('VSD connector routes', () => {
	const samples = (
		JSON.parse(
			readFileSync(new URL('./fixtures/vsd/routes.json', import.meta.url), 'utf8'),
		) as [number, string, string | null][]
	).map(([style, shapes, path]): Sample => ({ style, shapes, path }));

	it('draws the paths that Visio 16 drew', { timeout: 30_000 }, () => {
		const known = samples.filter((sample) => sample.path);
		expect(new Set(known.map((sample) => sample.style)).size).toBeGreaterThan(15);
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
		expect(doc.connectorRouting).toBe('exact');
		doc.connectorRouting = 'simple';
		shape.transform = { ...before, pinX: 4.6 };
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
