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
		// Too close for a straight line, too little in common, and turned.
		expectRefusal(doc, 'glued-connector', move({ pinX: 4.6 }));
		expectRefusal(doc, 'glued-connector', move({ pinX: 7, pinY: 9.1 }));
		expectRefusal(doc, 'glued-connector', move({ angle: 0.5 }));
		page.addShape({ kind: 'rectangle', pinX: 5, pinY: 9.5, width: 0.5, height: 0.5 });
		move({ pinX: 9 })();
		expectRefusal(doc, 'obstructed-connector', move({ pinX: 8, pinY: 9.9 }));
		expectRefusal(doc, 'glued-connector', () => page.addConnector(2, 2));
		expectRefusal(doc, 'missing-shape', () => page.addConnector(2, 99));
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
