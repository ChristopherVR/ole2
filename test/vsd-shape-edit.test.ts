import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdShape } from '../src/vsd-document.js';

/** Expected results below were recorded from Visio 16 after the same edit through COM. */
const load = (name: string): VsdDocument =>
	new VsdDocument(
		new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}.vsd`, import.meta.url))),
	);
const shapeOf = (doc: VsdDocument, page: number, id: number): VsdShape =>
	doc.pages.find((p) => p.id === page)!.shapes.find((s) => s.id === id)!;
const reload = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.serialize());

/** Everything the model reads, for finding shapes that an edit was not meant to touch. */
const snapshot = (shape: VsdShape): unknown => ({
	transform: shape.transform,
	endpoints: shape.endpoints,
	text: shape.text,
	geometry: shape.geometrySections,
	line: shape.line,
	fill: shape.fill,
	characters: shape.characterRuns,
});

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.serialize();
	const { revision, dirty } = doc;
	expect(edit).toThrow(reason);
	expect(doc.serialize()).toEqual(before);
	expect(doc.revision).toBe(revision);
	expect(doc.dirty).toBe(dirty);
}

describe('VSD transform edits with dependent formulas', () => {
	it('recalculates the local pin and geometry of a resized shape', () => {
		const doc = load('native-rich');
		const shape = shapeOf(doc, 0, 5);
		shape.transform = { ...shape.transform!, width: 5, height: 2 };
		const next = shapeOf(reload(doc), 0, 5);
		expect(next.transform).toMatchObject({ width: 5, height: 2, localPinX: 2.5, localPinY: 1 });
		expect(next.geometrySections[0]!.rows.at(-1)).toMatchObject({ kind: 'polylineTo', x: 5, y: 2 });
	});

	it('leaves every other shape alone', () => {
		const doc = load('native-rich');
		const before = load('native-rich');
		const box = shapeOf(doc, 0, 2);
		box.transform = { ...box.transform!, pinX: 4, width: 1.25, angle: 0.5, flipX: true };
		const after = reload(doc);
		for (const page of after.pages) {
			for (const shape of page.shapes) {
				if (page.id === 0 && shape.id === 2) continue;
				expect(snapshot(shape)).toEqual(snapshot(shapeOf(before, page.id, shape.id)));
			}
		}
	});

	it('follows references from other shapes on the page', () => {
		const doc = load('native-formulas');
		const shape = shapeOf(doc, 0, 1);
		// Shape 3 has PinX = Cells!PinX+3 in.
		shape.transform = { ...shape.transform!, pinX: 1.5, width: 5 };
		const next = reload(doc);
		expect(shapeOf(next, 0, 1).transform).toMatchObject({ pinX: 1.5, width: 5, localPinX: 2.5 });
		expect(shapeOf(next, 0, 3).transform).toMatchObject({ pinX: 4.5 });
	});

	it('follows a change through functions on other shapes', () => {
		const doc = load('native-formulas');
		const shape = shapeOf(doc, 0, 1);
		// Shape 3 has Width = 4 in - Cells!Height, and Height = IF(...) of that width.
		shape.transform = { ...shape.transform!, height: 3 };
		expect(shapeOf(reload(doc), 0, 3).transform).toMatchObject({ width: 1, height: 1 });
	});

	it('gives an instance its own geometry when it no longer matches the master', () => {
		const doc = load('native-hierarchy');
		const shape = shapeOf(doc, 0, 6);
		expect(shape.masterShapeId).not.toBe(0xffffffff);
		shape.transform = { ...shape.transform!, pinX: 5, width: 2, height: 3 };
		const next = shapeOf(reload(doc), 0, 6);
		expect(next.transform).toMatchObject({ pinX: 5, width: 2, height: 3, localPinX: 1, localPinY: 1.5 });
		const points = next.geometry.map(({ x, y }) => [x, y]);
		expect(points).toEqual([[0, 0], [2, 0], [2, 3], [0, 3], [0, 0]]);
	});

	it('edits a shape inside a group in the coordinates of its parent', () => {
		const doc = load('native-rich');
		const child = shapeOf(doc, 0, 12);
		expect(child.parentId).toBe(14);
		child.transform = { ...child.transform!, pinX: 0.75, width: 0.6 };
		expect(shapeOf(reload(doc), 0, 12).transform).toMatchObject({ pinX: 0.75, width: 0.6, localPinX: 0.3 });
	});

	it('refuses to move a shape to where its connector would take another path', () => {
		const doc = load('native-rich');
		const shape = shapeOf(doc, 4, 2);
		doc.page(4).setFormula('RouteStyle', '2');
		expectRefusal(doc, 'glued-connector', () => {
			shape.transform = { ...shape.transform!, pinX: 2.5 };
		});
		expectRefusal(doc, 'glued-endpoint', () => {
			const connector = shapeOf(doc, 4, 4);
			connector.endpoints = { ...connector.endpoints!, beginX: 1 };
		});
	});
});

describe('VSD endpoint and geometry edits', () => {
	it('moves the ends of a line and derives its size and angle', () => {
		const doc = load('native-formulas');
		const line = shapeOf(doc, 0, 2);
		line.endpoints = { ...line.endpoints!, beginX: 4, beginY: 1 };
		const next = shapeOf(reload(doc), 0, 2);
		expect(next.endpoints).toEqual({ beginX: 4, beginY: 1, endX: 7, endY: 6 });
		expect(next.transform!.pinX).toBeCloseTo(5.5, 12);
		expect(next.transform!.width).toBeCloseTo(Math.hypot(3, 5), 12);
		expect(next.transform!.angle).toBeCloseTo(Math.atan2(5, 3), 12);
	});

	it('refuses transforms of lines and endpoints of boxes', () => {
		const doc = load('native-formulas');
		const line = shapeOf(doc, 0, 2);
		const box = shapeOf(doc, 0, 3);
		expect(box.endpoints).toBeUndefined();
		expectRefusal(doc, 'one-dimensional-transform', () => {
			line.transform = { ...line.transform!, width: 9 };
		});
		expectRefusal(doc, 'two-dimensional-shape', () => {
			box.endpoints = { beginX: 0, beginY: 0, endX: 1, endY: 1 };
		});
		expectRefusal(doc, 'invalid-endpoints', () => {
			line.endpoints = { ...line.endpoints!, endX: Number.NaN };
		});
	});

	it('changes only the named geometry coordinates', () => {
		const doc = load('native-rich');
		const before = shapeOf(load('native-rich'), 0, 9).geometrySections;
		shapeOf(doc, 0, 9).setGeometryRow(0, 2, { bow: 0.4 });
		const after = shapeOf(reload(doc), 0, 9).geometrySections;
		expect(after[0]!.rows[1]).toEqual({ ...before[0]!.rows[1], bow: 0.4 });
		expect(after[0]!.rows.toSpliced(1, 1)).toEqual(before[0]!.rows.toSpliced(1, 1));
		expect(after[1]).toEqual(before[1]);
	});

	it('refuses unknown rows and values', () => {
		const doc = load('native-rich');
		const shape = shapeOf(doc, 0, 9);
		expectRefusal(doc, 'missing-geometry-row', () => shape.setGeometryRow(0, 99, { x: 1 }));
		expectRefusal(doc, 'missing-geometry-row', () => shape.setGeometryRow(7, 1, { x: 1 }));
		expectRefusal(doc, 'invalid-geometry-value', () => shape.setGeometryRow(0, 1, { bow: 1 }));
		expectRefusal(doc, 'invalid-geometry', () => shape.setGeometryRow(0, 1, { x: Infinity }));
	});
});

describe('VSD curve rows', () => {
	const rows = (id: number) => shapeOf(load('native-rich'), 0, id).geometrySections.map((s) => s.rows);

	it('reads polylines and NURBS with their point lists', () => {
		expect(rows(5)[0]![1]).toMatchObject({
			kind: 'polylineTo',
			relativeX: true,
			relativeY: true,
			points: [{ x: 1 / 3, y: 1 }, { x: 2 / 3, y: 0 }],
		});
		expect(rows(6)[0]![1]).toMatchObject({
			kind: 'nurbsTo',
			x: 3,
			y: 1,
			degree: 3,
			lastKnot: 1,
			points: [{ x: 1 / 3, y: 1, knot: 0, weight: 1 }, { x: 2 / 3, y: 0, knot: 0, weight: 1 }],
		});
	});

	it('reads splines, elliptical arcs and infinite lines', () => {
		expect(rows(7)[0]![1]).toMatchObject({ kind: 'ellipticalArcTo', x: 1, controlX: 0.5, axisRatio: 1 });
		expect(rows(9)[0]!.map((row) => row.kind)).toEqual([
			'moveTo',
			'arcTo',
			'splineStart',
			'splineKnot',
			'splineKnot',
			'splineKnot',
		]);
		expect(rows(9)[0]![2]).toMatchObject({ x: 1.5, y: 0.75, firstKnot: 0, lastKnot: 4, degree: 3 });
		expect(rows(9)[1]).toEqual([{ kind: 'infiniteLine', id: 1, x: 0, y: 0.5, secondX: 1, secondY: 0.5 }]);
	});
});
