import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdNewGeometryRow, type VsdShape } from '../src/index.js';

const rich = new Uint8Array(
	readFileSync(new URL('./fixtures/vsd/native-rich.vsd', import.meta.url)),
);
const open = (): VsdDocument => new VsdDocument(new Uint8Array(rich));
const saved = (doc: VsdDocument, page: number, id: number): VsdShape =>
	new VsdDocument(doc.getBytes()).page(page).shape(id);
const withoutIds = (shape: VsdShape, section: number) =>
	shape.geometrySections[section]!.rows.map(({ id: _, ...row }) => row);

const EVERY_ROW: VsdNewGeometryRow[] = [
	{ kind: 'moveTo', x: 0, y: 0 },
	{ kind: 'arcTo', x: 1, y: 1, bow: 0.25 },
	{
		kind: 'ellipticalArcTo',
		x: 0,
		y: 1,
		controlX: 0.5,
		controlY: 1.5,
		axisAngle: 0.2,
		axisRatio: 1.5,
	},
	{
		kind: 'polylineTo',
		x: 2,
		y: 0,
		relativeX: true,
		relativeY: false,
		points: [
			{ x: 0.2, y: 0.1 },
			{ x: 0.5, y: 0.9 },
		],
	},
	{
		kind: 'nurbsTo',
		x: 0,
		y: 0,
		knot: 0,
		weight: 1,
		firstKnot: 0,
		firstWeight: 1,
		lastKnot: 1,
		degree: 3,
		relativeX: true,
		relativeY: true,
		points: [
			{ x: 0.3, y: 1, knot: 0, weight: 1 },
			{ x: 0.6, y: 0, knot: 0, weight: 1 },
		],
	},
	{ kind: 'splineStart', x: 1, y: 1, secondKnot: 0, firstKnot: 0, lastKnot: 2, degree: 3 },
	{ kind: 'splineKnot', x: 2, y: 0, knot: 1 },
	{ kind: 'lineTo', x: 0, y: 0 },
];

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.getBytes();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(doc.getBytes(), before)).toBe(0);
	expect(doc.revision).toBe(revision);
}

describe('VSD geometry structure', () => {
	it('writes every kind of row as it is read', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		expect(box.addGeometrySection(EVERY_ROW, { noFill: true })).toBe(1);
		const single = box.addGeometrySection([
			{ kind: 'ellipse', centerX: 1, centerY: 1, leftX: 2, leftY: 1, topX: 1, topY: 2 },
		]);
		expect(single).toBe(2);
		const shape = saved(doc, 0, 2);
		expect(withoutIds(shape, 1)).toEqual(EVERY_ROW);
		expect(shape.geometrySections[1]).toMatchObject({ noFill: true, noLine: false, noShow: false });
		expect(shape.geometrySections).toHaveLength(3);
		// A second list of points joins the shape data that is there.
		box.addGeometryRow(1, EVERY_ROW[3]!);
		expect(withoutIds(saved(doc, 0, 2), 1)).toEqual([...EVERY_ROW, EVERY_ROW[3]]);
	});

	it('keeps references to rows behind an inserted or deleted one', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		const id = box.addGeometryRow(0, { kind: 'lineTo', x: 1.5, y: 0.25 }, 2);
		expect(withoutIds(box, 0)).toEqual([
			{ kind: 'moveTo', x: 0, y: 0 },
			{ kind: 'lineTo', x: 2, y: 0 },
			{ kind: 'lineTo', x: 1.5, y: 0.25 },
			{ kind: 'lineTo', x: 2, y: 1 },
			{ kind: 'lineTo', x: 0, y: 1 },
			{ kind: 'lineTo', x: 0, y: 0 },
		]);
		// The last row reads the first one, which lists it by position.
		const [move] = box.geometrySections[0]!.rows;
		box.setGeometryRow(0, move!.id, { x: 0.5 });
		expect(withoutIds(box, 0).at(-1)).toEqual({ kind: 'lineTo', x: 0.5, y: 0 });
		box.deleteGeometryRow(0, id);
		box.setGeometryRow(0, move!.id, { x: 0.25 });
		expect(withoutIds(saved(doc, 0, 2), 0).at(-1)).toEqual({ kind: 'lineTo', x: 0.25, y: 0 });
		expect(box.geometrySections[0]!.rows).toHaveLength(5);
		// New coordinates follow the size.
		const [added] = [box.addGeometryRow(0, { kind: 'lineTo', x: 1, y: 0.5 }, 2)];
		box.transform = { ...box.transform!, width: 4 };
		expect(box.geometrySections[0]!.rows.find((row) => row.id === added)).toMatchObject({ x: 2 });
	});

	it('deletes sections and renumbers the ones behind', () => {
		const doc = open();
		const shape = doc.page(0).shape(9);
		const last = shape.geometrySections.at(-1)!.rows;
		expect(shape.geometrySections).toHaveLength(2);
		shape.deleteGeometrySection(0);
		expect(saved(doc, 0, 9).geometrySections.map(({ rows }) => rows)).toEqual([last]);
		shape.deleteGeometrySection(0);
		expect(saved(doc, 0, 9).geometrySections).toEqual([]);
		shape.addGeometrySection([{ kind: 'moveTo', x: 0, y: 0 }, { kind: 'lineTo', x: 1, y: 1 }]);
		expect(saved(doc, 0, 9).geometrySections).toHaveLength(1);
	});

	it('edits point lists and flags', () => {
		const doc = open();
		const page = doc.page(0);
		const points = Array.from({ length: 300 }, (_, i) => ({ x: i / 300, y: (i % 7) / 7 }));
		const polyline = page.shape(5).geometrySections[0]!.rows.find((row) => row.kind === 'polylineTo')!;
		page.shape(5).setGeometryPoints(0, polyline.id, points);
		const nurbs = page.shape(6).geometrySections[0]!.rows.find((row) => row.kind === 'nurbsTo')!;
		const controls = [0.1, 0.4, 0.7].map((x, i) => ({ x, y: x / 2, knot: i / 4, weight: 1 }));
		page.shape(6).setGeometryPoints(0, nurbs.id, controls);
		page.shape(9).setGeometryFlags(0, { noFill: true });
		page.shape(9).setGeometryFlags(0, { noShow: true });
		expect(saved(doc, 0, 5).geometrySections[0]!.rows.at(-1)).toEqual({ ...polyline, points });
		expect(saved(doc, 0, 6).geometrySections[0]!.rows.at(-1)).toEqual({ ...nurbs, points: controls });
		expect(saved(doc, 0, 9).geometrySections[0]).toMatchObject({
			noFill: true,
			noLine: false,
			noShow: true,
		});
	});

	it('gives a master instance geometry of its own', () => {
		const doc = open();
		// Away from the connector on this page, which would have to go around it.
		const instance = doc.page(4).shape(2).duplicate({ x: 0, y: -4 });
		const master = instance.geometrySections;
		expect(master).toEqual([]);
		instance.addGeometryRow(0, { kind: 'lineTo', x: 1.5, y: 0.25 }, 2);
		expect(withoutIds(saved(doc, 4, instance.id), 0)).toEqual([
			{ kind: 'moveTo', x: 0, y: 0 },
			{ kind: 'lineTo', x: 2, y: 0 },
			{ kind: 'lineTo', x: 1.5, y: 0.25 },
			{ kind: 'lineTo', x: 2, y: 1 },
			{ kind: 'lineTo', x: 0, y: 1 },
			{ kind: 'lineTo', x: 0, y: 0 },
		]);
		instance.transform = { ...instance.transform!, width: 4 };
		expect(withoutIds(instance, 0).map(({ x }: any) => x)).toEqual([0, 4, 3, 4, 0, 0]);
	});

	it('refuses paths and references that would break', () => {
		const doc = open();
		const box = doc.page(0).shape(2);
		const [move, line] = box.geometrySections[0]!.rows;
		expectRefusal(doc, 'invalid-geometry-path', () => box.deleteGeometryRow(0, move!.id));
		expectRefusal(doc, 'missing-geometry-row', () => box.deleteGeometryRow(0, 99));
		expectRefusal(doc, 'missing-geometry-section', () => box.deleteGeometrySection(3));
		expectRefusal(doc, 'missing-geometry-row', () =>
			box.addGeometryRow(0, { kind: 'lineTo', x: 1, y: 1 }, 9),
		);
		expectRefusal(doc, 'invalid-geometry-path', () =>
			box.addGeometryRow(0, { kind: 'lineTo', x: 1, y: 1 }, 0),
		);
		expectRefusal(doc, 'invalid-geometry-path', () =>
			box.addGeometryRow(0, { kind: 'splineKnot', x: 1, y: 1, knot: 1 }, 1),
		);
		expectRefusal(doc, 'invalid-geometry', () =>
			box.addGeometryRow(0, { kind: 'lineTo', x: NaN, y: 1 }),
		);
		expectRefusal(doc, 'invalid-geometry-path', () => box.addGeometrySection([]));
		expectRefusal(doc, 'missing-point-list', () => box.setGeometryPoints(0, line!.id, []));
		expectRefusal(doc, 'glued-connector', () =>
			doc.page(4).shape(3).addGeometrySection(EVERY_ROW),
		);
	});
});
