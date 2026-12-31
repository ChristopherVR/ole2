import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, type VsdDocument } from '../src/index.js';

type Box = readonly [number, number, number, number];
type Point = readonly [number, number];
type Case = readonly [string, Box, Box, Box, Point, string, string];
type Shape = VsdDocument['pages'][number]['shapes'][number];

const CASES = JSON.parse(
	readFileSync(new URL('./fixtures/vsd/passing-shapes.json', import.meta.url), 'utf8'),
) as Case[];

/** Corners of a connector on the page, without its line jumps. */
function pathOf(shape: Shape): Point[] {
	const { pinX, pinY, localPinX, localPinY } = shape.transform!;
	const points = shape.geometrySections[0]!.rows.flatMap((row): Point[] =>
		'x' in row ? [[pinX - localPinX + row.x, pinY - localPinY + row.y]] : []);
	const same = (a: Point, b: Point, c: Point, at: 0 | 1): boolean =>
		Math.abs(a[at] - b[at]) < 1e-5 && Math.abs(b[at] - c[at]) < 1e-5;
	return points.filter((point, i) => {
		const [before, after] = [points[i - 1], points[i + 1]];
		return !before || !after || !(same(before, point, after, 0) || same(before, point, after, 1));
	});
}

const isPath = (path: readonly Point[], text: string): boolean => {
	const points = text.split(' ').map((item) => item.split(',').map(Number));
	return points.length === path.length && path.every((point, i) => point.every((value, k) => Math.abs(value - points[i]![k]!) < 0.001));
};

/** Do what Visio did, and say how the path of the connector came out. */
function repeat([kind, one, two, three, [x, y], before, after]: Case): string {
	const doc = createVsd({ width: 20, height: 20 });
	const page = doc.pages[0]!;
	const add = ([pinX, pinY, width, height]: Box, form: 'rectangle' | 'ellipse' = 'rectangle'): Shape =>
		page.addShape({ kind: form, pinX, pinY, width, height });
	const [a, b] = [add(one), add(two)];
	let third: Shape | undefined;
	let line: Shape;
	try {
		if (kind !== 'instance') {
			third = add(three, kind === 'ellipse' ? kind : 'rectangle');
			if (kind === 'turned') third.transform = { ...third.transform!, angle: Math.PI / 2 };
			if (kind === 'joined') page.addConnector(third.id, add([17, 10, 1, 1]).id);
			else if (kind === 'shared') page.addConnector(third.id, a.id);
			else if (kind !== 'join' && kind !== 'plain') third.setFormula('ObjType', '1');
		}
		line = page.addConnector(a.id, b.id);
	} catch {
		return 'no start';
	}
	if (!isPath(pathOf(line), before)) return 'other start';
	try {
		if (kind === 'instance') {
			const master = doc.addMaster('Avoided');
			master.addShape({ kind: 'rectangle', pinX: 0.5, pinY: 0.5, width: 1, height: 1 }).setFormula('ObjType', '1');
			page.addMasterInstance(master.id, { x, y });
		} else if (kind === 'delete') third!.delete();
		else if (kind === 'copy') third!.duplicate();
		else if (kind === 'wider') third!.transform = { ...third!.transform!, width: three[2] * 2 };
		else if (kind === 'join') page.addConnector(third!.id, add([17, 10, 1, 1]).id);
		else third!.transform = { ...third!.transform!, pinX: x, pinY: y };
	} catch (error) {
		expect(String(error)).toMatch(/glued-connector|obstructed-connector/);
		return 'refused';
	}
	const result = isPath(pathOf(line), after) ? 'as Visio' : 'other';
	return `${result}, ${before === after ? 'stays' : 'changes'}`;
}

describe('VSD connectors that a shape comes near or leaves', () => {
	it('change where Visio changes them, and stay where it does not', () => {
		const counts: Record<string, number> = {};
		for (const item of CASES) {
			const result = repeat(item);
			counts[result] = (counts[result] ?? 0) + 1;
		}
		// No case may come out as `other`. Those without a start are drawn by Visio in a way that is refused here.
		expect(counts).toEqual({ 'as Visio, stays': 166, 'as Visio, changes': 48, refused: 60, 'no start': 36 });
	}, 180_000);
});
