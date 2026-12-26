import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdPage } from '../src/index.js';
import { vsdPointRoute, type VsdSide, type VsdSidePoint } from '../src/vsd-route-points.js';

const fixture = (name: string): Buffer => readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url));
type Path = readonly (readonly [number, number])[];

/** A rectangle `x,y,width,height` with a point in the middle of one side. */
function sidePoint(shape: string, side: VsdSide): VsdSidePoint {
	const [x, y, width, height] = shape.split(',').map(Number) as [number, number, number, number];
	const box = { left: x - width / 2, right: x + width / 2, bottom: y - height / 2, top: y + height / 2 };
	const point = {
		x: side === 'L' ? box.left : side === 'R' ? box.right : x,
		y: side === 'B' ? box.bottom : side === 'T' ? box.top : y,
	};
	return { box, point, side };
}

function drawn(page: VsdPage, id: number): Path {
	const { pinX, pinY, localPinX, localPinY } = page.shape(id).transform!;
	return page.shape(id).geometrySections[0]!.rows.map((row: any) => [row.x + pinX - localPinX, row.y + pinY - localPinY]);
}

function expectPath(actual: Path, expected: Path, name: string): void {
	expect(actual, name).toHaveLength(expected.length);
	actual.flat().forEach((value, i) => expect(value, name).toBeCloseTo(expected.flat()[i]!, 3));
}

describe('VSD connectors between connection points', () => {
	it('takes the paths that Visio 16 drew after the rules had been found', () => {
		const samples = JSON.parse(fixture('point-routes.json').toString()) as [number, string, string, string, string][];
		const sides = new Set<string>();
		let known = 0;
		for (const [, from, to, pair, path] of samples) {
			const route = vsdPointRoute(sidePoint(from, pair[0] as VsdSide), sidePoint(to, pair[1] as VsdSide));
			if (!route) continue;
			known++;
			sides.add(pair);
			expectPath(route.map(({ x, y }) => [x, y]), path.split(' ').map((item) => item.split(',').map(Number) as [number, number]), `${pair} ${from} ${to}`);
		}
		expect(sides.size).toBe(16);
		expect(known).toBeGreaterThan(samples.length * 0.98);
	});

	it('leads them again as Visio 16 does when a shape is moved', { timeout: 30_000 }, () => {
		const moves = JSON.parse(fixture('native-point-routes.json').toString()) as [[number, number], Path, Path][];
		const doc = new VsdDocument(new Uint8Array(fixture('native-point-routes.vsd')));
		expect(doc.pages).toHaveLength(moves.length);
		doc.pages.forEach((page, i) => {
			const [[pinX, pinY], before, after] = moves[i]!;
			const [{ connectorId }, { shapeId }] = page.connections as [any, any];
			expectPath(drawn(page, connectorId), before, `page ${i}`);
			const shape = page.shape(shapeId);
			shape.transform = { ...shape.transform!, pinX, pinY };
			expectPath(drawn(page, connectorId), after, `page ${i} moved`);
		});
		const again = new VsdDocument(doc.getBytes());
		again.pages.forEach((page, i) => expectPath(drawn(page, (page.connections[0] as any).connectorId), moves[i]![2], `page ${i} reopened`));
	});

	it('refuses shapes that lie too close for a known path', () => {
		expect(vsdPointRoute(sidePoint('10,10,1,1', 'T'), sidePoint('11.2,10,1,1', 'T'))).toBeUndefined();
	});
});
