import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument, type VsdPage } from '../src/index.js';
import { sideOfVsdDirection, vsdPointBend, vsdPointRoute, type VsdGluedPoint } from '../src/vsd-route-points.js';

const fixture = (name: string): Buffer => readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url));
type Path = readonly (readonly [number, number])[];
/** Kind, place, size, angle in degrees, and the point with its direction. */
type Shape = readonly [string, number, number, number, number, number, readonly number[] | null];

/** Box around a shape that is turned by quarters, and the point that a connector is glued to. */
function endOf([, x, y, width, height, angle, point]: Shape): Pick<VsdGluedPoint, 'box'> & Partial<VsdGluedPoint> {
	const [cos, sin] = [Math.cos, Math.sin].map((f) => Math.round(f((angle * Math.PI) / 180))) as [number, number];
	const turn = (dx: number, dy: number) => ({ x: cos * dx - sin * dy, y: sin * dx + cos * dy });
	const [w, h] = cos ? [width, height] : [height, width];
	const box = { left: x - w / 2, right: x + w / 2, bottom: y - h / 2, top: y + h / 2 };
	if (!point) return { box };
	const [across, up, dx, dy] = point as [number, number, number?, number?];
	const from = turn((across - 0.5) * width, (up - 0.5) * height);
	const at = { x: x + from.x, y: y + from.y };
	const gaps = { L: at.x - box.left, R: box.right - at.x, B: at.y - box.bottom, T: box.top - at.y };
	const side = dx || dy ? sideOfVsdDirection(turn(dx!, dy!)) : (['L', 'R', 'B', 'T'] as const).find((item) => Math.abs(gaps[item]) < 1e-6);
	return { box, point: at, ...(side ? { side } : {}) };
}

function expectPath(actual: Path, expected: Path, name: string): void {
	expect(actual, name).toHaveLength(expected.length);
	actual.flat().forEach((value, i) => expect(value, name).toBeCloseTo(expected.flat()[i]!, 3));
}

function drawn(page: VsdPage, id: number): Path {
	const { pinX, pinY, localPinX, localPinY } = page.shape(id).transform!;
	return page.shape(id).geometrySections[0]!.rows.map((row: any) => [row.x + pinX - localPinX, row.y + pinY - localPinY]);
}

describe('VSD connectors at points inside shapes and at points with a direction', () => {
	it('take the paths that Visio 16 drew after the rules had been found', () => {
		const samples = JSON.parse(fixture('glued-points.json').toString()) as [Shape, Shape, number, string][];
		const known = { inside: 0, directed: 0, whole: 0 };
		for (const [a, b, , text] of samples) {
			const directed = [a, b].filter(({ 6: point }) => point?.[2] || point?.[3]);
			// Between two sides the last digits decide.
			if (directed.some(({ 6: point }) => Math.abs(point![2]!) === Math.abs(point![3]!))) continue;
			const [from, to] = [endOf(a), endOf(b)];
			const route = !from.point ? vsdPointBend(to as VsdGluedPoint, from.box)?.reverse()
				: to.point ? vsdPointRoute(from as VsdGluedPoint, to as VsdGluedPoint) : vsdPointBend(from as VsdGluedPoint, to.box);
			if (!route) continue;
			known[!from.point || !to.point ? 'whole' : directed.length ? 'directed' : 'inside']++;
			expectPath(route.map(({ x, y }) => [x, y]), text.split(' ').map((item) => item.split(',').map(Number) as [number, number]), JSON.stringify([a, b]));
		}
		expect(known).toEqual({ inside: 111, directed: 123, whole: 13 });
	});

	it('are led again as in Visio 16 when a shape is moved', { timeout: 60_000 }, () => {
		const moves = JSON.parse(fixture('native-glued-points.json').toString()) as [[number, number], Path, Path][];
		const doc = new VsdDocument(new Uint8Array(fixture('native-glued-points.vsd')));
		expect(doc.pages).toHaveLength(moves.length);
		const written = doc.pages.flatMap((page, i) => {
			const [[pinX, pinY], before, after] = moves[i]!;
			const { connectorId } = page.connections[0]!;
			expectPath(drawn(page, connectorId), before, `page ${i}`);
			const shape = page.shapes.filter(({ id }) => id !== connectorId)[1]!;
			try {
				shape.transform = { ...shape.transform!, pinX, pinY };
			} catch (error) {
				expect(String(error)).toContain('glued-connector');
				return [];
			}
			expectPath(drawn(page, connectorId), after, `page ${i} moved`);
			return [i];
		});
		expect(written).toHaveLength(46);
		const again = new VsdDocument(doc.getBytes());
		for (const i of written) {
			const page = again.pages[i]!;
			expectPath(drawn(page, page.connections[0]!.connectorId), moves[i]![2], `page ${i} reopened`);
		}
	});

	it('are left on the side that a direction leads away from', () => {
		expect(sideOfVsdDirection({ x: 0, y: -1 })).toBe('T');
		expect(sideOfVsdDirection({ x: 0.4, y: 0.1 })).toBe('L');
		expect(sideOfVsdDirection({ x: -0.5, y: 0.5 })).toBeUndefined();
	});
});
