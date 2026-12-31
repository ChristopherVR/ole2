import { describe, expect, it } from 'vitest';
import { createVsd } from '../src/index.js';

/** Visio 16 leads only lines whose cell `ObjType` is 2 around shapes; 36 lines were measured, with none, one and
 * two glued ends and with a shape that connectors avoid and one that they do not. */
describe('type of a line', () => {
	const draw = (type: number) => {
		const drawing = createVsd();
		const page = drawing.pages[0]!;
		const box = (pinX: number, pinY: number) => page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 });
		const [left, right, other] = [box(1.5, 4.5), box(7.5, 4.5), box(4.5, 8.5)] as const;
		other.setFormula('ObjType', '1');
		const line = page.addConnector(left.id, right.id);
		line.setFormula('ObjType', String(type));
		const rows = () => {
			const { endpoints, geometrySections } = page.shape(line.id);
			return { endpoints, rows: geometrySections[0]!.rows.map(({ x, y }) => [x, y]) };
		};
		return { left, other, rows };
	};

	it.each([0, 1])('leaves a line of type %i alone when a shape comes in its way', (type) => {
		const { other, rows } = draw(type);
		const before = rows();
		other.transform = { ...other.transform!, pinY: 4.6 };
		expect(rows()).toEqual(before);
	});

	it('leads a line of type 2 around it', () => {
		const { other, rows } = draw(2);
		other.transform = { ...other.transform!, pinY: 4.6 };
		const { beginY, endY } = rows().endpoints!;
		expect(beginY).toBeCloseTo(4.05, 9);
		expect(endY).toBeCloseTo(4.05, 9);
	});

	it.each([0, 1])('refuses to move the shape of a line of type %i', (type) => {
		const { left } = draw(type);
		expect(() => { left.transform = { ...left.transform!, pinY: 6 }; }).toThrow('glued-connector');
		expect(left.transform!.pinY).toBe(4.5);
	});
});
