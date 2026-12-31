import { describe, expect, it } from 'vitest';
import { vsdPointToShape } from '../src/vsd-route-points.js';

const box = (x: number, y: number, width: number, height: number) => ({ left: x - width / 2, right: x + width / 2, bottom: y - height / 2, top: y + height / 2 });

// Compared with what Visio 16 draws.
describe('Visio connectors from a connection point to a close shape', () => {
	it('refuses a line out of the inside of the other shape that has less room than Visio gives it', () => {
		const own = box(8, 8, 0.75, 2.125);
		const from = { box: own, point: { x: 8, y: own.top }, side: 'T' as const };
		// Visio goes up to 9.25, back to the left and down to the side.
		expect(vsdPointToShape(from, box(7.875, 8.625, 2, 1), true)).toBeUndefined();
		expect(vsdPointToShape(from, box(7.875, 8.625, 2, 1), false)).toBeUndefined();
	});

	it('refuses oblique shapes that are equally close beside and above each other', () => {
		const from = { box: box(7, 12, 1, 0.75), point: { x: 7, y: 12.375 }, side: 'T' as const };
		// Visio ends this one at the left of the shape, not at its top.
		expect(vsdPointToShape(from, box(8.75, 10.75, 2, 1.25), false)).toBeUndefined();
	});
});
