import { describe, expect, it } from 'vitest';

import { convexOutline, sharedArea, type ClipPoint } from '../src/utils/clip-figures.js';

/** Every `step`-th corner of a regular form with `count` corners. */
const star = (count: number, step: number, round = (value: number): number => value): ClipPoint[] =>
	Array.from({ length: count }, (_, i) => ({ x: round(Math.cos((i * step * 2 * Math.PI) / count) * 100), y: round(Math.sin((i * step * 2 * Math.PI) / count) * 100) }));
const areaOf = (points: readonly ClipPoint[]): number => Math.abs(points.reduce((sum, { x, y }, i) => sum + x * points[(i + 1) % points.length]!.y - points[(i + 1) % points.length]!.x * y, 0) / 2);

describe('convexOutline', () => {
	it('knows convex forms in both directions, with places in whole numbers and twice the same place', () => {
		for (const count of [3, 4, 7, 60]) {
			expect(convexOutline(star(count, 1))).toHaveLength(count);
			expect(convexOutline(star(count, count - 1))).toHaveLength(count);
		}
		expect(convexOutline(star(200, 1, Math.round))).toBeDefined();
		const square = star(4, 1);
		expect(convexOutline([...square, square[0]!])).toHaveLength(4);
	});
	it('does not take a star that crosses itself for its hull', () => {
		for (const [count, step] of [[5, 2], [7, 2], [7, 3], [8, 3], [9, 2]] as const) expect(convexOutline(star(count, step)), `${count}/${step}`).toBeUndefined();
	});
});

describe('sharedArea', () => {
	it('cuts one form out of another, and refuses two stars', () => {
		const square = [{ x: 0, y: 0 }, { x: 200, y: 0 }, { x: 200, y: 200 }, { x: 0, y: 200 }];
		const form = (points: readonly ClipPoint[]) => ({ figures: [points], winding: true });
		const quarter = sharedArea(form(star(4, 1)), form(square))!;
		expect(quarter.figures.reduce((sum, points) => sum + areaOf(points), 0)).toBeCloseTo(5000, 6);
		expect(sharedArea(form(star(7, 2)), form(star(5, 2)))).toBeUndefined();
	});
});
