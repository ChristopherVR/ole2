import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { hasJumpRoom, readVsdJumpRule, vsdJumps, vsdPathsConflict } from '../src/vsd-line-jumps.js';

type Case = readonly [cells: Readonly<Record<string, string>>, ends: readonly (readonly number[])[], paths: readonly string[]];
const CASES = JSON.parse(readFileSync(new URL('./fixtures/vsd/near-jumps.json', import.meta.url), 'utf8')) as Case[];
const USUAL: Readonly<Record<string, number>> = {
	LineJumpCode: 1, LineJumpStyle: 0, LineToLineX: 0.125, LineToLineY: 0.125,
	LineJumpFactorX: 2 / 3, LineJumpFactorY: 2 / 3, PageLineJumpDirX: 0, PageLineJumpDirY: 0,
};

/** Corners of a drawn line, and its jumps with their middles and half their widths. */
function read(text: string) {
	const points = text.split(' ').map((item) => {
		const [x, y] = item.replace('~', '').split(',').map(Number);
		return { x: x!, y: y!, isJump: item.endsWith('~') };
	});
	return {
		path: points.filter(({ isJump }, i) => !isJump && !points[i + 1]?.isJump).map(({ x, y }) => ({ x, y })),
		jumps: points.flatMap((to, i) => {
			const from = points[i - 1]!;
			return to.isJump ? [{ x: (from.x + to.x) / 2, y: (from.y + to.y) / 2, reach: Math.hypot(to.x - from.x, to.y - from.y) / 2 }] : [];
		}),
	};
}

describe('VSD line jumps near corners and near each other', () => {
	it('go or become one as in Visio 16, or are not known', () => {
		const counts = { right: 0, unknown: 0, joined: 0 };
		CASES.forEach(([cells, , paths], number) => {
			const rule = readVsdJumpRule((name) => (cells[name] === undefined ? USUAL[name]! : Number(cells[name])))!;
			const lines = paths.map(read);
			const results = lines.map(({ path }, i) => {
				const others = lines.filter((_, k) => (rule.over === 'last' ? k < i : k !== i)).map((line) => ({ path: line.path, inFront: false }));
				const jumps = vsdJumps(path, others, rule);
				return { jumps, isKnown: hasJumpRoom(jumps) && !others.some((other) => vsdPathsConflict(path, other.path, rule)) };
			});
			if (results.some(({ isKnown }) => !isKnown)) {
				counts.unknown++;
				return;
			}
			results.forEach(({ jumps }, i) => {
				expect(jumps, `page ${number}, line ${i}`).toHaveLength(lines[i]!.jumps.length);
				for (const jump of jumps) {
					const isDrawn = lines[i]!.jumps.some(({ x, y, reach }) =>
						Math.abs(x - jump.x) < 2e-4 && Math.abs(y - jump.y) < 2e-4 && Math.abs(reach - jump.reach) < 2e-4);
					expect(isDrawn, `page ${number}, line ${i}`).toBe(true);
				}
				counts.joined += jumps.filter(({ upright, reach }) => reach > (upright ? rule.upright : rule.level).reach + 1e-6).length;
			});
			counts.right++;
		});
		expect(counts).toEqual({ right: 97, unknown: 3, joined: 24 });
	});
});
