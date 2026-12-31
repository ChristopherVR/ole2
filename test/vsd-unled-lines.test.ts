import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument } from '../src/index.js';

type VsdPage = VsdDocument['pages'][number];
interface Case {
	/** Value of `ObjType` of the connectors; without it Visio leads them. */
	readonly t?: number;
	readonly op: readonly ['move' | 'size', number, number, number];
}

const fixture = (name: string) => readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url));
const CASES = JSON.parse(fixture('native-unled-lines-list.json').toString()) as Case[];
const PATHS = JSON.parse(fixture('native-unled-lines.json').toString()) as [string[], string[]][];

function drawn(page: VsdPage, id: number): string {
	const shape = page.shape(id);
	const { pinX, pinY, localPinX, localPinY } = shape.transform!;
	return shape.geometrySections[0]!.rows.flatMap((row) =>
		'x' in row ? [`${pinX - localPinX + row.x},${pinY - localPinY + row.y}`] : []).join(' ');
}

function expectPath(actual: string, expected: string, label: string): void {
	const [a, b] = [actual, expected].map((text) => text.split(/[ ,]/).map(Number)) as [number[], number[]];
	expect(a.length, label).toBe(b.length);
	a.forEach((value, i) => expect(Math.abs(value - b[i]!), label).toBeLessThan(1e-4));
}

describe('VSD lines that Visio does not lead, and lines nearly without width or height', () => {
	it('go where Visio 16 puts them when a shape moves or changes its size, or the edit is refused', { timeout: 60_000 }, () => {
		const doc = new VsdDocument(new Uint8Array(fixture('native-unled-lines.vsd')));
		const counts: Record<string, number> = {};
		doc.pages.forEach((page, i) => {
			const { t, op } = CASES[i]!;
			const shapes = page.shapes.filter(({ endpoints }) => !endpoints).map(({ id }) => id);
			const lines = page.shapes.filter(({ endpoints }) => endpoints).map(({ id }) => id);
			const [before, after] = PATHS[i]!;
			lines.forEach((id, k) => expectPath(drawn(page, id), before[k]!, `page ${i} as read`));
			const shape = page.shape(shapes[op[1]]!);
			let result = 'written';
			try {
				shape.transform = { ...shape.transform!, ...(op[0] === 'size' ? { width: op[2], height: op[3] } : { pinX: op[2], pinY: op[3] }) };
			} catch (error) {
				expect(String(error)).toMatch(/glued-connector|obstructed-connector|unsupported-dependent-cell/);
				result = 'refused';
			}
			lines.forEach((id, k) => expectPath(drawn(page, id), (result === 'written' ? after : before)[k]!, `page ${i}, ${JSON.stringify(op)}`));
			const key = `${t === undefined ? 'thin' : 'not led'}: ${result}`;
			counts[key] = (counts[key] ?? 0) + 1;
		});
		expect(counts).toEqual({ 'thin: written': 12, 'not led: written': 68, 'not led: refused': 22 });
	});
});
