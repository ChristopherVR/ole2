import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument } from '../src/index.js';

type VsdPage = VsdDocument['pages'][number];
type Box = [number, number, number, number];
interface Case {
	readonly c: Record<string, string>;
	readonly s: readonly Box[];
	readonly o: readonly number[];
	readonly l: readonly [number | number[], number | number[]][];
	readonly op: readonly ['move' | 'size', number, number, number] | readonly ['obj', number, number] | readonly ['del', number];
}

const fixture = (name: string) => readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url));
const CASES = JSON.parse(fixture('native-led-anew-list.json').toString()) as Case[];
const PATHS = JSON.parse(fixture('native-led-anew.json').toString()) as [string[], string[]][];

/** Rows of a connector on the page, line jumps included. */
function drawn(page: VsdPage, id: number): number[][] {
	const shape = page.shape(id);
	const { pinX, pinY, localPinX, localPinY } = shape.transform!;
	return shape.geometrySections[0]!.rows.flatMap((row) =>
		'x' in row ? [[pinX - localPinX + row.x, pinY - localPinY + row.y]] : []);
}

function isPath(path: readonly number[][], text: string): boolean {
	const points = text.split(' ').map((item) => item.replace('a', '').split(',').map(Number));
	return points.length === path.length &&
		path.every((point, i) => point.every((value, k) => Math.abs(value - points[i]![k]!) < 0.0006));
}

/** Kind of a page, to count by. */
const kindOf = ({ c, l, op }: Case): string =>
	op[0] === 'obj' ? 'ObjType' : op[0] !== 'move' ? 'resized or deleted' : l.some((ends) => ends.some(Array.isArray)) ? 'free end' : Object.keys(c).length ? 'spacing' : 'usual';

function edit(page: VsdPage, ids: readonly number[], { op }: Case): void {
	const shape = page.shape(ids[op[1]]!);
	if (op[0] === 'del') shape.delete();
	else if (op[0] === 'size') shape.transform = { ...shape.transform!, width: op[2], height: op[3] };
	else if (op[0] === 'move') shape.transform = { ...shape.transform!, pinX: op[2], pinY: op[3] };
	else shape.setFormula('ObjType', String(op[2]));
}

describe('VSD connectors that Visio leads anew', () => {
	it('get the paths of Visio 16 in its own drawing, or the edit is refused', { timeout: 60_000 }, () => {
		const doc = new VsdDocument(new Uint8Array(fixture('native-led-anew.vsd')));
		expect(doc.pages).toHaveLength(CASES.length);
		const counts: Record<string, number> = {};
		doc.pages.forEach((page, i) => {
			const shapes = page.shapes.filter(({ endpoints }) => !endpoints).map(({ id }) => id);
			const lines = page.shapes.filter(({ endpoints }) => endpoints).map(({ id }) => id);
			const [before, after] = PATHS[i]!;
			lines.forEach((id, k) => expect(isPath(drawn(page, id), before[k]!), `page ${i} as read`).toBe(true));
			let result = 'refused';
			try {
				edit(page, shapes, CASES[i]!);
				result = before.join() === after.join() ? 'stays' : 'changes';
			} catch (error) {
				expect(String(error)).toMatch(/glued-connector|obstructed-connector/);
			}
			if (result !== 'refused') {
				lines.forEach((id, k) =>
					expect(isPath(drawn(page, id), after[k]!), `page ${i}, ${JSON.stringify(CASES[i])}: ${JSON.stringify(drawn(page, id))} for ${after[k]}`).toBe(true));
			}
			const key = `${kindOf(CASES[i]!)}: ${result}`;
			counts[key] = (counts[key] ?? 0) + 1;
		});
		expect(counts).toEqual({
			'spacing: changes': 6, 'spacing: stays': 11, 'spacing: refused': 9,
			'usual: changes': 3, 'usual: refused': 9,
			'free end: changes': 4, 'free end: stays': 13, 'free end: refused': 9,
			'ObjType: changes': 1, 'ObjType: stays': 8, 'ObjType: refused': 2,
			'resized or deleted: changes': 5, 'resized or deleted: stays': 4, 'resized or deleted: refused': 1,
		});
	});
});
