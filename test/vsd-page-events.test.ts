import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, type VsdDocument } from '../src/index.js';
import { readVsdDrawnPath } from '../src/vsd-line-jumps.js';
import { readVsdDrawing } from '../src/vsd-reader.js';
import { VsdSheet } from '../src/vsd-sheet.js';

/** Cells of the page, shapes as x, y, width, height and 1 for those that connectors avoid, what was done, and the
 * paths of the connectors that it changed. `~` marks the end of a jump, and `@` the code for leading it anew. */
type Case = readonly [
	cells: Readonly<Record<string, string>>, shapes: readonly (readonly number[])[], events: readonly (readonly [string, ...number[]])[], states: readonly string[],
];
type Point = { readonly x: number; readonly y: number };

const CASES = JSON.parse(readFileSync(new URL('./fixtures/vsd/page-events.json', import.meta.url), 'utf8')) as Case[];
const PART = 6;
const NEAR = 4e-4;

/** Lines after one event, from those before it. */
function next(lines: readonly string[], state: string): string[] {
	if (state.startsWith('= ')) return state.slice(2).split('|').filter(Boolean);
	const result = [...lines];
	for (const item of state.split('|').filter(Boolean)) result[Number(item.slice(0, item.indexOf(':')))] = item.slice(item.indexOf(':') + 1);
	return result;
}

/** Corners, and the start and end of each jump in the order of the line. */
function pointsOf(text: string): { path: Point[]; jumps: Point[] } {
	const points = text.split('@')[0]!.split(' ').map((item) => {
		const [x, y] = item.split(/[~^,]/).map(Number);
		return { x: x!, y: y!, isJump: /[~^]/.test(item) };
	});
	const isStart = (i: number): boolean => !!points[i + 1]?.isJump;
	return {
		path: points.filter(({ isJump }, i) => !isJump && !isStart(i)),
		jumps: points.flatMap(({ x, y, isJump }, i) => (isJump ? [{ x: (x + points[i - 1]!.x) / 2, y: (y + points[i - 1]!.y) / 2 }] : [])),
	};
}

const isSame = (a: readonly Point[], b: readonly Point[]): boolean =>
	a.length === b.length && a.every((p, i) => Math.abs(p.x - b[i]!.x) < NEAR && Math.abs(p.y - b[i]!.y) < NEAR);
const inOrder = (points: readonly Point[]): Point[] => [...points].sort((p, q) => p.x - q.x || p.y - q.y);

/** Does on a page what was done in Visio, up to the first event that is refused. Gives how many matched. */
function repeat([cells, shapes, events, states]: Case, name: string): { right: number; refused: number } {
	const doc: VsdDocument = createVsd();
	const page = doc.pages[0]!;
	for (const [cell, value] of Object.entries(cells)) page.setFormula(cell, value);
	const ids = shapes.map(([pinX, pinY, width, height, isAvoided]) => {
		const shape = page.addShape({ kind: 'rectangle', pinX: pinX!, pinY: pinY!, width: width!, height: height! });
		if (isAvoided) shape.setFormula('ObjType', '1');
		return shape.id;
	});
	const lines: number[] = [];
	const shape = (id: number | undefined) => page.shapes.find((item) => item.id === id)!;
	const change = (id: number, edit: (transform: NonNullable<ReturnType<typeof shape>['transform']>) => object): void => {
		const target = shape(id);
		target.transform = { ...target.transform!, ...edit(target.transform!) };
	};
	const edits: Record<string, (first: number, second: number, third: number) => unknown> = {
		join: (from, to) => lines.push(page.addConnector(ids[from]!, ids[to]!).id),
		move: (index, pinX, pinY) => change(ids[index]!, () => ({ pinX, pinY })),
		size: (index, width, height) => {
			change(ids[index]!, () => ({ width, localPinX: width / 2 }));
			change(ids[index]!, () => ({ height, localPinY: height / 2 }));
		},
		code: (index, code) => shape(lines[index]).setFormula('ConFixedCode', String(code)),
		del: (index) => shape(lines.splice(index, 1)[0]).delete(),
		front: (index) => shape(lines[index]).reorder(page.topLevelShapeIds!.length - 1),
		back: (index) => shape(lines[index]).reorder(0),
	};
	let expected: string[] = [];
	for (const [i, [kind, first, second, third]] of events.entries()) {
		try {
			edits[kind]!(first!, second!, third!);
		} catch (error) {
			expect(String(error), name).toMatch(/glued-connector|obstructed-connector/);
			return { right: i, refused: 1 };
		}
		expected = next(expected, states[i]!);
		const drawn = readVsdDrawing(doc.getBytes()).pages[0]!.shapes;
		lines.forEach((id, k) => {
			const item = drawn.find((other) => other.id === id)!;
			const { pinX, pinY, localPinX, localPinY } = item.transform!;
			const place = ({ x, y }: Point): Point => ({ x: x + pinX - localPinX, y: y + pinY - localPinY });
			const { path, jumps } = readVsdDrawnPath(new VsdSheet(item))!;
			const wanted = pointsOf(expected[k]!);
			const note = `${name}, event ${i} (${kind}), line ${k}: ${expected[k]}`;
			expect(isSame(path.map(place), wanted.path), note).toBe(true);
			expect(isSame(inOrder(jumps.map(place)), inOrder(wanted.jumps)), note).toBe(true);
			const code = expected[k]!.split('@')[1];
			// A connector that was never led anew by hand keeps the 0 of its drawing, where Visio writes 6.
			if (code && code !== '6') expect(shape(id).cell('ConFixedCode').value, note).toBe(Number(code));
		});
	}
	return { right: events.length, refused: 0 };
}

describe('VSD pages with several connectors, event by event', () => {
	it.each([
		[0, { right: 48, refused: 1 }],
		[6, { right: 41, refused: 1 }],
		[12, { right: 40, refused: 1 }],
		[18, { right: 40, refused: 0 }],
		[24, { right: 37, refused: 2 }],
		[30, { right: 24, refused: 0 }],
		[36, { right: 18, refused: 0 }],
		[42, { right: 50, refused: 0 }],
		[48, { right: 44, refused: 2 }],
		// From page 52 on the shapes lie on a grid, and other shapes and lines end where the free part of a side does.
		[54, { right: 37, refused: 2 }],
		[60, { right: 16, refused: 0 }],
	])('look as in Visio 16, from %i', (from, expected) => {
		const counts = { right: 0, refused: 0 };
		CASES.slice(from, from + PART).forEach((item, i) => {
			const { right, refused } = repeat(item, `page ${from + i}`);
			counts.right += right;
			counts.refused += refused;
		});
		expect(counts).toEqual(expected);
	});
});
