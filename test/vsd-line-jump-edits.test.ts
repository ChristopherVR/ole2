import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, parseVsd, type VsdDocument } from '../src/index.js';
import { editVsdSheets } from '../src/vsd-shape-edit.js';

type Pair = readonly [number, number];
type Change = readonly [string, number, ...number[]];
type Case = readonly [
	cells: readonly number[], squares: readonly Pair[], pairs: readonly Pair[], changes: readonly Change[], results: readonly (readonly string[])[],
];
type Page = VsdDocument['pages'][number];
type Shape = Page['shapes'][number];

const CASES = JSON.parse(
	readFileSync(new URL('./fixtures/vsd/line-jump-edits.json', import.meta.url), 'utf8'),
) as Record<'drawn' | 'opened', Case[]>;
const CELLS = ['LineJumpCode', 'LineJumpStyle', 'LineJumpFactorX', 'LineJumpFactorY', 'PageLineJumpDirX', 'PageLineJumpDirY'];

/** Rows of a connector on the page, as the fixture has them. */
function rowsOf(shape: Shape): string {
	const { pinX, pinY, localPinX, localPinY } = shape.transform!;
	return shape.geometrySections[0]!.rows.flatMap((row, i) => {
		if (!('x' in row)) return [];
		const at = `${pinX - localPinX + row.x},${pinY - localPinY + row.y}`;
		if (row.kind === 'arcTo') return [`a${at},${row.bow}`];
		if (row.kind === 'polylineTo') return [`p${at},POLYLINE(0,0,${row.points.map(({ x, y }) => `${x},${y}`).join()})`];
		return [row.kind === 'moveTo' && i > 1 ? `m${at}` : at];
	}).join(' ');
}

function isSame(actual: string, expected: string): boolean {
	const number = /-?\d+(?:\.\d+)?(?:[eE]-?\d+)?/g;
	const [a, b] = [actual, expected].map((text) => text.match(number)?.map(Number) ?? []) as [number[], number[]];
	return actual.replace(number, '#') === expected.replace(number, '#') && a.every((value, i) => Math.abs(value - b[i]!) < 0.0005);
}

/** Do what was done in Visio, up to the first change that is refused. Gives how far that went. */
function repeat([cells, places, pairs, changes, results]: Case, isOpened: boolean, name: string): 'all' | 'some' | 'none' {
	const doc = createVsd({ width: 20, height: 20 });
	let page: Page = doc.pages[0]!;
	CELLS.forEach((cell, i) => page.setFormula(cell, String(cells[i])));
	const squares = places.map(([pinX, pinY]) => page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }).id);
	const lines: number[] = [];
	const shape = (id: number): Shape | undefined => page.shapes.find((item) => item.id === id);
	const check = (stage: number): void => lines.forEach((id, i) => {
		const line = shape(id);
		expect(isSame(line ? rowsOf(line) : '', results[stage]![i]!), `${name}, result ${stage}, line ${i}`).toBe(true);
	});
	const isDone = (edit: () => unknown): boolean => {
		try {
			edit();
			return true;
		} catch (error) {
			expect(String(error), name).toMatch(/glued-connector|obstructed-connector/);
			return false;
		}
	};
	const join = ([from, to]: Pair): unknown => lines.push(page.addConnector(squares[from]!, squares[to]!).id);
	if (!pairs.every((pair) => isDone(() => join(pair)))) return 'none';
	check(0);
	if (isOpened) page = parseVsd(doc.getBytes()).pages[0]!;
	for (const [i, [kind, index, ...values]] of changes.entries()) {
		const done = isDone(() => {
			const square = shape(squares[index]!)!;
			const line = shape(lines[index]!)!;
			if (kind === 'move') square.transform = { ...square.transform!, pinX: values[0]!, pinY: values[1]! };
			else if (kind === 'line') join([index, values[0]!]);
			else if (kind === 'front') line.reorder(page.topLevelShapeIds!.length - 1);
			else if (kind === 'back') line.reorder(0);
			else (kind === 'del' ? square : line).delete();
		});
		if (!done) return 'some';
		check(i + 1);
	}
	return 'all';
}

describe('VSD line jumps of every form and by every order', () => {
	it.each([
		['drawn', 0, { all: 23, some: 1, none: 0 }],
		['drawn', 24, { all: 24, some: 0, none: 0 }],
		['drawn', 48, { all: 21, some: 0, none: 1 }],
		['opened', 0, { all: 23, some: 1, none: 0 }],
		['opened', 24, { all: 20, some: 1, none: 0 }],
	] as const)('are what Visio 16 draws in drawings that were %s, from %i', (kind, start, counts) => {
		const actual = { all: 0, some: 0, none: 0 };
		CASES[kind].slice(start, start + 24).forEach((item, i) => actual[repeat(item, kind === 'opened', `${kind} ${start + i}`)]++);
		expect(actual).toEqual(counts);
	}, 60_000);

	it('keep their corners when the drawing is read again, and go without a trace', () => {
		const doc = createVsd({ width: 20, height: 20 });
		const page = doc.pages[0]!;
		page.setFormula('LineJumpStyle', '9');
		const square = (pinX: number, pinY: number) => page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }).id;
		const level = page.addConnector(square(3, 10), square(17, 10)).id;
		const upright = page.addConnector(square(10, 3), square(10, 17)).id;
		const read = () => parseVsd(doc.getBytes()).pages[0]!.shape(level).geometrySections[0]!.rows;
		expect(read()).toContainEqual(expect.objectContaining({ kind: 'polylineTo', points: expect.objectContaining({ length: 6 }) }));
		page.shape(upright).delete();
		expect(read().map(({ kind }) => kind)).toEqual(['moveTo', 'lineTo']);
	});

	it('do not share a number with a text that the same edit stores', () => {
		const doc = createVsd({ width: 20, height: 20 });
		const page = doc.pages[0]!;
		page.setFormula('LineJumpStyle', '3');
		const square = (pinX: number, pinY: number) => page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }).id;
		const [left, right, below, above] = [square(3, 10), square(17, 10), square(10, 3), square(10, 17)];
		const level = page.addConnector(left, right).id;
		page.addConnector(below, above);
		page.shape(level).setFormula('Comment', `FORMAT(Sheet.${right}!PinX,"0.0000 u")`);
		for (const pinX of [16, 15]) {
			const shape = page.shape(right);
			shape.transform = { ...shape.transform!, pinX };
			let numbers: number[] = [];
			let next = 0;
			editVsdSheets(doc.getBytes(), page.id, (sheets) => {
				const sheet = sheets.get(level);
				const list = sheet.first(0x2c)!;
				numbers = sheet.children(list).map(({ id }) => id);
				next = list.list;
			});
			expect(new Set(numbers).size).toBe(numbers.length);
			expect(next).toBeGreaterThan(Math.max(...numbers));
			const line = parseVsd(doc.getBytes()).pages[0]!.shape(level);
			expect(line.cell('Comment').value).toBe(`${pinX}.0000 in.`);
			expect(line.geometrySections[0]!.rows.map(({ kind }) => kind)).toEqual(['moveTo', 'lineTo', 'polylineTo', 'lineTo']);
		}
	});
});
