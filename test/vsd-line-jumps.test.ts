import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, parseVsd, type VsdDocument } from '../src/index.js';

type Case = readonly [
	readonly number[], readonly (readonly [number, number])[], readonly (readonly [number, number])[],
	readonly [number, number, number], readonly string[], readonly string[],
];
type Shape = VsdDocument['pages'][number]['shapes'][number];

const CASES = JSON.parse(readFileSync(new URL('./fixtures/vsd/line-jumps.json', import.meta.url), 'utf8')) as Case[];
type OpenedCase = readonly [
	...drawn: [Case[0], Case[1], Case[2]], change: readonly [string, ...number[]], before: readonly string[], after: readonly string[],
];
const OPENED = JSON.parse(readFileSync(new URL('./fixtures/vsd/opened-line-jumps.json', import.meta.url), 'utf8')) as OpenedCase[];
const CELLS = ['LineJumpCode', 'LineJumpStyle', 'LineJumpFactorX', 'LineJumpFactorY', 'PageLineJumpDirX', 'PageLineJumpDirY'];

/** Rows of a connector on the page: points, and the ends of arcs and gaps. */
const rowsOf = (shape: Shape) => {
	const { pinX, pinY, localPinX, localPinY } = shape.transform!;
	return shape.geometrySections[0]!.rows.flatMap((row, i) => {
		if (!('x' in row)) return [];
		const kind = row.kind === 'arcTo' ? 'a' : row.kind === 'moveTo' && i > 1 ? 'm' : '';
		return [{ kind, at: [pinX - localPinX + row.x, pinY - localPinY + row.y, ...('bow' in row ? [row.bow] : [])] }];
	});
};

function isDrawn(shape: Shape, text: string): boolean {
	const rows = rowsOf(shape);
	const wanted = text.split(' ').map((item) => ({ kind: /^[am]/.exec(item)?.[0] ?? '', at: item.replace(/^[am]/, '').split(',').map(Number) }));
	return rows.length === wanted.length && rows.every(({ kind, at }, i) =>
		kind === wanted[i]!.kind && at.every((value, k) => Math.abs(value - wanted[i]!.at[k]!) < 0.001));
}

/** Two or three crossing connectors on a page with these settings. */
function draw([cells, squares, pairs]: Case | OpenedCase) {
	const doc = createVsd({ width: 20, height: 20 });
	const page = doc.pages[0]!;
	CELLS.forEach((name, i) => page.setFormula(name, String(cells[i])));
	const shapes = squares.map(([pinX, pinY]) => page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }));
	const lines = pairs.map(([from, to]) => page.addConnector(shapes[from]!.id, shapes[to]!.id));
	return { doc, page, shapes, lines };
}

const refused = (error: unknown): void => expect(String(error)).toMatch(/glued-connector|obstructed-connector/);

const PART = 22;

describe('VSD line jumps', () => {
	it.each([
		[0, { drawn: 22, jumps: 19, moved: 22, refused: 0 }],
		[22, { drawn: 22, jumps: 20, moved: 22, refused: 0 }],
		[44, { drawn: 22, jumps: 17, moved: 22, refused: 0 }],
		[66, { drawn: 22, jumps: 18, moved: 22, refused: 0 }],
		[88, { drawn: 22, jumps: 17, moved: 21, refused: 1 }],
		[110, { drawn: 20, jumps: 18, moved: 20, refused: 0 }],
	])('are drawn as the page asks, as Visio does, from %i', (from, expected) => {
		const counts = { drawn: 0, jumps: 0, moved: 0, refused: 0 };
		for (const item of CASES.slice(from, from + PART)) {
			const [, , , [moved, pinX, pinY], before, after] = item;
			let drawing;
			try {
				drawing = draw(item);
			} catch (error) {
				refused(error);
				counts.refused++;
				continue;
			}
			drawing.lines.forEach((line, i) => expect(isDrawn(line, before[i]!), JSON.stringify(item)).toBe(true));
			counts.drawn++;
			counts.jumps += Number(before.some((text) => /[am]/.test(text)));
			const shape = drawing.shapes[moved]!;
			try {
				shape.transform = { ...shape.transform!, pinX, pinY };
			} catch (error) {
				refused(error);
				counts.refused++;
				continue;
			}
			drawing.lines.forEach((line, i) => expect(isDrawn(line, after[i]!), JSON.stringify(item)).toBe(true));
			counts.moved++;
		}
		expect(counts).toEqual(expected);
	}, 30_000);

	it.each([
		[0, { right: 20, lost: 13, refused: 0 }],
		[20, { right: 20, lost: 17, refused: 0 }],
		[40, { right: 20, lost: 16, refused: 0 }],
	])('go when Visio draws the lines of an opened drawing again and their order decides, from %i', (start, expected) => {
		const counts = { right: 0, lost: 0, refused: 0 };
		for (const item of OPENED.slice(start, start + 20)) {
			const [, , , [kind, one, two, three], before, after] = item;
			let drawing;
			try {
				drawing = draw(item);
			} catch (error) {
				refused(error);
				counts.refused++;
				continue;
			}
			const opened = parseVsd(drawing.doc.getBytes()).pages[0]!;
			const shape = (id: number) => opened.shapes.find((other) => other.id === id);
			const ids = drawing.lines.map(({ id }) => id);
			const square = shape(drawing.shapes[one!]!.id)!;
			try {
				if (kind === 'move') square.transform = { ...square.transform!, pinX: two!, pinY: three! };
				else if (kind === 'join') ids.push(opened.addConnector(square.id, drawing.shapes[two!]!.id).id);
				else (kind === 'line' ? shape(ids[one!]!)! : square).delete();
			} catch (error) {
				refused(error);
				counts.refused++;
				continue;
			}
			ids.forEach((id, i) => {
				if (after[i]) expect(isDrawn(shape(id)!, after[i]), JSON.stringify(item)).toBe(true);
				else expect(shape(id)).toBeUndefined();
			});
			counts.right++;
			const jumps = (lines: readonly string[]) => lines.join().match(/[am]/g)?.length ?? 0;
			counts.lost += Number(jumps(after) < jumps(before));
		}
		expect(counts).toEqual(expected);
	}, 60_000);

	it('stay in a line of which the arcs are not known when a connector under it is deleted', () => {
		const { doc, page, lines } = draw([
			[1, 0, 1, 1, 0, 0], [[3, 10], [17, 10], [10, 3], [10, 17]], [[0, 1], [2, 3]], [0, 3, 10], [], [],
		]);
		const kinds = () => rowsOf(page.shapes.find(({ id }) => id === lines[0]!.id)!).map(({ kind }) => kind);
		expect(kinds()).toEqual(['', '', 'a', '']);
		page.setFormula('LineJumpFactorX', '0.5');
		lines[1]!.delete();
		expect(kinds()).toEqual(['', '', 'a', '']);
		expect(doc.simpleRoutes.map(({ connectorId }) => connectorId)).toEqual([lines[0]!.id]);
	});

	const crossing = (code: number, style: number): Case =>
		[[code, style, 1, 1, 0, 0], [[3, 10], [17, 10], [10, 3], [10, 17]], [[0, 1], [2, 3]], [0, 3, 10], [], []];

	it('are read back from the file as gaps', () => {
		const { doc, lines } = draw(crossing(2, 2));
		const again = parseVsd(doc.getBytes()).pages[0]!.shapes.find(({ id }) => id === lines[1]!.id)!;
		expect(rowsOf(again).map(({ kind }) => kind)).toEqual(['', '', 'm', '']);
	});

	it.each([[7, 0], [1, 10]])('are refused with settings that Visio does not name (code %i, style %i)', (code, style) => {
		expect(() => draw(crossing(code, style))).toThrow('obstructed-connector');
	});
});
