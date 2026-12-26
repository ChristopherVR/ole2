import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { vsdFormulaContext } from '../src/vsd-cell-edit.js';
import { readVsdDrawing } from '../src/vsd-reader.js';
import { VsdPageSheets } from '../src/vsd-shape-edit.js';

type Point = readonly [number, number];
type Line = readonly Point[];
/** Points of the outlines of each shape, by drawing and page, as Visio exports them. */
type Outlines = Record<string, Record<string, number[][]>>;

const fixture = (name: string): Buffer => readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url));
const FLAGS = 0x89;
const [NO_FILL, HIDDEN] = [1, 4];
const CLOSE = 0.002;

function distance([x, y]: Point, lines: readonly Line[]): number {
	let best = Infinity;
	for (const line of lines) {
		for (let i = 1; i < line.length; i++) {
			const [[ax, ay], [bx, by]] = [line[i - 1]!, line[i]!];
			const [dx, dy] = [bx - ax, by - ay];
			const square = dx * dx + dy * dy;
			const t = square ? Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / square)) : 0;
			best = Math.min(best, Math.hypot(ax + dx * t - x, ay + dy * t - y));
		}
	}
	return best;
}
const farthest = (from: readonly Line[], to: readonly Line[]): number => Math.max(...from.flat().map((point) => distance(point, to)));

/** Outlines on the page as this library reads them; undefined for a shape without or with an endless one. */
function outlinesOf(sheets: VsdPageSheets, id: number): Line[] | undefined {
	const sheet = sheets.get(id);
	const owner = sheet.geometryLists().length || !sheet.master ? sheet : sheet.master;
	const lines: Line[] = [];
	for (const [i, list] of owner.geometryLists().entries()) {
		const head = owner.children(list).find(({ type }) => type === FLAGS);
		const flags = head ? owner.data(owner.record(head))[0]! : 0;
		if (flags & HIDDEN || (flags & 3) === 3) continue;
		const path = vsdFormulaContext(sheets, sheet).path!({ kind: 'cell', address: { section: 10 + i, row: 0, cell: 4 } });
		if (!path || path.endless) return undefined;
		const own: Point[][] = [];
		for (let number = 1; number <= path.count; number++) {
			const points = Array.from({ length: 257 }, (_, n) => path.point(n / 256, 0, number)).filter((point) => point !== undefined);
			own.push(points.map(({ x, y }) => [x, y]));
		}
		// An area is closed where it is filled.
		if (!(flags & NO_FILL) && own.length) own.push([own.at(-1)!.at(-1)!, own[0]![0]!]);
		lines.push(...own);
	}
	if (!lines.length) return undefined;
	const chain = [sheet];
	for (let parent = sheet.shape.parentId; parent; ) {
		const next = sheets.page.shapes.find((shape) => shape.id === parent);
		if (!next) break;
		chain.push(sheets.get(next.id));
		parent = next.parentId;
	}
	return lines.map((line) => line.map((point) => chain.reduce<Point>(([x, y], owner) => {
		const cell = (at: number): number => Number(owner.read({ section: 1, row: 1, cell: at }));
		const angle = cell(6);
		const dx = (x - cell(4)) * (cell(7) ? -1 : 1);
		const dy = (y - cell(5)) * (cell(8) ? -1 : 1);
		return [cell(0) + dx * Math.cos(angle) - dy * Math.sin(angle), cell(1) + dx * Math.sin(angle) + dy * Math.cos(angle)];
	}, point)));
}

describe('outlines of VSD shapes', () => {
	it('are where Visio draws them', () => {
		const measured = JSON.parse(fixture('outlines.json').toString()) as Outlines;
		const [other, oneWay]: [string[], string[]] = [[], []];
		let same = 0;
		for (const [place, shapes] of Object.entries(measured)) {
			const [name, page] = place.split('/');
			const drawing = readVsdDrawing(new Uint8Array(fixture(`${name}.vsd`)));
			const sheets = new VsdPageSheets(drawing, drawing.pages.find(({ id }) => id === Number(page))!);
			for (const [id, flat] of Object.entries(shapes)) {
				const sheet = sheets.get(Number(id));
				// Visio exports what a picture shows and not its frame.
				if (sheet.shape.kind === 'foreign') continue;
				const theirs = flat.map((line) => Array.from({ length: line.length / 2 }, (_, i): Point => [line[i * 2]!, line[i * 2 + 1]!]));
				const own = outlinesOf(sheets, Number(id));
				if (!own || farthest(own, theirs) >= CLOSE) other.push(`${place}/${id}`);
				else if (farthest(theirs, own) < CLOSE) same++;
				else oneWay.push(`${place}/${id}`);
			}
		}
		// Two shapes with endless lines; and one curve that the export draws up to 0.011 inch beside the places
		// that Visio itself calculates on it, which `vsd-path.test.ts` compares.
		expect(other).toEqual(['native-paths/0/7', 'native-paths/0/12', 'native-rich/0/9']);
		// Polylines: places next to a corner are not sampled here.
		expect(oneWay).toEqual([
			'native-paths/0/6',
			...[1, 2, 3, 4, 5, 8, 9, 10].map((id) => `native-polylines/0/${id}`),
			'native-rich/0/5',
			'native-routes/5/1',
		]);
		expect(same).toBe(393);
	});
});
