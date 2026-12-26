import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError, VsdDocument } from '../src/index.js';
import { readVsdDrawnPath } from '../src/vsd-line-jumps.js';
import { readVsdDrawing as readDrawing, type VsdPageData } from '../src/vsd-reader.js';
import { VsdSheet } from '../src/vsd-sheet.js';

const read = (name: string) =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url)));
const cases = Buffer.from(read('native-crossings.txt')).toString().trim().split(/\r?\n/);

/** Corners and arcs of every connector, on the page. */
const paths = (page: VsdPageData) =>
	page.shapes.filter(({ endpoints }) => endpoints).map((shape) => {
		const drawn = readVsdDrawnPath(new VsdSheet(shape))!;
		const { pinX, pinY, localPinX, localPinY } = shape.transform!;
		const place = ({ x, y }: { x: number; y: number }) => [x + pinX - localPinX, y + pinY - localPinY];
		const byX = (a: number[], b: number[]) => a[0]! - b[0]!;
		return { path: drawn.path.map(place), jumps: drawn.jumps.map(place).sort(byX) };
	});
const numbers = (items: ReturnType<typeof paths>) =>
	items.map(({ path, jumps }) => [path.length, jumps.length, ...path.flat(), ...jumps.flat()]);

describe('VSD connectors that cross', () => {
	// Visio drew these pages, saved them, moved one shape of each and saved them again.
	it('moves a shape as Visio does, or refuses it', () => {
		const doc = new VsdDocument(read('native-crossings.vsd'));
		const moved = readDrawing(read('native-crossings-moved.vsd'));
		const start = readDrawing(read('native-crossings.vsd'));
		let [written, arcs] = [0, 0];
		cases.forEach((line, i) => {
			const [index, pinX, pinY] = line.split(';')[2]!.split(',').map(Number) as [number, number, number];
			const shape = doc.pages[i]!.shapes[index]!;
			let expected = numbers(paths(moved.pages[i]!));
			try {
				shape.transform = { ...shape.transform!, pinX, pinY };
				written++;
				arcs += expected.filter(([, jumps]) => jumps).length;
			} catch (error) {
				expect(error).toBeInstanceOf(UnsupportedOle2EditError);
				expect((error as UnsupportedOle2EditError).reason).toMatch(/^(glued|obstructed)-connector$/);
				expected = numbers(paths(start.pages[i]!));
			}
			const actual = numbers(paths(readDrawing(doc.getBytes()).pages[i]!));
			expect(actual.map((item) => item.length), line).toEqual(expected.map((item) => item.length));
			actual.flat().forEach((value, k) => expect(value, line).toBeCloseTo(expected.flat()[k]!, 4));
		});
		expect([written, arcs]).toEqual([31, 13]);
	});

	it('draws an arc where a new connector crosses another', () => {
		const doc = new VsdDocument(read('native-crossings.vsd'));
		const page = doc.addPage({ name: 'New' });
		const box = (pinX: number, pinY: number) =>
			page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }).id;
		const level = page.addConnector(box(2, 5), box(8, 5));
		page.addConnector(box(5, 2), box(5, 8));
		const drawn = () => paths(readDrawing(doc.getBytes()).pages.at(-1)!);
		expect(drawn().map(({ jumps }) => jumps)).toEqual([[[5, 5]], []]);
		// And takes it away with the line that it was over.
		const shape = page.shapes.find(({ transform }) => transform?.pinX === 5 && transform.pinY === 8)!;
		shape.transform = { ...shape.transform!, pinX: 8, pinY: 2 };
		expect(drawn().map(({ jumps }) => jumps)).toEqual([[], []]);
		expect(level.connections).toHaveLength(2);
	});
});
