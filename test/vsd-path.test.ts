import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readVsdCell, vsdFormulaContext, vsdFormulaNames } from '../src/vsd-cell-edit.js';
import { evaluateVsdFormulaNode } from '../src/vsd-formula-eval.js';
import { decompileVsdFormula, parseVsdFormula, resolveVsdCell } from '../src/vsd-formula-text.js';
import type { VsdFormulaValue } from '../src/vsd-formula-value.js';
import { readVsdDrawing, type VsdGeometryRow } from '../src/vsd-reader.js';
import { VsdPath } from '../src/vsd-path.js';
import { VsdPageSheets } from '../src/vsd-shape-edit.js';
import { VsdDocument } from '../src/index.js';

const fixture = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url)));
const file = fixture('native-paths.vsd');

const numbers = (value: VsdFormulaValue): readonly number[] => {
	if (value.kind === 'point') return [value.x.value, value.x.unit, value.y.value, value.y.unit];
	if (value.kind === 'error') return [value.code];
	return value.kind === 'number' ? [value.value, value.unit] : [NaN];
};

describe('VSD functions along a path', () => {
	it.each([
		['of every kind of row', 'native-paths.vsd', 623, {}],
		// Places where rounding decides.
		[
			'of polylines',
			'native-polylines.vsd',
			535,
			{ 'Between lines': 1, Closed: 1, 'No corner first': 1, 'Two parts': 1 },
		],
	])('gives the results that Visio 16 stored for outlines %s', (_, name, count, unknown) => {
		const drawing = readVsdDrawing(fixture(name));
		const sheets = new VsdPageSheets(drawing, drawing.pages[0]!);
		const refused: Record<string, number> = {};
		let same = 0;
		for (const shape of drawing.pages[0]!.shapes) {
			const sheet = sheets.get(shape.id);
			const names = vsdFormulaNames(sheets, sheet);
			for (const row of Array.from({ length: 49 }, (_, i) => i + 1)) {
				let address;
				try {
					address = resolveVsdCell(`User.P${row}`, names);
				} catch {
					continue;
				}
				const formula = sheet.formula(address);
				if (!formula) continue;
				const text = decompileVsdFormula(formula.bytes, names);
				const label = `${sheets.shapeName(shape.id)} ${text}`;
				// Both signs stand for the same direction.
				if (label === 'Oval ANGLEALONGPATH(Geometry1.Path,0.25)') continue;
				const context = vsdFormulaContext(sheets, sheet);
				let result: VsdFormulaValue;
				try {
					result = evaluateVsdFormulaNode(parseVsdFormula(formula.bytes), context);
				} catch (error) {
					expect((error as Error).message, label).toContain('unsupported-formula');
					const shown = sheets.shapeName(shape.id)!;
					refused[shown] = (refused[shown] ?? 0) + 1;
					continue;
				}
				const expected = numbers(readVsdCell(sheets, sheet, address));
				numbers(result).forEach((value, i) => {
					// Visio adds up splines in steps, which leaves about eight digits.
					expect(Math.abs(value - expected[i]!), label).toBeLessThan(5e-8);
				});
				same++;
			}
		}
		expect(refused).toEqual(unknown);
		expect(same).toBe(count);
	});

	it('finds the places along polylines that Visio 16 finds, also the wrong ones', () => {
		const cases = JSON.parse(new TextDecoder().decode(fixture('polyline-places.json'))) as {
			readonly p: readonly (readonly [number, number])[];
			readonly pre?: readonly [number, number];
			readonly post?: readonly [number, number];
			readonly t: readonly number[];
			readonly at: readonly (readonly [number, number])[];
		}[];
		const line = ([x, y]: readonly [number, number]) => ({ kind: 'lineTo', x, y }) as const;
		const point = ([x, y]: readonly [number, number]) => ({ x, y });
		for (const { p, pre, post, t, at } of cases) {
			const rows: VsdGeometryRow[] = [
				{ kind: 'moveTo', ...point(p[0]!) },
				...(pre ? [line(pre)] : []),
				{ kind: 'polylineTo', ...point(p.at(-1)!), relativeX: false, relativeY: false, points: p.slice(1, -1).map(point) },
				...(post ? [line(post)] : []),
			];
			const path = VsdPath.from(rows, { width: 1, height: 1 })!;
			t.forEach((share, i) => {
				const found = path.point(share)!;
				expect(Math.hypot(found.x - at[i]![0], found.y - at[i]![1]), JSON.stringify({ p, share })).toBeLessThan(2e-6);
			});
		}
	});

	it('follows the shape as it changes', () => {
		const doc = new VsdDocument(new Uint8Array(file));
		const page = doc.pages[0]!;
		const box = page.shapes.find((shape) => shape.name === 'Box')!;
		const formula = 'PATHLENGTH(Geometry1.Path)+1 in';
		box.setFormula('User.P1', formula);
		expect(box.cell('User.P1')).toMatchObject({ formula, value: 7 });
		const before = box.transform!;
		box.transform = { ...before, width: 4 };
		const saved = new VsdDocument(doc.getBytes()).pages[0]!.shape(box.id);
		expect(saved.cell('User.P1').value).toBeCloseTo(11, 9);
		expect(saved.cell('User.P48')).toMatchObject({ formula: 'BOUNDINGBOXRECT(0)', value: 0 });
		expect(saved.cell('User.P49')).toMatchObject({ formula: 'BOUNDINGBOXDIST(0)', value: 4 });
		box.setFormula('User.P2', 'BOUNDINGBOXRECT(1)');
		box.setFormula('User.P3', 'BOUNDINGBOXDIST(5)');
		expect(box.cell('User.P2').value).toBe(4);
		box.transform = { ...box.transform!, angle: Math.PI / 6 };
		expect(box.cell('User.P2').value).toBeCloseTo(2 + 2 * Math.cos(Math.PI / 6) + 0.5 * Math.sin(Math.PI / 6), 9);
		expect(box.cell('User.P3').value).toBeCloseTo(2 * Math.sin(Math.PI / 6) + 0.5 * Math.cos(Math.PI / 6), 9);
	});

	// Visio 16 gave these numbers: left, right, top and bottom of a group of two rectangles.
	it.each([
		['a member without an outline', 0, [2.767949, 5.732051, 6.732051, 1.267949]],
		['a turned member without an outline', 20, [2.816516, 5.935043, 6.571284, 1.197398]],
	])('puts the box of a turned group around %s', (_, degrees, box) => {
		const doc = new VsdDocument(
			new Uint8Array(readFileSync(new URL('./fixtures/vsd/native-hierarchy.vsd', import.meta.url))),
		);
		const page = doc.pages[0]!;
		const place = (id: number, [pinX, pinY, width, height]: readonly number[], degree = 0): void => {
			const shape = page.shape(id);
			const [w, h] = [width!, height!];
			const angle = (degree * Math.PI) / 180;
			shape.transform = {
				...shape.transform!,
				pinX: pinX!,
				pinY: pinY!,
				width: w,
				height: h,
				localPinX: w / 2,
				localPinY: h / 2,
				angle,
			};
		};
		page.shape(4).deleteGeometrySection(0);
		const [width, height] = degrees ? [4.311866, 4.110703] : [4, 4];
		place(5, [2 + width! / 2, 2 + height! / 2, width!, height!], 30);
		place(3, [1, 0.5, 2, 1]);
		place(4, [3.5, 3, 1, 2], degrees);
		box.forEach((value, i) => {
			page.shape(5).setUserRow('Side', { formula: `BOUNDINGBOXRECT(${i})` });
			expect(page.shape(5).cell('User.Side').value).toBeCloseTo(value, 4);
		});
	});
});
