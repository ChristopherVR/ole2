import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { readVsdCell, vsdFormulaContext, vsdFormulaNames } from '../src/vsd-cell-edit.js';
import { evaluateVsdFormulaNode } from '../src/vsd-formula-eval.js';
import { decompileVsdFormula, parseVsdFormula, resolveVsdCell } from '../src/vsd-formula-text.js';
import type { VsdFormulaValue } from '../src/vsd-formula-value.js';
import { readVsdDrawing } from '../src/vsd-reader.js';
import { VsdPageSheets } from '../src/vsd-shape-edit.js';
import { VsdDocument } from '../src/index.js';

const file = new Uint8Array(
	readFileSync(new URL('./fixtures/vsd/native-paths.vsd', import.meta.url)),
);

const numbers = (value: VsdFormulaValue): readonly number[] => {
	if (value.kind === 'point') return [value.x.value, value.x.unit, value.y.value, value.y.unit];
	if (value.kind === 'error') return [value.code];
	return value.kind === 'number' ? [value.value, value.unit] : [NaN];
};

describe('VSD functions along a path', () => {
	it('gives the results that Visio 16 stored', () => {
		const drawing = readVsdDrawing(file);
		const sheets = new VsdPageSheets(drawing, drawing.pages[0]!);
		const refused = new Set<string>();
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
					refused.add(sheets.shapeName(shape.id)!);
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
		expect(same).toBeGreaterThan(550);
		// Visio leaves out part of a polyline, in a way that follows no rule that was found.
		expect([...refused]).toEqual(['Poly']);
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
});
