import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, parseVsd, UnsupportedOle2EditError } from '../src/index.js';
import { writeVsdFormula, type VsdFormulaNames } from '../src/vsd-formula-text.js';

const names = {
	sheet: 1,
	shapeName: () => undefined,
	styleName: () => undefined,
} as unknown as VsdFormulaNames;
const text = (value: number, unit: number, power?: number): string =>
	writeVsdFormula({ kind: 'number', value, unit, ...(power ? { power } : {}) }, names);

describe('VSD area units', () => {
	// The stored values are those of a drawing that libvisio publishes.
	// Visio 16 shows `1 acre` for the acre of that drawing and does not know `1 ac`.
	it('names acres and hectares', () => {
		expect(text(6272639.999999968, 0x24, 2)).toBe('1 acre');
		expect(text(15500031.000062002, 0x25, 2)).toBe('1 ha');
	});

	it('keeps the square of a unit', () => {
		expect(text((10 / 25.4) ** 2, 0x45, 2)).toBe('1 sq cm');
		expect(text(1, 0x41, 2)).toBe('1 sq in');
	});

	it('refuses area units that are no area, and unknown units', () => {
		expect(() => text(1, 0x24)).toThrow('unsupported-formula-token');
		expect(() => text(1, 0x22, 2)).toThrow('unsupported-formula-token');
	});
});

describe('VSD units of area and pairs of units in a cell', () => {
	const box = () => {
		const doc = createVsd();
		const shape = doc.page(0).addShape({ kind: 'rectangle', pinX: 2, pinY: 2, width: 1, height: 1 });
		return { doc, shape };
	};

	it('stores and reads them', () => {
		const { doc, shape } = box();
		shape.setUserRow('Area', { formula: '2.5 acre' });
		shape.setUserRow('Shown', { formula: '(1 p 6)&" "&(2 c 6.5)&" "&(2.5 acre)&" "&(1 ha)' });
		shape.setFormula('Width', '6 p 3');
		shape.setFormula('Height', '9 c 6*2');
		const read = parseVsd(doc.serialize()).page(0).shape(shape.id);
		expect(read.userRows.map(({ value }) => value)).toEqual([15681599.999999922, '1P6 2C6.5 2.5ACRES 1HA.']);
		expect(read.userRows[0]!.formula).toBe('2.5 acre');
		expect(read.transform!.width).toBeCloseTo(75 / 72, 12);
		expect(read.transform!.height).toBeCloseTo((19 * 4.5) / 25.4, 12);
		expect(read.cell('Height').formula).toBe('9 c 6*2');
	});

	it('rounds them in the odd ways of Visio 16', { timeout: 30_000 }, () => {
		const { shape } = box();
		shape.setUserRow('Row', {});
		const samples = JSON.parse(
			readFileSync(new URL('./fixtures/vsd/rounded-units.json', import.meta.url), 'utf8'),
		) as [string, number | string][];
		for (const [formula, expected] of samples) {
			shape.setFormula('User.Row', formula);
			const { error, value } = shape.cell('User.Row');
			if (typeof expected === 'string') expect(error, formula).toBe(expected);
			else expect(Math.abs((value as number) - expected), formula).toBeLessThanOrEqual(1e-9 * Math.max(1, Math.abs(expected)));
		}
	});

	// Visio refuses these too, or has a result by a rule that is not known.
	it.each([
		'"1p-6"+0 in',
		'1 ac',
		'1 acres',
		'1 p 6 d',
		'1 sq pt',
	])('refuses %s', (formula) => {
		const { doc, shape } = box();
		const before = doc.serialize();
		expect(() => shape.setUserRow('Row', { formula })).toThrow(UnsupportedOle2EditError);
		expect(doc.serialize()).toEqual(before);
	});
});
