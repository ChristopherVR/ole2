import { describe, expect, it } from 'vitest';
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
	it('names acres and hectares', () => {
		expect(text(6272639.999999968, 0x24, 2)).toBe('1 ac');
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
