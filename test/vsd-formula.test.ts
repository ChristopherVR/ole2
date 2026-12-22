import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument } from '../src/vsd-document.js';
import {
	compileVsdFormula,
	decompileVsdFormula,
	parseVsdFormula,
	vsdCellName,
	type VsdFormulaNames,
} from '../src/vsd-formula-text.js';
import { evaluateVsdFormulaNode } from '../src/vsd-formula-eval.js';
import { vsdNumber } from '../src/vsd-formula-value.js';
import { VsdError } from '../src/vsd-reader.js';

const fixture = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url)));
const load = (name: string): VsdDocument => new VsdDocument(fixture(`native-${name}.vsd`));

/** Formulas that were typed into Visio 16, the text that it showed for them afterwards, the bytes
 * that it saved and the result that it stored. */
type Recorded = readonly [
	typed: string,
	shown: string,
	bytes: string,
	kind: string,
	value: number | string | boolean,
	unit?: number,
];
const recorded = JSON.parse(
	new TextDecoder().decode(fixture('formulas.json')),
) as readonly Recorded[];

const nothing = (): undefined => undefined;
const names: VsdFormulaNames = {
	sheet: 2,
	shapeName: nothing,
	shapeId: nothing,
	styleName: nothing,
	styleId: nothing,
	rowName: nothing,
	rowNumber: nothing,
	rowAt: nothing,
};
/** The shape that held the formulas. */
const cells: Readonly<Record<string, readonly [number, number]>> = {
	PinX: [6, 0x40],
	PinY: [8.5, 0x40],
	Width: [2, 0x40],
	Height: [1, 0x40],
	LocPinX: [1, 0x40],
	LocPinY: [0.5, 0x40],
	Angle: [0, 0x50],
	LineWeight: [2 / 72, 0x32],
};
const hex = (bytes: Uint8Array): string => Buffer.from(bytes).toString('hex');

describe('VSD formulas recorded from Visio', () => {
	it('compiles the bytes that Visio saves', () => {
		expect(recorded.length).toBeGreaterThan(700);
		for (const [typed, , bytes] of recorded) {
			expect([typed, hex(compileVsdFormula(typed, names))]).toEqual([typed, bytes]);
		}
	});

	it('writes the text that Visio shows', () => {
		for (const [, shown, bytes] of recorded) {
			expect(decompileVsdFormula(new Uint8Array(Buffer.from(bytes, 'hex')), names)).toBe(shown);
		}
	});

	it('calculates the results that Visio stores', () => {
		for (const [typed, , bytes, kind, value, unit] of recorded) {
			const node = parseVsdFormula(new Uint8Array(Buffer.from(bytes, 'hex')));
			const result = evaluateVsdFormulaNode(node, {
				read: ({ address }) => vsdNumber(...cells[vsdCellName(address, names)]!),
			});
			expect([typed, result.kind]).toEqual([typed, kind]);
			if (result.kind === 'number') {
				expect([typed, result.unit]).toEqual([typed, unit]);
				const scale = Math.max(1, Math.abs(Number(value)));
				expect(Math.abs(result.value - Number(value)) / scale, typed).toBeLessThan(1e-12);
			} else if (result.kind === 'error') expect([typed, result.code]).toEqual([typed, value]);
			else if (result.kind === 'color') {
				const { red, green, blue } = result;
				expect([typed, hex(Uint8Array.of(red, green, blue))]).toEqual([typed, value]);
			} else if (result.kind === 'text' || result.kind === 'boolean') {
				expect([typed, result.value]).toEqual([typed, value]);
			}
		}
	});

	it('stays within bounds on damaged bytes', () => {
		for (const [, , bytes] of recorded.filter((_, index) => index % 7 === 0)) {
			const data = new Uint8Array(Buffer.from(bytes, 'hex'));
			for (let at = 0; at < data.length; at++) {
				const changed = new Uint8Array(data);
				changed[at]! ^= 0x55;
				for (const damaged of [changed, data.subarray(0, at)]) {
					try {
						decompileVsdFormula(damaged, names);
					} catch (error) {
						expect(error).toBeInstanceOf(VsdError);
					}
				}
			}
		}
	});
});

describe('VSD cells', () => {
	it('reads formulas and values as Visio shows them', () => {
		const page = load('formulas').page(0);
		expect(page.shape(3).cell('PinX')).toMatchObject({ formula: 'Cells!PinX+3 in', unit: 'in' });
		expect(page.shape(1).cell('User.Ratio')).toMatchObject({ formula: 'Width/Height', value: 1.5 });
		expect(page.cell('PageWidth')).toMatchObject({ formula: '8.5 in', value: 8.5, inherited: false });
		const rich = load('rich').page(0);
		// Names count within one group or page.
		expect(rich.shape(12).cell('Width').formula).toBe('Sheet.14!Width*0.4');
		expect(rich.shape(2).cell('FillForegndTrans')).toMatchObject({ formula: '50%', value: 0.5 });
		expect(rich.shape(2).cell('TxtWidth')).toMatchObject({ formula: 'Width*1', inherited: true });
	});

	it('stores results and refreshes the cells that read them', () => {
		const doc = load('rich');
		const page = doc.page(0);
		const box = page.shape(2);
		const runs = page.shape(1);
		box.setFormula('Width', '2.5 in');
		box.setFormula('Height', 'Width*0.5');
		box.setFormula('FillForegnd', 'IF(Width>2 in,RGB(200,100,50),4)');
		box.setFormula('TxtWidth', 'Width*0.8');
		box.setFormula('LockWidth', 'IF(Height>1 in,1,0)');
		runs.setFormula('PinX', 'Box!PinX+Box!Width');
		runs.setFormula('FillForegnd', 'Box!FillForegnd');
		runs.setFormula('Comment', '"Width " & FORMAT(Box!Width,"0.00 u")');
		page.setFormula('PageHeight', 'PageWidth*0.8');
		expect(runs.fill!.foreground).toMatchObject({ red: 200, green: 100, blue: 50 });
		expect(runs.cell('Comment').value).toBe('Width 2.50 in.');
		expect(page.height).toBeCloseTo(page.width! * 0.8);
		box.transform = { ...box.transform!, width: 1.5 };
		const next = new VsdDocument(doc.serialize()).page(0);
		expect(next.shape(2).transform).toMatchObject({ width: 1.5, height: 0.75, localPinY: 0.375 });
		expect(next.shape(2).cell('TxtWidth').value).toBeCloseTo(1.2);
		expect(next.shape(2).cell('TxtLocPinX').value).toBeCloseTo(0.6);
		expect(next.shape(2).cell('LockWidth').value).toBe(0);
		expect(next.shape(1).transform!.pinX).toBeCloseTo(box.transform!.pinX + 1.5);
		// Colour 4 of the table is blue.
		expect(next.shape(1).cell('FillForegnd')).toMatchObject({
			formula: 'Box!FillForegnd',
			value: '#0000ff',
		});
		expect(next.shape(1).cell('Comment').value).toBe('Width 1.50 in.');
	});

	it('keeps the value and stores the error of a formula without a result', () => {
		const doc = load('rich');
		doc.page(0).shape(9).setFormula('Width', '1 in/0');
		const cell = new VsdDocument(doc.serialize()).page(0).shape(9).cell('Width');
		expect(cell).toMatchObject({ formula: '1 in/0', error: '#DIV/0!' });
		doc.page(0).shape(9).setFormula('Width', '2 in');
		expect(doc.page(0).shape(9).cell('Width')).toEqual({
			name: 'Width',
			formula: '2 in',
			value: 2,
			unit: 'in',
			inherited: false,
		});
	});

	it('refuses what it cannot store and leaves the drawing alone', () => {
		const doc = load('rich');
		const box = doc.page(0).shape(2);
		const before = doc.serialize();
		const cases: [cell: string, formula: string, reason: string][] = [
			['Width', 'Width+1 in', 'circular-formula'],
			['Width', 'Nobody!Width', 'unknown-formula-sheet'],
			['Width', 'NOSUCH(1)', 'unknown-formula-function'],
			['Width', '1+', 'invalid-formula'],
			['Width', 'User.None', 'unknown-formula-cell'],
			['Nothing', '1', 'unknown-formula-cell'],
			['ShapeShdwBlur', '1 pt', 'unsupported-cell'],
			['Width', 'TEXTWIDTH(TheText)', 'unsupported-formula-function'],
		];
		for (const [cell, formula, reason] of cases) {
			expect(() => box.setFormula(cell, formula), formula).toThrow(reason);
		}
		expect(doc.serialize()).toEqual(before);
		expect(doc.dirty).toBe(false);
		// The caller can supply the result instead.
		box.setFormula('Width', 'TEXTWIDTH(TheText)', 1.25);
		expect(box.cell('Width')).toMatchObject({ formula: 'TEXTWIDTH(TheText)', value: 1.25 });
		expect(box.transform!.localPinX).toBe(0.625);
	});
});
