import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createVsd, parseVsd, UnsupportedOle2EditError, VsdDocument } from '../src/index.js';
import { decodeVsdCurrency, encodeVsdCurrency, vsdCurrencyAmount } from '../src/vsd-formula-currency.js';
import { evaluateVsdFormulaNode } from '../src/vsd-formula-eval.js';
import { withVsdFormulaSettings } from '../src/vsd-formula-settings.js';
import { readVsdFormulaText, type VsdFormulaNames } from '../src/vsd-formula-text.js';
import { textOfValue, unsupported, VsdFormulaFailure, type VsdFormulaValue } from '../src/vsd-formula-value.js';

const read = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url)));
/** Settings of the computer on which Visio calculated the samples. */
const locale = {
	shortDate: 'yyyy-MM-dd',
	longDate: 'dddd, MMMM d, yyyy',
	time: 'h:mm:ss tt',
	dateSeparator: '-',
	currency: { code: 'USD', symbol: '$' },
};
const none = (): undefined => undefined;
const names: VsdFormulaNames = {
	sheet: 1,
	shapeName: none,
	shapeId: none,
	styleName: none,
	styleId: none,
	rowName: none,
	rowNumber: none,
	rowAt: none,
};
const run = (formula: string): VsdFormulaValue =>
	withVsdFormulaSettings({ locale }, () =>
		evaluateVsdFormulaNode(readVsdFormulaText(formula, names), { read: () => unsupported() }),
	);
/** Units that Visio's object model reports for the drawing's own ones. */
const reported = (unit: number): number => (unit === 0x3f || unit === 0x40 ? 0x49 : unit === 0x50 ? 0x51 : unit);

describe('results of VSD formulas with units, money and dates', () => {
	it('equal those of Visio 16', { timeout: 30_000 }, () => {
		const samples = JSON.parse(new TextDecoder().decode(read('unit-results.json'))) as [
			formula: string,
			text: string,
			value: number,
			unit: number,
			error: number,
		][];
		expect(samples.length).toBeGreaterThan(1500);
		for (const [formula, text, expected, unit, error] of samples) {
			let result: VsdFormulaValue;
			try {
				result = run(formula);
			} catch (failure) {
				if (!(failure instanceof VsdFormulaFailure)) throw new Error(formula, { cause: failure });
				result = { kind: 'error', code: failure.code };
			}
			if (result.kind === 'error') expect(result.code, formula).toBe(error);
			else if (result.kind === 'text') expect(result.value, formula).toBe(text);
			else if (result.kind === 'boolean') expect(+result.value, formula).toBe(expected);
			else {
				expect(error, formula).toBe(0);
				if (result.kind !== 'number' && result.kind !== 'currency') throw new Error(formula);
				expect(Math.abs(result.value - expected), formula).toBeLessThanOrEqual(1e-9 * Math.max(1, Math.abs(expected)));
				if (result.kind === 'currency') {
					expect(unit, formula).toBe(111);
					expect(withVsdFormulaSettings({ locale }, () => textOfValue(result)), formula).toBe(text);
				} else {
					expect(reported(result.unit), formula).toBe(unit);
					// Dates and percents are shown without a power, areas of land without the square.
					const power = Number(/\^(-?\d+)/.exec(text)?.[1] ?? (unit === 36 || unit === 37 ? 2 : 1));
					if (unit !== 33 && unit !== 40) expect(result.power, formula).toBe(power);
				}
			}
		}
	});

	it('does not search through endless fractions', () => {
		const start = performance.now();
		expect(run(`FORMAT(3.3+0,"# #/${'#'.repeat(3)}")`)).toMatchObject({ value: '3 3/10' });
		expect(() => run(`FORMAT(3.3+0,"# #/${'#'.repeat(40)}")`)).toThrow('unsupported-formula');
		expect(performance.now() - start).toBeLessThan(2_000);
	});

	it('has the texts of Visio 16 for pictures put together at random', { timeout: 30_000 }, () => {
		const samples = JSON.parse(new TextDecoder().decode(read('picture-results.json'))) as [string, string][];
		let refused = 0;
		for (const [formula, text] of samples) {
			let result: VsdFormulaValue;
			try {
				result = run(formula);
			} catch (failure) {
				if (failure instanceof VsdFormulaFailure) result = { kind: 'error', code: failure.code };
				else {
					expect((failure as Error).message, formula).toMatch(/unsupported-formula|unknown-formula|locale-dependent/);
					refused++;
					continue;
				}
			}
			if (result.kind === 'error') expect(text, formula).toMatch(/^#/);
			else expect(result.kind === 'text' && result.value, formula).toBe(text);
		}
		expect(samples).toHaveLength(2406);
		expect(refused).toBe(105);
	});

	it.each([
		['5.25', '0.00;(0.00)', '5.25'],
		['-3.25', '0;# #/8', '3 2/8'],
		['0.5', '# #/8', ' 4/8'],
		['1234.25', ',# #/8', '1234 2/8'],
		['53.65', '0.00E+0', '5.36E+1'],
		['2.0225', '0.000E+0', '2.023E+0'],
		['-5.25', '0.00;(0.00)', '5.25'],
		['-5.25', '0;\\(0\\)', '(5)'],
		['-5.25 in', '0 u;\\-0.00 uu', '-5.25 inches'],
		['-0.001', '0.00;""neg""', 'neg'],
		['-1234.5', '#,##0.0;', '-1,234.5'],
		['0', '0;(0);""zero""', 'zero'],
		['0', '0.0;0.00', '0.0'],
		['0', '0.00;;', '0.00'],
		['3', ';0.0', ''],
		['1234.5', '""a""0.0;""b;""0.0', 'a1234.5'],
		['-1234.5', '""a""0.0;""b;""0.0', 'b;1234.5'],
		['CY(-912.561,"USD")', '""(""0.00 U""("";$0.00 u""(""', '912.56 $('],
	])('takes the form of the picture for %s in %s', (value, picture, text) => {
		expect(run(`FORMAT(${value},"${picture}")`)).toEqual({ kind: 'text', value: text });
	});

	it.each([
		'FORMAT(CY(5,"EUR"),"0 uu")',
		'FORMAT(2 p 7.5,"u 0.0")',
		'FORMAT(DATE(2020,1,1),"M/0")',
		'FORMAT(5,"0.d0")',
		'CY(5,"SYS")',
		'CY(3e12,"USD")',
	])('refuses %s', (formula) => {
		expect(() => run(formula)).toThrow(/unsupported-formula|locale-dependent/);
	});
});

describe('money in a VSD cell', () => {
	it('is read from the drawing that Visio saved', () => {
		const doc = new VsdDocument(read('native-money.vsd'));
		const shape = doc.page(0).shapes[0]!;
		expect(Object.fromEntries(shape.userRows.map(({ name, value }) => [name, value]))).toEqual({
			Euro: 12.5,
			Yen: -3,
			Dinar: 1.2346,
			Bare: -7,
			Late: 5,
			Old: 180143985094.8198,
			Sum: 30.5,
			Share: 1.5625,
			Bad: undefined,
		});
		expect(shape.properties[0]).toMatchObject({ value: 19.99, formula: 'CY(19.99,"GBP")', type: 'currency' });
	});

	it('is stored with the bytes of Visio', () => {
		expect(encodeVsdCurrency(-3, 'CLP')).toEqual(Uint8Array.of(0x6e, 0xd0, 0x8a, 0xff, 0xff, 0xff, 0xff, 0x7f, 0x3d));
		expect(encodeVsdCurrency(12.5, 'EUR')).toEqual(Uint8Array.of(0x6e, 0x48, 0xe8, 1, 0, 0, 0, 0, 0x0a));
		expect(encodeVsdCurrency(1, 'AFN')).toBeUndefined();
		for (const value of [0, 0.0001, -0.0001, 1.8e12, -1.8e12]) {
			expect(decodeVsdCurrency(encodeVsdCurrency(value, 'USD')!)).toEqual({ value, code: 'USD' });
		}
		expect(decodeVsdCurrency(Uint8Array.of(0x6e, 0, 0, 0, 0, 0, 0, 0, 0xfe))).toBeUndefined();
	});

	it('rounds as Visio does, a true half to the even side', () => {
		expect([0.03125, 0.09375, 0.00025, 0.00035, 1.00005, 3.00005, -2.00005].map(vsdCurrencyAmount)).toEqual([
			0.0312, 0.0938, 0.0003, 0.0003, 1.0001, 3, -2,
		]);
		expect(vsdCurrencyAmount(2e12)).toBeUndefined();
	});

	it('is calculated, followed by other cells and read back', () => {
		const doc = createVsd();
		doc.formulaSettings = { locale };
		const shape = doc.page(0).addShape({ kind: 'rectangle', pinX: 2, pinY: 2, width: 2, height: 1 });
		shape.setUserRow('Euro', { formula: 'CY(5,"EUR")' });
		shape.setUserRow('Sum', { formula: 'User.Euro*3+CY(1,"XXX")' });
		shape.setUserRow('Text', { formula: 'User.Sum&" in all"' });
		shape.setFormula('Width', 'User.Sum/4');
		shape.setUserRow('Euro', { formula: 'CY(8.5,"EUR")' });
		const again = parseVsd(doc.serialize()).page(0).shape(shape.id);
		expect(again.userRows.map(({ value }) => value)).toEqual([8.5, 26.5, '27 EUR in all']);
		expect(again.transform!.width).toBe(6.625);
	});

	it('needs no settings for a currency that is not shown', () => {
		const shape = createVsd().page(0).addShape({ kind: 'rectangle', pinX: 2, pinY: 2, width: 2, height: 1 });
		shape.setUserRow('A', { formula: 'CY(5,"EUR")*2' });
		expect(shape.userRows[0]!.value).toBe(10);
		expect(() => shape.setUserRow('B', { formula: 'User.A&""' })).toThrow(UnsupportedOle2EditError);
	});
});

it('follows texts and truth values in arithmetic', () => {
	const shape = createVsd().page(0).addShape({ kind: 'rectangle', pinX: 2, pinY: 2, width: 2, height: 1 });
	shape.setUserRow('Text', { value: '3' });
	shape.setUserRow('Twice', { formula: 'User.Text*2' });
	shape.setUserRow('Yes', { value: true });
	shape.setUserRow('More', { formula: 'User.Yes+1' });
	shape.setUserRow('Text', { value: '5' });
	shape.setUserRow('Yes', { value: false });
	expect(shape.userRows.map(({ value }) => value)).toEqual(['5', 10, false, 1]);
});
