import { describe, expect, it } from 'vitest';
import { createXls } from '../src/index.js';

describe('automatic calculation', () => {
	const book = () => {
		const doc = createXls();
		const sheet = doc.sheets[0]!;
		sheet.setCells([
			{ row: 0, col: 0, value: 2 },
			{ row: 1, col: 0, value: 3 },
			{ row: 2, col: 0, formula: 'SUM(A1:A2)' },
			{ row: 3, col: 0, formula: 'A3*10' },
		]);
		return { doc, sheet, total: () => sheet.cell(3, 0).value };
	};
	it('is off until it is asked for', () => {
		const { doc, total } = book();
		expect(total()).toBe(0);
		expect(doc.lastCalculation).toBeUndefined();
		expect(doc.calculateAutomatically()).toMatchObject({ uncalculated: [] });
		expect(total()).toBe(50);
		expect(doc.recalculationRequired).toBe(false);
	});
	it('follows every kind of edit', () => {
		const { doc, sheet, total } = book();
		doc.calculateAutomatically();
		sheet.cell(0, 0).value = 7;
		expect(total()).toBe(100);
		sheet.setCell(1, 0, 'text');
		expect(total()).toBe(70);
		sheet.setFormula(1, 0, 'A1+1');
		expect(total()).toBe(150);
		doc.defineName('Rate', 'Sheet1!$A$1');
		sheet.setFormula(4, 0, 'Rate*2');
		expect(sheet.cell(4, 0).value).toBe(14);
		expect(doc.recalculationRequired).toBe(false);
		doc.calculateAutomatically(false);
		sheet.setCell(0, 0, 1);
		expect(total()).toBe(150);
		expect(doc.recalculationRequired).toBe(true);
		expect(doc.lastCalculation).toBeUndefined();
	});
	it('follows tabs and hidden rows', () => {
		const { doc, sheet } = book();
		const other = doc.addSheet('Other');
		other.setCell(0, 0, 5);
		sheet.setFormula(5, 0, 'SHEET("Other")');
		sheet.setFormula(6, 0, 'SUBTOTAL(109,A1:A2)');
		doc.calculateAutomatically();
		expect([5, 6].map((row) => sheet.cell(row, 0).value)).toEqual([2, 5]);
		doc.moveSheet(1, 0);
		expect(sheet.cell(5, 0).value).toBe(1);
		sheet.setRow(0, { hidden: true });
		expect(sheet.cell(6, 0).value).toBe(3);
	});
	it('uses its options each time and lists what it could not calculate', () => {
		const { doc, sheet } = book();
		let price = 4;
		doc.calculateAutomatically({ resolver: ({ name }) => (name === 'RTD' ? price : undefined) });
		sheet.setFormula(5, 0, 'RTD("feed",,"x")*A1');
		expect(sheet.cell(5, 0).value).toBe(8);
		price = 5;
		sheet.setCell(0, 0, 3);
		expect(sheet.cell(5, 0).value).toBe(15);
		sheet.setFormula(6, 0, 'WEBSERVICE("https://example.invalid/")');
		expect(doc.lastCalculation?.uncalculated).toMatchObject([{ sheet: 0, row: 6, col: 0 }]);
	});
	it('undoes the edit whose calculation fails', () => {
		const { doc, sheet, total } = book();
		let broken = false;
		doc.calculateAutomatically({
			resolver: () => {
				if (broken) throw new Error('no connection');
				return 1;
			},
		});
		sheet.setFormula(5, 0, 'RTD("feed",,"x")');
		const before = doc.getBytes();
		broken = true;
		expect(() => sheet.setCell(0, 0, 100)).toThrow('no connection');
		expect(() => doc.addSheet('New')).toThrow('no connection');
		expect(doc.sheets).toHaveLength(1);
		expect(total()).toBe(50);
		expect(doc.getBytes()).toEqual(before);
		broken = false;
		sheet.setCell(0, 0, 100);
		expect(total()).toBe(1030);
	});
	it('refuses wrong options without turning it on', () => {
		const { doc, sheet, total } = book();
		expect(() => doc.calculateAutomatically({ locale: 'xx-nowhere' })).toThrow('locale');
		sheet.setCell(0, 0, 4);
		expect(total()).toBe(0);
	});
	it('asks the caller about every function of the outside world', () => {
		const doc = createXls();
		const formulas = [
			'CUBEVALUE("m","[a]")', 'CUBEMEMBER("m","[a]")', 'CUBERANKEDMEMBER("m","[a]",1)', 'CUBEMEMBERPROPERTY("m","[a]","p")', 'CUBESET("m","[a]")',
			'CUBESETCOUNT(A1)', 'CUBEKPIMEMBER("m","k",1)', 'RTD("s",,"t")', 'WEBSERVICE("u")', 'STOCKHISTORY("MSFT",45000)',
		];
		formulas.forEach((formula, row) => doc.sheets[0]!.setFormula(row, 1, formula));
		const names: string[] = [];
		const { uncalculated } = doc.recalculate({ resolver: ({ name }) => names.push(name) });
		expect(uncalculated).toEqual([]);
		expect(names).toEqual(formulas.map((formula) => formula.slice(0, formula.indexOf('('))));
		expect(formulas.map((_, row) => doc.sheets[0]!.cell(row, 1).value)).toEqual(formulas.map((_, i) => i + 1));
	});
});
