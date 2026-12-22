import { describe, expect, it } from 'vitest';
import { createXls } from '../src/index.js';
import { fromR1C1, toR1C1 } from '../src/legacy-excel-r1c1.js';

describe('R1C1 formula text', () => {
	it('converts both ways, seen from D5', () => {
		const pairs = [
			['A1', 'R[-4]C[-3]'],
			['$A$1', 'R1C1'],
			['D5', 'RC'],
			['$D5', 'RC4'],
			['D$5', 'R5C'],
			['E6:$F$9', 'R[1]C[1]:R9C6'],
			['SUM(D2:D4)*2', 'SUM(R[-3]C:R[-1]C)*2'],
			['A:$C', 'C[-3]:C3'],
			['D:D', 'C'],
			['$B:$B', 'C2'],
			['5:5', 'R'],
			['$1:7', 'R1:R[2]'],
			['IV65536', 'R[65531]C[252]'],
			["'It''s A1'!B2&\"A1\"\"B2\"", "'It''s A1'!R[-3]C[-2]&\"A1\"\"B2\""],
			["Data!A1+Jan:Mar!D5", 'Data!R[-4]C[-3]+Jan:Mar!RC'],
			["[A1.xls]B2!A1", '[A1.xls]B2!R[-4]C[-3]'],
			['LOG10(A1)+1E5+Rate.A1+#REF!+#N/A', 'LOG10(R[-4]C[-3])+1E5+Rate.A1+#REF!+#N/A'],
			['{1,2;3,4}+R_1+Cost', '{1,2;3,4}+R_1+Cost'],
			['SUM(D5#)', 'SUM(RC#)'],
			['ABC1+IW1', 'ABC1+IW1'],
		] as const;
		for (const [a1, r1c1] of pairs) expect(toR1C1(a1, 4, 3)).toBe(r1c1);
		for (const [a1, r1c1] of pairs.slice(0, -1)) expect(fromR1C1(r1c1, 4, 3)).toBe(a1);
		expect(fromR1C1('sum(r[-1]c, c2)', 4, 3)).toBe('sum(D4, $B:$B)');
		for (const bad of ['R[-5]C', 'RC[-4]', 'R65537C1', 'R1C257', 'R0C1', 'A1+1']) expect(() => fromR1C1(bad, 4, 3)).toThrow();
	});

	it('reads and writes cells', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells([1, 2, 3, 4, 5, 6].map((value, i) => ({ row: i >> 1, col: i & 1, value })));
		for (const col of [0, 1]) sheet.setFormulaR1C1(3, col, 'SUM(R1C:R[-1]C)');
		expect([0, 1].map((col) => sheet.cell(3, col).formula)).toEqual(['SUM(A$1:A3)', 'SUM(B$1:B3)']);
		expect([0, 1].map((col) => sheet.cell(3, col).formulaR1C1)).toEqual(['SUM(R1C:R[-1]C)', 'SUM(R1C:R[-1]C)']);
		sheet.cell(3, 1).formulaR1C1 = '=RC[-1]*2';
		document.recalculate();
		expect([0, 1].map((col) => sheet.cell(3, col).value)).toEqual([9, 18]);
		expect(sheet.cell(0, 0).formulaR1C1).toBeUndefined();
	});
});
