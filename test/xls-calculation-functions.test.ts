import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsCellValue, type XlsFunctionCall } from '../src/index.js';

/** Results of formulas in the first column of a new workbook. */
function results(formulas: readonly string[], options: Parameters<ReturnType<typeof createXls>['recalculate']>[0] = {}) {
	const document = createXls();
	const sheet = document.sheets[0]!;
	formulas.forEach((formula, row) => sheet.setFormula(row, 0, formula));
	const { uncalculated } = document.recalculate(options);
	return { document, sheet, uncalculated, values: formulas.map((_, row) => sheet.cell(row, 0).value) };
}

describe('GETPIVOTDATA', () => {
	it('reads the cell of a pivot table that shows a result', () => {
		const document = createXls();
		const data = document.sheets[0]!;
		const rows: XlsCellValue[][] = [['Area', 'Item', 'Units'], ['East', 'Tea', 3], ['West', 'Tea', 4], ['West', 'Milk', 5], ['West', 7, 6], ['North', 'Milk', null]];
		data.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		const source = { sheet: data.name, range: { firstRow: 0, lastRow: 5, firstCol: 0, lastCol: 2 } };
		const sheet = document.addSheet('P');
		sheet.addPivotTable({ name: 'A', row: 3, col: 0, source, rows: ['Area', 'Item'], values: [{ field: 'Units' }, { field: 'Units', function: 'max' }] });
		sheet.addPivotTable({ name: 'B', row: 3, col: 6, source, rows: ['Area'], pages: [{ field: 'Item', item: 'Tea' }], values: [{ field: 'Units' }] });
		const get = (args: string): string => `GETPIVOTDATA(${args})`;
		const formulas: [string, XlsCellValue | undefined][] = [
			[get('"Sum of Units",P!A4'), 18],
			[get('"max of units",P!A4'), 6],
			[get('"Units",P!B6,"Area","west"'), 15],
			[get('"Units",P!A4,"Item","Tea","Area","East"'), 3],
			[get('"Units",P!A4,"Area","West","Item",7'), 6],
			[get('"Max of Units",P!A4,"Area","West"'), 6],
			// The table shows no total of one item over all areas.
			[get('"Units",P!A4,"Item","Tea"'), { error: '#REF!' }],
			[get('"Units",P!A4,"Area","South"'), { error: '#REF!' }],
			[get('"Units",P!A1'), { error: '#REF!' }],
			[get('"Units",P!G4,"Area","West","Item","Tea"'), 4],
			[get('"Units",P!G4,"Item","Milk"'), { error: '#REF!' }],
			[get('"Units",P!G4'), 7],
			[get('"Units",P!H2'), 7],
			[get('"Units",P!A4,"Area","North"'), 0],
		];
		formulas.forEach(([formula], row) => data.setFormula(row, 5, formula));
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(formulas.map(([formula], row) => [formula, data.cell(row, 5).value])).toEqual(formulas);
	});
});

/** Results of Excel 16 for formulas whose last digits depend on its own methods. */
const ITERATED = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-iterations.json', import.meta.url), 'utf8')) as {
	formulas: [formula: string, value: number | string][];
	restarts: [formula: string, value: number | string][];
};
describe('functions that approximate', () => {
	it('follow the iterations and approximations of Excel', () => {
		const formulas = ITERATED.formulas;
		const { values } = results(formulas.map(([formula]) => formula));
		const wrong: unknown[] = [];
		const equal = new Map<string, [equal: number, all: number]>();
		formulas.forEach(([formula, expected], i) => {
			const value = values[i];
			const name = formula.slice(0, formula.indexOf('('));
			const count = equal.get(name) ?? [0, 0];
			equal.set(name, count);
			count[1]++;
			if (typeof expected === 'string') {
				if ((value as { error?: string }).error !== expected) wrong.push([formula, expected, value]);
				else count[0]++;
				return;
			}
			// The exponential and power functions of JavaScript engines differ in the last digits.
			const allowed = name === 'YIELD' || name === 'RATE' ? 1e-12 : 1e-13;
			if (!(Math.abs((value as number) - expected) <= allowed * Math.max(1e-3, Math.abs(expected)))) wrong.push([formula, expected, value]);
			else if (Math.abs((value as number) - expected) <= 1e-14 * Math.abs(expected)) count[0]++;
		});
		expect(wrong).toEqual([]);
		for (const [name, [same, all]] of equal) expect([name, same / all > 0.75]).toEqual([name, true]);
	});
	it('refuse arguments outside their range', () => {
		expect(results(['BESSELY(0,1)', 'BESSELK(-1,1)', 'BESSELJ(1,-1)', 'BESSELJ(134217728,0)']).values).toEqual(Array(4).fill({ error: '#NUM!' }));
	});
	it('start again as Excel does when the first steps lead to no rate', () => {
		const { values, uncalculated } = results(ITERATED.restarts.map(([formula]) => formula));
		const refused = new Set(uncalculated.map(({ row }) => row));
		expect(new Set(uncalculated.map(({ reason }) => reason))).toEqual(new Set(['no-convergence']));
		expect(refused.size).toBeLessThan(12);
		const wrong = ITERATED.restarts.filter(([, expected], row) => {
			if (refused.has(row)) return false;
			const value = values[row];
			if (typeof expected === 'string') return (value as { error?: string }).error !== expected;
			return !(Math.abs((value as number) - expected) <= 1e-11 * Math.max(1, Math.abs(expected)));
		});
		expect(wrong).toEqual([]);
	});
	it('leave a rate alone when only rounding decides whether Excel finds it', () => {
		const { uncalculated } = results(['IRR({-380.69,-58.28,-933.73,40.59,422.35,-38.53},0.1)', 'IRR({-1365.14,279.44,-1423.61,-952.45,-475.98,214.21},0.1)']);
		expect(uncalculated.map(({ reason }) => reason)).toEqual(['no-convergence', 'no-convergence']);
	});
});

describe('criteria that are formulas', () => {
	const rows: XlsCellValue[][] = [
		['Tree', 'Height', 'Age', 'Yield'],
		['Apple', 18, 20, 14],
		['Pear', 12, 12, 10],
		['Cherry', 13, 14, 9],
		['Apple', 14, 15, 10],
		['Pear', 9, 8, 8],
		['Apple', 8, 9, 6],
		['Plum', null, 3, 'n/a'],
	];
	it('are calculated for every record, as in Excel', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells(rows.flatMap((line, row) => line.map((value, col) => ({ row, col, value }))));
		sheet.setCell(1, 25, 1);
		// Number of records and sum of Age that Excel 16 returns.
		const cases: [string, number, number][] = [
			['B2>12', 3, 49],
			['$B$2>12', 7, 81],
			['AND(B2>10,C2<15)', 2, 26],
			['B2>AVERAGE($B$2:$B$8)', 3, 49],
			['B2>AVERAGE(B2:B8)', 5, 69],
			['C2>C1', 3, 38],
			['B2/0>1', 0, 0],
			['"TRUE"', 7, 81],
			['"x"', 0, 0],
			['B2:B8>12', 0, 0],
			['COUNTIF($A$2:A2,A2)=1', 4, 49],
			['INDIRECT("B2")>12', 7, 81],
			['ISBLANK(B2)', 1, 3],
			// References to cells beside the records do not work.
			['Z2>0', 0, 0],
			['TYPE(Z2)', 7, 81],
			['$Z$2', 7, 81],
			['B1="Height"', 0, 0],
		];
		cases.forEach(([formula], i) => {
			const row = 20 + i * 3;
			sheet.setCells([
				{ row, col: 0, value: 'Rule' },
				{ row: row + 1, col: 0, formula },
				{ row, col: 5, formula: `DCOUNTA(A1:D8,"Tree",A${row + 1}:A${row + 2})` },
				{ row, col: 6, formula: `DSUM(A1:D8,"Age",A${row + 1}:A${row + 2})` },
			]);
		});
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(cases.map(([formula], i) => [formula, sheet.cell(20 + i * 3, 5).value, sheet.cell(20 + i * 3, 6).value])).toEqual(cases);
	});
});

describe('arrays that spill in later versions', () => {
	it('are held in array formulas of a fixed size', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setCells([3, 1, 2, 3].map((value, row) => ({ row, col: 0, value })));
		sheet.setArrayFormula({ firstRow: 0, lastRow: 3, firstCol: 2, lastCol: 2 }, 'SORT(UNIQUE(A1:A4),1,-1)');
		sheet.setFormula(5, 0, 'SUM(C1#)+ROWS(C1#)');
		sheet.setFormula(6, 0, 'IFERROR(FILTER(A1:A4,A1:A4>9),"none")');
		sheet.setFormula(7, 0, 'FILTER(A1:A4,A1:A4>9)');
		const check = (item: typeof document): void => {
			const cells = item.sheets[0]!;
			expect([0, 1, 2, 3].map((row) => cells.cell(row, 2).value)).toEqual([3, 2, 1, { error: '#N/A' }]);
			expect(cells.cell(5, 0).formula).toBe('SUM(C1#)+ROWS(C1#)');
			expect(cells.cell(0, 2).formula).toBe('SORT(UNIQUE(A1:A4),1,-1)');
			// #CALC! in Excel, which stores it as #VALUE!.
			expect([6, 7].map((row) => cells.cell(row, 0).value)).toEqual(['none', { error: '#VALUE!' }]);
		};
		expect(document.recalculate().uncalculated).toEqual([]);
		expect(sheet.cell(5, 0).value).toEqual({ error: '#N/A' });
		check(document);
		check(parseXls(document.serialize()));
	});
});

describe('results from outside the workbook', () => {
	it('runs the example of the Excel guide', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		sheet.setFormula(0, 0, 'A2+1');
		sheet.setFormula(1, 0, 'MIN(A1,50)');
		sheet.setFormula(2, 0, 'LEN(WEBSERVICE("https://example.com/"))');
		const pages = new Map([['https://example.com/', '<html/>']]);
		document.setIteration({ iterate: true, maxIterations: 100, maxChange: 0.001 });
		const { uncalculated: left } = document.recalculate({
			resolver: ({ name, args }) => (name === 'WEBSERVICE' ? pages.get(String(args[0])) : undefined),
		});
		expect(left).toEqual([]);
		expect([0, 1, 2].map((row) => sheet.cell(row, 0).value)).toEqual([51, 50, 7]);
	});

	it('come from the resolver of the caller', () => {
		const calls: XlsFunctionCall[] = [];
		const resolver = (call: XlsFunctionCall): XlsCellValue | XlsCellValue[][] | undefined => {
			calls.push(call);
			if (call.name === 'WEBSERVICE') return '<r><a>5</a><a>7</a></r>';
			if (call.name === 'CUBEVALUE') return { error: '#N/A' };
			if (call.name === 'RTD') return [[1, 2]];
			return undefined;
		};
		const { document, sheet, uncalculated, values } = results(
			['SUMPRODUCT(FILTERXML(WEBSERVICE("https://example.com/"),"//a"))', 'CUBEVALUE("c","[m]")', 'RTD("server",,"topic",A1)', 'INFO("directory")', 'INFO("release")'],
			{ resolver },
		);
		expect(values).toEqual([12, { error: '#N/A' }, 1, 0, '16.0']);
		expect(uncalculated).toEqual([{ sheet: 0, row: 3, col: 0, reason: 'computer-information' }]);
		expect(calls.find((call) => call.name === 'RTD')).toEqual({ name: 'RTD', args: ['server', null, 'topic', 12], sheet: 0, row: 2, col: 0 });
		sheet.setCell(3, 0, null);
		expect(document.recalculate().uncalculated.map((item) => item.reason)).toContain('function-not-supported: WEBSERVICE');
		for (const bad of [Number.NaN, [[1], [1, 2]], [], { error: '#OTHER!' }, 'x'.repeat(40000), () => 1])
			expect(() => document.recalculate({ resolver: () => bad as unknown as XlsCellValue })).toThrow('invalid-resolver-result');
	});
});

const SMOOTHED = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-smoothing.json', import.meta.url), 'utf8')) as {
	formulas: [formula: string, value: number | string][];
};
describe('exponential smoothing', () => {
	it('equals Excel wherever it is calculated', () => {
		const doc = createXls();
		const sheet = doc.sheets[0]!;
		sheet.setCells(SMOOTHED.formulas.map(([formula], row) => ({ row, col: 0, formula })));
		const refused = new Map(doc.recalculate().uncalculated.map(({ row, reason }) => [row, reason]));
		expect(new Set(refused.values())).toEqual(new Set(['undocumented-algorithm']));
		const wrong: unknown[] = [];
		SMOOTHED.formulas.forEach(([formula, expected], row) => {
			if (refused.has(row)) return;
			const { value } = sheet.cell(row, 0);
			if (typeof expected === 'string') {
				if ((value as { error?: string }).error !== expected) wrong.push([formula, expected, value]);
				return;
			}
			// A series of two values is met exactly; Excel then returns what its rounding leaves.
			const scale = Math.max(...formula.slice(formula.indexOf('{') + 1, formula.indexOf('}')).split(';').map((item) => Math.abs(Number(item))));
			const allowed = 1e-11 * Math.abs(expected) + 1e-14 * Math.max(1, scale);
			if (!(Math.abs((value as number) - expected) <= allowed)) wrong.push([formula, expected, value]);
		});
		expect(wrong).toEqual([]);
		expect(refused.size / SMOOTHED.formulas.length).toBeLessThan(0.1);
	});
	it('finds the season of a series as Excel does, or says that it is not known', () => {
		const { series } = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-seasons.json', import.meta.url), 'utf8')) as { series: [season: number, forecast: number, values: number[]][] };
		const doc = createXls();
		const sheet = doc.sheets[0]!;
		sheet.setCells(Array.from({ length: 420 }, (_, row) => ({ row, col: 0, value: row + 1 })));
		const [wrong, found]: [unknown[], number[]] = [[], []];
		series.forEach(([season, forecast, values], i) => {
			const end = values.length;
			sheet.setCells(Array.from({ length: 420 }, (_, row) => ({ row, col: 1, value: values[row] ?? null })));
			sheet.setFormula(0, 3, `FORECAST.ETS.SEASONALITY(B1:B${end},A1:A${end})`);
			sheet.setFormula(1, 3, `FORECAST.ETS(${end + 2},B1:B${end},A1:A${end})`);
			const { uncalculated } = doc.recalculate();
			if (uncalculated.length) {
				if (uncalculated.some(({ reason }) => reason !== 'undocumented-algorithm')) wrong.push([i, uncalculated]);
				return;
			}
			found.push(end);
			const [own, next] = [sheet.cell(0, 3).value, sheet.cell(1, 3).value as number];
			if (own !== season || !(Math.abs(next - forecast) <= 1e-9 * Math.abs(forecast))) wrong.push([i, season, own, forecast, next]);
		});
		expect(wrong).toEqual([]);
		expect(found.length / series.length).toBeGreaterThan(0.6);
		expect(found.some((length) => length > 300)).toBe(true);
	});
	it('asks the caller where the season or the step that Excel finds is not known', () => {
		const doc = createXls();
		const sheet = doc.sheets[0]!;
		const values = '{3;5;4;8;7}';
		const bent = '{10;14;9;15;12;13;18;12;19;17;15;22}';
		const formulas = [
			`FORECAST.ETS(7,${values},{1;2.2;3;4;5},0)`, // uneven
			`FORECAST.ETS(9,${values},{1;4;9;16;25},0)`,
			`FORECAST.ETS(400,${values},{43466;43497;43527;43555;43586},0)`, // a day beside the month, before the end
			`FORECAST.ETS(6,${values},{1;2;3;4;5},0)`,
			`FORECAST.ETS(13,${bent},{1;2;3;4;5;6;7;8;9;10;11;12},3)`,
		];
		formulas.forEach((formula, row) => sheet.setFormula(row, 0, formula));
		const asked = doc.recalculate().uncalculated;
		expect(asked.map(({ row, reason }) => [row, reason])).toEqual([0, 1, 2].map((row) => [row, 'undocumented-algorithm']));
		expect(doc.recalculate({ resolver: ({ name }) => (name.startsWith('FORECAST') ? 42 : undefined) }).uncalculated).toEqual([]);
		expect([0, 1, 2].map((row) => sheet.cell(row, 0).value)).toEqual([42, 42, 42]);
	});
});

describe('lookups and searches', () => {
	it('take a tilde away and the next character as it is', () => {
		const measured: [formula: string, value: XlsCellValue][] = [
			['MATCH("~x",{"~~";"x";"~x"},0)', 2],
			['MATCH("~",{"x~";"~";"~~x"},0)', { error: '#N/A' }],
			['MATCH("~~",{"a*";"~~";"~"},0)', 3],
			['VLOOKUP("X~a",{"x";"a~x";"xa";"X~a"},1,FALSE)', 'xa'],
			['HLOOKUP("?~",{"aa","~?","?","a~"},1,FALSE)', '?'],
			['SEARCH("~~ax","xxX?x~ax*a?~")', 6],
			['SEARCH("X~","?***xx~ax*a?~")', 5],
			['SEARCH("~","*X?~a~x~ax*a?~")', 1],
		];
		expect(results(measured.map(([formula]) => formula)).values).toEqual(measured.map(([, value]) => value));
	});
	it('take a tilde the same way in criteria that have a wildcard, and as it is in others', () => {
		const document = createXls();
		const sheet = document.sheets[0]!;
		['x', '~x', 'a~x', '~~x', '*', '~*', '?', '~?', 'ax', 'a~', '~', 'a*', 'a?x', 'xa', 'aa', '~~', 'a~~x', '~a', 'x~', 'xax', 'ax~'].forEach((value, row) => sheet.setCell(row, 0, value));
		const measured: [criterion: string, count: number][] = [['<>~aX*', 19], ['a*~', 8], ['<>*a~X', 19], ['=~*~', 1], ['=**~', 21], ['=?~', 4], ['~a?X', 2], ['=?~a', 3], ['~x', 1]];
		measured.forEach(([text], row) => sheet.setFormula(row, 2, `COUNTIF(A1:A21,"${text}")`));
		document.recalculate();
		expect(measured.map(([text], row) => [text, sheet.cell(row, 2).value])).toEqual(measured);
	});
	it('find the first of equal values in a falling list, and refuse pairs without numbers', () => {
		const measured: [formula: string, value: XlsCellValue][] = [
			['MATCH(3,{3,3,3,3,"a"},-1)', 1],
			['MATCH(TRUE,{3,TRUE,TRUE,3,3},-1)', 2],
			['MATCH(3,{1,TRUE,6,3},-1)', { error: '#N/A' }],
			['MATCH(4,{9,5,"a",3,7},-1)', 2],
			['SUMXMY2({5},{TRUE})', { error: '#DIV/0!' }],
			['SUMX2MY2({3,TRUE},{"5",3})', 0],
			['SUMX2PY2({"a"},{6})', { error: '#DIV/0!' }],
			['CHITEST({TRUE,TRUE},{3,7})', { error: '#DIV/0!' }],
		];
		expect(results(measured.map(([formula]) => formula)).values).toEqual(measured.map(([, value]) => value));
	});
});

describe('days, depreciation and distributions at their edges', () => {
	it('equal Excel', () => {
		const asked = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-dates-and-depreciation.json', import.meta.url), 'utf8')) as [formula: string, value: number | string][];
		const { values, uncalculated } = results(asked.map(([formula]) => formula));
		expect(uncalculated).toEqual([]);
		const off = asked.filter(([, expected], i) => {
			const value = values[i];
			if (typeof expected === 'string' || typeof value !== 'number') return (value as { error?: string }).error !== expected;
			return !(Math.abs(value - expected) <= 1e-9 * Math.abs(expected) + 1e-300);
		});
		expect(off).toEqual([]);
	});
	it('move the dates of securities with 1904 dates as Excel does', () => {
		const measured: [formula: string, value: number][] = [
			['PRICE(DATE(2005,2,28),DATE(2011,4,30),0.105,0.1347,100,4,0)', 87.68190392692063],
			['YIELD(DATE(2001,1,30),DATE(2004,5,30),0.0961,86.108,100,2,1)', 0.15051290348639937],
			['DURATION(DATE(2005,2,28),DATE(2011,4,30),0.105,0.1347,4,0)', 4.449876443716655],
			['COUPPCD(DATE(2013,4,1),DATE(2017,8,28),2,2)', 39870],
			['COUPNCD(DATE(2006,4,31),DATE(2008,12,30),4,1)', 37435],
			['COUPDAYSNC(DATE(2015,8,31),DATE(2017,7,30),2,4)', 149],
			['YEARFRAC(DATE(2009,12,31),DATE(2016,4,28),1)', 6.323816973015252],
			['DISC(DATE(2020,12,31),DATE(2024,10,30),98.661,100,1)', 0.0034958523945675516],
			['PRICEMAT(DATE(2009,12,31),DATE(2016,4,28),DATE(2009,12,31)-655,0.1404,0.047,1)', 139.76014920630945],
			['ODDLPRICE(DATE(1999,4,28),DATE(1999,4,28)+113,DATE(1999,4,28)-60,0.1187,0.0169,100,1,0)', 103.12971863335272],
			['AMORDEGRC(6367,DATE(2003,7,31),DATE(2003,7,31)+236,203,0,0.15,1)', 1544],
		];
		const document = createXls({ date1904: true });
		const sheet = document.sheets[0]!;
		measured.forEach(([formula], row) => sheet.setFormula(row, 0, formula));
		expect(document.recalculate().uncalculated).toEqual([]);
		measured.forEach(([formula, value], row) => expect(sheet.cell(row, 0).value, formula).toBeCloseTo(value, 9));
	});
	it('give the parts of complex numbers as Excel does', () => {
		const shown = (value: unknown): string => (typeof value === 'object' && value ? (value as { error: string }).error : String(value));
		const measured: [formula: string, text: string][] = [
			['IMSIN("1+0.000001i")', '0.841470984808317+5.40302305853684E-07i'],
			['IMSIN("0.000000001+0.000000002i")', '0.000000001+1.99999994343614E-09i'],
			['IMCOS("1+20i")', '131067936.903438-204126217.387996i'],
			['IMSINH("0.000001+1i")', '5.4030230586823E-07+0.841470984808317i'],
			['IMTAN("-0.79+9.75i")', '-6.79624778233451E-09+1.00000000006255i'],
			['IMTAN("1+800i")', 'i'],
			['IMCOT("1.95+8.12i")', '-1.21766649633898E-07-0.999999871476149i'],
			['IMCOT("0")', '#NUM!'],
			['IMSEC("1+800i")', '0'],
			['IMCSCH("354+1i")', '1.96526094168804E-154-3.06071257154752E-154i'],
			['IMCSCH("355+1i")', '-7.2297909698426E-155+1.12597323040731E-154i'],
			['IMEXP("-10.38+8.73i")', '-0.0000238503769751205+0.0000198769179771164i'],
			['IMEXP("800+1i")', '9.71297746009434E+307+1.51270661257499E+308i'],
			['IMEXP("800")', '#NUM!'],
			['IMSIN("134217728")', '#NUM!'],
			['COMPLEX(0.0000123456789012345,1)', '0.0000123456789012345+i'],
			['COMPLEX(0,0.00001)', '0.00001i'],
			['IMPOWER("6i",-1)', '1.02095704575718E-17-0.166666666666667i'],
		];
		const document = createXls();
		const sheet = document.sheets[0]!;
		measured.forEach(([formula], row) => sheet.setFormula(row, 0, formula));
		expect(document.recalculate().uncalculated).toEqual([]);
		measured.forEach(([formula, text], row) => expect(shown(sheet.cell(row, 0).value), formula).toBe(text));
	});
	it('leaves CRITBINOM open where the last digit of a sum decides', () => {
		const { values, uncalculated } = results(['CRITBINOM(3,0.5,0.5)', 'CRITBINOM(20,0.3,0.7)', 'BINOM.INV(12,0.25,0.95)']);
		expect(uncalculated.map(({ row, reason }) => [row, reason])).toEqual([[0, 'undocumented-algorithm']]);
		expect(values.slice(1)).toEqual([7, 6]);
	});
});

const DIGITS = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-digits.json', import.meta.url), 'utf8')) as [formula: string, value: number][];
describe('last digits', () => {
	it('of WEIBULL and FISHERINV follow the steps of Excel', () => {
		const measured: [formula: string, value: number | string][] = [
			['WEIBULL(8.14,11.41,9.08,FALSE)', 0.30221513422384383],
			['WEIBULL(67.24,3.69,21.16,FALSE)', 4.447337211753474E-31],
			['WEIBULL(69.57,0.58,15.51,TRUE)', 0.9081947470629893],
			['WEIBULL(1.32,5.63,13.5,FALSE)', 8.810198279544298E-06],
			['WEIBULL(45.18,8.99,11.79,TRUE)', 1],
			['WEIBULL(27.52,9.97,6.52,FALSE)', 0],
			['WEIBULL(32.61,2.52,28.13,TRUE)', 0.7657180875724379],
			['WEIBULL(49.87,5.34,18.17,TRUE)', 1],
			['WEIBULL(64.66,9.93,35.19,TRUE)', 1],
			['FISHERINV(4.0949)', 0.9994452151906608],
			['FISHERINV(0.487)', 0.45183212856799526],
			['FISHERINV(5.8742)', 0.9999841962091796],
			['FISHERINV(0.1555)', 0.15425866200590416],
			['FISHERINV(-3.2192)', -0.9968071792505827],
			['FISHERINV(-1.0752)', -0.791412298906474],
			['FISHERINV(1000)', 1],
			['WEIBULL(1000,300,0.1,TRUE)', '#NUM!'],
			['WEIBULL(1000,50,1E+100,FALSE)', '#NUM!'],
			['WEIBULL(0,300,0.00001,FALSE)', '#DIV/0!'],
			['WEIBULL(0,2,1,FALSE)', 0],
		];
		const { values } = results(measured.map(([formula]) => formula));
		expect(values.map((value) => (typeof value === 'number' ? value : (value as { error: string }).error))).toEqual(measured.map(([, value]) => value));
	});
	it('of payments follow the steps of Excel, and rates it refuses are errors', () => {
		const asked = JSON.parse(readFileSync(new URL('./fixtures/xls/workbook-payments.json', import.meta.url), 'utf8')) as [formula: string, value: number | string][];
		const { values } = results(asked.map(([formula]) => formula));
		const off: unknown[] = [];
		let exact = 0;
		asked.forEach(([formula, expected], i) => {
			const value = values[i];
			if (typeof expected === 'string') {
				if ((value as { error?: string }).error !== expected) off.push([formula, expected, value]);
				else exact++;
			} else if (value === expected) exact++;
			else if (!(Math.abs((value as number) - expected) <= 1e-15 * Math.abs(expected))) off.push([formula, expected, value]);
		});
		expect(off).toEqual([]);
		expect(exact / asked.length).toBeGreaterThan(0.99);
	});
	it('follow the steps of Excel', () => {
		const { values } = results(DIGITS.map(([formula]) => formula));
		const exact = new Map<string, number>();
		const off: unknown[] = [];
		DIGITS.forEach(([formula, expected], i) => {
			const name = formula.slice(0, formula.indexOf('('));
			const value = values[i] as number;
			if (value === expected) exact.set(name, (exact.get(name) ?? 0) + 1);
			else if (!(Math.abs(value - expected) <= 1e-13 * Math.abs(expected))) off.push([formula, expected, value]);
		});
		expect(off).toEqual([]);
		// `Math.exp` and `Math.log` differ between JavaScript engines in the last digit: Bun gets all 40, Node.js 24 gets 39.
		expect(exact.get('POWER')).toBeGreaterThanOrEqual(39);
		for (const name of ['FV', 'PV', 'VAR', 'VARP', 'STDEV', 'STDEVP', 'DEVSQ', 'PERCENTILE', 'DDB', 'FORECAST']) expect([name, exact.get(name)]).toEqual([name, 40]);
		for (const name of ['DB', 'NORMDIST']) expect(exact.get(name)).toBeGreaterThan(35);
	});
});
