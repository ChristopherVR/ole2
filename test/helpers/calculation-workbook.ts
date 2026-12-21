import { readFileSync } from 'node:fs';
import { parseXls, type XlsCellValue } from '../../src/index.js';

/** A formula, Excel's result (rows of results for an array formula) and 1 for an array formula. */
export type CalculationCase = [formula: string, result: XlsCellValue | XlsCellValue[][], array?: 1];

export const CASES = JSON.parse(
	readFileSync(new URL('../fixtures/xls/calculation-results.json', import.meta.url), 'utf8'),
) as CalculationCase[];

const WORDS =
	'apple Banana cherry apple date fig Grape kiwi lemon apple mango Nut olive pear quince a*b x?y ~z TRUE 5'.split(' ');
const DECIMALS = [
	1.5, -2.25, 3.75, 0.1, 0.2, 0.3, 12.5, -7.125, 100.01, 33.333, 2.5, 8.25, -0.5, 6.02, 14.7, 9.99, 3.14159, 2.71828,
	1.41421, 0.57721,
];
const MIXED: XlsCellValue[] = [1, 'two', true, null, { error: '#N/A' }, '6', false, 8.5, '', 10];
const PRIMES = [1, 3, 3, 5, 7, 9, 11, 13, 17, 19, 23, 29, 31, 37, 41, 43, 47, 53, 59, 61];
const DATABASE: XlsCellValue[][] = [
	['Tree', 'Height', 'Age', 'Yield'],
	['Apple', 18, 20, 14],
	['Pear', 12, 12, 10],
	['Cherry', 13, 14, 9],
	['Apple', 14, 15, 10],
	['Pear', 9, 8, 8],
	['Apple', 8, 9, 6],
	['Plum', null, 3, 'n/a'],
];
const CRITERIA: [number, number, XlsCellValue][] = [
	[0, 15, 'Tree'],
	[0, 16, 'Height'],
	[0, 17, 'Height'],
	[1, 15, '=Apple'],
	[1, 16, '>10'],
	[1, 17, '<16'],
	[2, 15, '=Pear'],
	[0, 19, 'Tree'],
	[1, 19, 'Pear'],
	[0, 21, 'Height'],
	[1, 21, '>8'],
];

/** The data sheet `D` the recorded formulas refer to, and an empty sheet `F` for them. */
export function calculationWorkbook() {
	const document = parseXls(
		new Uint8Array(readFileSync(new URL('../fixtures/xls/workbook-blanks.xls', import.meta.url))),
	);
	const data = document.addSheet('D');
	const cells: { row: number; col: number; value: XlsCellValue }[] = [];
	const put = (row: number, col: number, value: XlsCellValue | undefined): void => {
		if (value !== undefined && value !== null) cells.push({ row, col, value });
	};
	for (let i = 0; i < 20; i++) {
		put(i, 0, i + 1);
		put(i, 1, DECIMALS[i]);
		put(i, 2, WORDS[i]);
		put(i, 3, MIXED[i]);
		put(i, 4, 43831 + i * 37.25);
		put(i, 5, PRIMES[i]);
		put(i, 6, i % 3 ? i * i - 7 : null);
		put(i, 7, i ? Math.round((50 + 13.7 * i) * ((i % 4) - 1.3) * 100) / 100 : -1000);
	}
	DATABASE.forEach((row, r) => row.forEach((value, c) => put(r, 10 + c, value)));
	for (const [row, col, value] of CRITERIA) put(row, col, value);
	data.setCells(cells);
	document.defineName('Nums', 'D!$A$1:$A$10');
	document.defineName('Rate', '0.05');
	document.defineName('Twice', 'D!$B$1:$B$5*2');
	return { document, data, sheet: document.addSheet('F') };
}
