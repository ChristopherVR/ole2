/**
 * Formula text in the R1C1 notation, converted to and from the A1 notation that
 * the parser and the model use. Files store neither: only the cell a formula is
 * in decides what `R[1]C` means.
 *
 * @module legacy-excel-r1c1
 */
import { XlsFormulaError, parseColumn } from './legacy-excel-formula-parse.js';
import { columnName } from './legacy-excel-workbook-ptg-text.js';

const ROWS = 65536;
const COLS = 256;
/** Parts that contain no reference: text, quoted sheets, other workbooks, errors and numbers. */
const FIXED = `"(?:[^"]|"")*"|'(?:[^']|'')*'|\\[[^\\]'"]*\\][^!'"\\s(),;]*!|#(?:N/A|[A-Z0-9/_]+[!?]|GETTING_DATA)`;
const NUMBER = String.raw`(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?`;
const WORD = String.raw`[\p{L}_\\][\p{L}\p{N}\p{M}_.\\?]*`;
/** What follows a reference; a name, function or sheet goes on instead. */
const END = String.raw`(?![\p{L}\p{N}\p{M}_.\\?(!\[])`;

const CELL = String.raw`(\$?)([A-Z]{1,3})(\$?)(\d{1,7})`;
const FROM_A1 = new RegExp(
	`${FIXED}|(?<area>${CELL}(?::${CELL})?)${END}|(?<cols>(\\$?)([A-Z]{1,3}):(\\$?)([A-Z]{1,3}))${END}|` +
		`(?<rows>(\\$?)(\\d{1,7}):(\\$?)(\\d{1,7}))${END}|${NUMBER}|${WORD}`,
	'giu',
);
const PART = String.raw`(\[-?\d{1,7}\]|\d{1,7})?`;
const FROM_R1C1 = new RegExp(
	`${FIXED}|(?<cell>R${PART}C${PART})${END}|(?<cols>C${PART}(?::C${PART})?)${END}|` +
		`(?<rows>R${PART}(?::R${PART})?)${END}|${NUMBER}|${WORD}`,
	'giu',
);
const A1_CELL = /^([A-Z]{1,3})(\d{1,7})$/i;

/** `formula` as it reads in the cell at `row`/`col`, both zero-based. */
export function toR1C1(formula: string, row: number, col: number): string {
	const part = (letter: string, absolute: string, value: number, base: number): string =>
		absolute ? `${letter}${value + 1}` : value === base ? letter : `${letter}[${value - base}]`;
	const pair = (a: string, b: string): string => (a === b ? a : `${a}:${b}`);
	return formula.replace(FROM_A1, (match, ...rest) => {
		const groups = rest.at(-1) as Record<string, string | undefined>;
		const g = rest as (string | undefined)[];
		const column = (text: string | undefined): number => parseColumn(text!);
		const cell = (at: number): string =>
			part('R', g[at + 2]!, Number(g[at + 3]) - 1, row) + part('C', g[at]!, column(g[at + 1]), col);
		if (groups.area) {
			const inside = (at: number): boolean =>
				column(g[at + 1]) < COLS && Number(g[at + 3]) >= 1 && Number(g[at + 3]) <= ROWS;
			if (!inside(1) || (g[6] !== undefined && !inside(5))) return match;
			return g[6] === undefined ? cell(1) : `${cell(1)}:${cell(5)}`;
		}
		if (groups.cols && column(g[11]) < COLS && column(g[13]) < COLS)
			return pair(part('C', g[10]!, column(g[11]), col), part('C', g[12]!, column(g[13]), col));
		if (groups.rows)
			return pair(part('R', g[15]!, Number(g[16]) - 1, row), part('R', g[17]!, Number(g[18]) - 1, row));
		return match;
	});
}

/** The A1 text of an R1C1 formula in the cell at `row`/`col`, both zero-based. */
export function fromR1C1(formula: string, row: number, col: number): string {
	const place = (text: string | undefined, base: number, size: number): { value: number; mark: string } => {
		const relative = text === undefined || text.startsWith('[');
		const value = text === undefined ? base : relative ? base + Number(text.slice(1, -1)) : Number(text) - 1;
		if (value < 0 || value >= size) throw new XlsFormulaError('formula-reference-out-of-range');
		return { value, mark: relative ? '' : '$' };
	};
	const rowText = (text: string | undefined): string => {
		const { value, mark } = place(text, row, ROWS);
		return `${mark}${value + 1}`;
	};
	const colText = (text: string | undefined): string => {
		const { value, mark } = place(text, col, COLS);
		return `${mark}${columnName(value)}`;
	};
	return formula.replace(FROM_R1C1, (match, ...rest) => {
		const groups = rest.at(-1) as Record<string, string | undefined>;
		const g = rest as (string | undefined)[];
		if (groups.cell) return colText(g[2]) + rowText(g[1]);
		const span = (text: string, a: string, b: string): string => `${a}:${text.includes(':') ? b : a}`;
		if (groups.cols) return span(groups.cols, colText(g[4]), colText(g[5]));
		if (groups.rows) return span(groups.rows, rowText(g[7]), rowText(g[8]));
		// `A1` is no reference in this notation, and no valid name either.
		const next = formula[(rest.at(-3) as number) + match.length];
		if (A1_CELL.test(match) && next !== '(' && next !== '!')
			throw new XlsFormulaError('formula-unknown-name', match);
		return match;
	});
}
