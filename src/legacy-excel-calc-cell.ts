/**
 * Functions of the formula calculator that tell something about a cell, its sheet or its formula.
 * What they say of the file and its window comes from the workbook; the folder of the file from the
 * option `path`. Cells of another workbook are known when the caller supplied it: Excel gives `#N/A`
 * for them while that workbook is closed.
 *
 * @module legacy-excel-calc-cell
 */
import { definer, type FunctionTable } from './legacy-excel-calc-define.js';
import type { CalcContext, CalcLook } from './legacy-excel-calc-engine.js';
import { E, isError, LinkedMatrix, Matrix, Reference, XlsUncalculated, type Operand, type Scalar } from './legacy-excel-calc-values.js';
import { quoteBookSheet, quoteSheetName } from './legacy-excel-sheet-quote.js';
import { columnName } from './legacy-excel-workbook-ptg.js';

export const CELLS: FunctionTable = new Map();
const def = definer(CELLS);

/** The one stored cell a reference starts with. */
const entryOf = (c: CalcContext, { areas }: Reference) => {
	const area = areas[0]!;
	return c.calculator.entry(area.first, area.r1, area.c1);
};
/** The supplied workbook that a value comes from. */
const linked = (c: CalcContext, value: LinkedMatrix) => {
	const source = c.calculator.workbook.linked?.(value);
	if (!source) throw E.NA;
	return source;
};
def('ISFORMULA', 'L', (c, reference: Reference | LinkedMatrix) => {
	if (reference instanceof Reference) return entryOf(c, reference)?.unit !== undefined;
	const { cell } = linked(c, reference);
	return cell !== undefined && 'formula' in cell && cell.formula !== undefined;
});
def('FORMULATEXT', 'L', (c, reference: Reference | LinkedMatrix) => {
	const { formulaText } = c.calculator.workbook;
	let text: string | undefined;
	let array: boolean;
	if (reference instanceof Reference) {
		const unit = entryOf(c, reference)?.unit;
		if (!unit) throw E.NA;
		const { first, r1, c1 } = reference.areas[0]!;
		array = unit.range !== undefined;
		text = formulaText ? formulaText(first, unit.range?.firstRow ?? r1, unit.range?.firstCol ?? c1) : unit.text;
	} else {
		const { cell } = linked(c, reference);
		if (cell?.formula === undefined) throw E.NA;
		// Its links and names are not known well enough to write them as Excel does.
		if (!isPlain(cell.formula))
			throw new XlsUncalculated('formula-text-of-other-workbook');
		array = cell.arrayRange !== undefined;
		text = cell.formula;
	}
	if (text === undefined) throw new XlsUncalculated('undecoded-formula');
	return array ? `{=${text}}` : `=${text}`;
});
const CELL_TEXT = '(?:(?:[A-Za-z_][\\w.]*|\'(?:[^\'[\\]]|\'\')+\')!)?\\$?[A-Z]{1,3}\\$?\\d+';
const SUMS = new RegExp(`\\b(?:SUM|AVERAGE|COUNT|COUNTA|MIN|MAX|PRODUCT)\\((?:(?:${CELL_TEXT}(?::\\$?[A-Z]{1,3}\\$?\\d+)?|[\\d.]+),?)+\\)`, 'g');
const SINGLE_RESULTS = new RegExp(
	'\\b(?:ROUND|ROUNDUP|ROUNDDOWN|INT|ABS|MOD|SQRT|POWER|EXP|LN|LOG|LOG10|IF|IFERROR|AND|OR|NOT|LEFT|RIGHT|MID|LEN|TRIM|UPPER|LOWER|' +
		'CONCATENATE|TEXT|VALUE|DATE|YEAR|MONTH|DAY|TODAY|NOW|PI|SIN|COS|TAN|ISNUMBER|ISTEXT|ISBLANK|ISERROR|PMT|PV|FV)\\(', 'g',
);
/** Formulas of single cells and usual functions, where Excel 365 has no `@` to add. */
const isPlain = (formula: string): boolean =>
	new RegExp(`^(?:${CELL_TEXT}(?![\\w.])|TRUE|FALSE|[\\s\\d.,()+\\-*/^&=<>%])*$`).test(formula.replace(/"[^"]*"/g, '0').replace(SUMS, '0').replace(SINGLE_RESULTS, '('));

/** Where a workbook is: `C:\data\` and `Book.xls`, undefined when nobody said so. */
interface Place {
	folder: string | undefined;
	file: string | undefined;
}
/** What `CELL` looks at. */
interface Subject {
	row: number;
	col: number;
	sheet: string;
	/** On the sheet of the formula. */
	here: boolean;
	place: Place;
	/** In the workbook that is calculated. */
	own: boolean;
	value(): Scalar;
	look(): CalcLook;
}
function subjectOf(c: CalcContext, reference: Reference | LinkedMatrix | undefined): Subject {
	const { workbook } = c.calculator;
	if (reference instanceof LinkedMatrix) {
		const source = linked(c, reference);
		const { firstRow: row, firstCol: col } = reference.range;
		return {
			row, col, sheet: source.sheet, here: false, own: false, place: source,
			value: () => reference.at(0, 0),
			look: () => source.look() ?? missing(),
		};
	}
	let at: { tab: number; row: number; col: number };
	if (reference) {
		const { first: tab, r1: row, c1: col } = reference.areas[0]!;
		at = { tab, row, col };
	} else {
		// The selected cell of the sheet in front. A chart sheet has none.
		const active = workbook.view?.active();
		if (!active) throw new XlsUncalculated('selected-cell');
		if (active === 'chart') throw E.NA;
		at = active;
	}
	const { tab, row, col } = at;
	return {
		row, col, sheet: workbook.sheets[tab]!.name, here: tab === c.place.tab, own: true, place: workbook.view ?? { folder: undefined, file: undefined },
		value: () => c.calculator.cell(tab, row, col),
		look: () => workbook.appearance?.(tab, row, col) ?? missing(),
	};
}
const missing = (): never => {
	throw new XlsUncalculated('cell-information');
};
def('CELL', 'tL?', (c, kind: string, reference?: Reference | LinkedMatrix) => {
	const name = kind.toLowerCase();
	if (!KINDS.has(name)) throw E.VALUE;
	const { row, col, sheet, here, own, place, value, look } = subjectOf(c, reference);
	switch (name) {
		case 'address': {
			const cell = addressText(c, row, col);
			if (here) return cell;
			const known = place.file === undefined ? undefined : `${quoteBookSheet('', place.file, sheet)}!${cell}`;
			// The text includes the file name.
			return c.outside('CELL', ['address', known ?? `${quoteSheetName(sheet)}!${cell}`], 'file-name', known);
		}
		case 'col':
			return col + 1;
		case 'row':
			return row + 1;
		case 'contents':
			return value() ?? 0;
		case 'type': {
			const content = value();
			return content === null ? 'b' : typeof content === 'string' ? 'l' : 'v';
		}
		case 'filename': {
			const known = place.folder && place.file ? `${place.folder}[${place.file}]${sheet}` : undefined;
			return c.outside('CELL', ['filename', own ? sheet : `[${place.file ?? ''}]${sheet}`], 'file-name', known);
		}
		case 'format':
			return formatCode(look().format);
		case 'color':
			return coloured(look().format) ? 1 : 0;
		case 'parentheses':
			return bracketed(look().format) ? 1 : 0;
		case 'protect':
			return look().locked ? 1 : 0;
		case 'prefix':
			return typeof value() === 'string' ? (PREFIXES[look().align] ?? "'") : '';
		default: {
			const { width, customWidth } = look();
			return c.place.array ? new Matrix(1, 2, [width, !customWidth]) : width;
		}
	}
});
const KINDS = new Set('address col row contents type filename format color parentheses protect prefix width'.split(' '));
const addressText = (c: CalcContext, row: number, col: number): string =>
	c.calculator.workbook.view?.r1c1 ? `R${row + 1}C${col + 1}` : `$${columnName(col)}$${row + 1}`;
const PREFIXES: Record<string, string> = { right: '"', center: '^', centerContinuous: '^', fill: '\\' };
/** A number format without its quoted and escaped text. */
const bare = (format: string): string => format.replace(/"[^"]*"|\\.|[_*]./g, '');
const coloured = (format: string): boolean => {
	const [first = '', second] = bare(format).split(';');
	const colour = /\[(black|blue|cyan|green|magenta|red|white|yellow|color ?\d+)\]/i;
	return second !== undefined && colour.test(/\[<0\]/.test(first) ? first : second);
};
const bracketed = (format: string): boolean => format.replace(/[_*]./g, '').split(';')[0]!.includes('(');
/** The code `CELL("format")` has for a number format. */
function formatCode(format: string): string {
	const first = bare(format).split(';')[0]!;
	const text = first.replace(/\[[^\]]*\]/g, '');
	const suffix = (coloured(format) ? '-' : '') + (bracketed(format) ? '()' : '');
	const date = [...text.toLowerCase().replace(/am\/pm|a\/p/g, 'p').replace(/[^ymdhsp]/g, '')].filter((char, i, all) => char !== all[i - 1]).join('');
	if (date) {
		if (/\[[hms]+\]/i.test(first)) return `G${suffix}`;
		const code = [[/^dmy/, 1], [/^dm$/, 2], [/^my$/, 3], [/^mdy/, 4], [/^md$/, 5], [/^hmsp$/, 6], [/^hmp$/, 7], [/^hms$/, 8], [/^hm$/, 9]] as const;
		const found = code.find(([pattern]) => pattern.test(date));
		return `${found ? `D${found[1]}` : 'G'}${suffix}`;
	}
	if (/general|@|\//i.test(text) || !/[0#?]/.test(text)) return `G${suffix}`;
	const places = /\.([0#?]*)/.exec(text)?.[1]!.length ?? 0;
	const kind = /e[+-]/i.test(text) ? 'S' : text.includes('%') ? 'P' : /\$/.test(format.replace(/\[[^\]]*\]/g, '').split(';')[0]!) ? 'C' : /[0#?],[0#?]/.test(text) ? ',' : 'F';
	return `${kind}${places}${suffix}`;
}
def('SHEET', 'r?', (c, target?: Operand) => {
	if (target === undefined) return c.place.tab + 1;
	if (target instanceof Reference) return target.areas[0]!.first + 1;
	if (target instanceof LinkedMatrix) throw E.NA;
	const name = c.text(c.scalar(target));
	const at = c.calculator.workbook.sheets.findIndex((sheet) => sheet.name.toLowerCase() === name.toLowerCase());
	if (at < 0) throw E.NA;
	return at + 1;
});
def('SHEETS', 'L?', (c, target?: Reference | LinkedMatrix) => {
	if (!target) return c.calculator.workbook.sheets.length;
	if (target instanceof LinkedMatrix) throw E.NA;
	const { first: a, last: b } = target.areas[0]!;
	return b - a + 1;
});

const INFORMATION: Record<string, Scalar> = { release: '16.0', system: 'pcdos', memavail: E.NA, memused: E.NA, totmem: E.NA };
def('INFO', 't', (c, text: string) => {
	const kind = text.toLowerCase();
	const { workbook } = c.calculator;
	if (kind === 'recalc') return workbook.manual ? 'Manual' : 'Automatic';
	if (Object.hasOwn(INFORMATION, kind)) {
		const value = INFORMATION[kind]!;
		if (isError(value)) throw value;
		return value;
	}
	switch (kind) {
		case 'numfile':
			// Chart and macro sheets do not count. Other open workbooks would, and only the caller knows them.
			return c.outside('INFO', [text], 'computer-information', workbook.sheets.filter(({ cells }) => cells).length);
		case 'origin': {
			// The first visible cell of the formula's own sheet.
			const at = workbook.view?.origin(c.place.tab);
			return c.outside('INFO', [text], 'computer-information', at && `$A:${addressText(c, at.row, at.col)}`);
		}
		case 'directory':
		case 'osversion':
			return c.outside('INFO', [text], 'computer-information');
	}
	throw E.VALUE;
});
