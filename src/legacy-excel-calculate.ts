/**
 * Calculates the formulas of a workbook and stores their results: builds the
 * calculator's view of the cells from the record model, runs it, and replaces
 * the cached results that changed.
 *
 * @module legacy-excel-calculate
 */
import { XlsCalculator, type CalcEntry, type CalcSheet, type CalcUnit, type CalcWorkbook } from './legacy-excel-calc-engine.js';
import { XLS_CALC_FUNCTIONS } from './legacy-excel-calc-functions.js';
import { parseCalcTokens, type CalcNode } from './legacy-excel-calc-tokens.js';
import { errorOf, isError, Matrix, XlsUncalculated, type Scalar } from './legacy-excel-calc-values.js';
import { FORMULA, inRange, refU, type CellItem } from './legacy-excel-cell-table.js';
import { parseReferenceText } from './legacy-excel-calc-reference.js';
import { XLS_ADDIN_FUNCTIONS } from './legacy-excel-function-signatures.js';
import { externalBooks } from './legacy-excel-external-books.js';
import { joinRecord, refuse, viewOf } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCellValue, XlsRange, XlsWorkbook } from './legacy-excel-workbook-types.js';

export interface XlsCalculationOptions {
	/** Current time for `NOW` and `TODAY`, in local time. Defaults to the system clock. */
	now?: Date;
	/** Source of `RAND` and `RANDBETWEEN`: numbers from 0 up to but not including 1. */
	random?: () => number;
	/**
	 * How to read dates such as `"1/2/2020"` in text. Excel takes this from the
	 * system's regional settings; without it such formulas are not calculated.
	 */
	dateOrder?: 'mdy' | 'dmy' | 'ymd';
	/** Currency symbol of the regional settings (default `$`). */
	currency?: string;
}

/** A formula whose stored result was left as it was. */
export interface XlsUncalculatedCell {
	/** Tab index. */
	sheet: number;
	row: number;
	col: number;
	/** For example `function-not-supported: CUBEVALUE`, `circular-reference` or `depends-on-uncalculated-cell`. */
	reason: string;
}

export interface XlsCalculationResult {
	/** Formula cells calculated. */
	calculated: number;
	/** Formula cells whose stored result was different. */
	changed: number;
	/** Formulas that kept their stored result. Array formulas are listed once, by their first cell. */
	uncalculated: XlsUncalculatedCell[];
}

interface Target {
	unit: CalcUnit;
	tab: number;
	item: CellItem;
	before: XlsCellValue;
}

const SHRFMLA = 0x04bc;
const ARRAY = 0x0221;

export function calculateWorkbook(
	editor: XlsWorkbookEditor,
	model: XlsWorkbook,
	options: XlsCalculationOptions,
	/** Told about every cell that gets a new result. */
	touched: (tab: number, row: number, col: number) => void,
): XlsCalculationResult {
	const { globals } = editor.stream;
	const precision = globals.find((record) => record.op === 0x000e);
	if (precision && viewOf(precision.data).getUint16(0, true) === 0) refuse('precision-as-displayed');
	const clock = options.now ?? new Date();
	if (!(clock instanceof Date) || Number.isNaN(clock.getTime())) refuse('invalid-calculation-options');
	const random = options.random ?? Math.random;
	const targets: Target[] = [];
	const book: CalcWorkbook = {
		sheets: [],
		names: names(editor),
		units: [],
		...links(editor),
		rules: {
			date1904: model.date1904,
			dateOrder: options.dateOrder,
			currency: options.currency ?? '$',
			year: () => clock.getFullYear(),
		},
		now: () => serial(clock, model.date1904),
		random: () => {
			const value = Number(random());
			if (!(value >= 0 && value < 1)) refuse('invalid-calculation-options');
			return value;
		},
		reference: (text, a1, tab, row, col) => parseReferenceText(text, a1, { tab, row, col }, editor.references),
	};
	const resolve = functionNames(editor);
	model.sheets.forEach((sheet, tab) => {
		const cells = sheet.kind === 'worksheet';
		const out: CalcSheet = {
			name: sheet.name,
			cells,
			rows: new Map(),
			hiddenRows: new Set(sheet.rows.filter((row) => row.hidden).map((row) => row.row)),
			filtered: cells && editor.records(tab, 0x009b).length > 0,
		};
		book.sheets.push(out);
		if (!cells) return;
		const units = sheetUnits(editor, tab, resolve);
		for (const cell of sheet.cells) {
			const found = units.get(cell.row * 256 + cell.col);
			if (found) {
				if (cell.formula !== undefined) found.unit.text ??= cell.formula;
				targets.push({ ...found, tab, before: cell.value });
			}
			if (!found && cell.value === null) continue;
			const { value } = cell;
			const entry: CalcEntry = {
				col: cell.col,
				value: typeof value === 'object' && value ? errorOf(value.error) : value,
				...(found ? { unit: found.unit } : {}),
			};
			const list = out.rows.get(cell.row);
			if (list) list.push(entry);
			else out.rows.set(cell.row, [entry]);
		}
		for (const list of out.rows.values()) list.sort((a, b) => a.col - b.col);
	});
	book.units = [...new Set(targets.map((target) => target.unit))];
	new XlsCalculator(book, XLS_CALC_FUNCTIONS).run();

	const result: XlsCalculationResult = { calculated: 0, changed: 0, uncalculated: [] };
	for (const { unit, tab, row, col } of book.units.map((unit) => ({ unit, ...unit })))
		if (unit.state !== 'done') result.uncalculated.push({ sheet: tab, row, col, reason: unit.reason ?? 'not-calculated' });
	for (const { unit, tab, item, before } of targets) {
		if (unit.state !== 'done') continue;
		result.calculated++;
		const value =
			unit.result instanceof Matrix ? unit.result.get(item.row - unit.row, item.first - unit.col) : unit.result;
		const next = stored(value);
		if (same(before, next)) continue;
		result.changed++;
		editor.setResult(tab, item, next);
		touched(tab, item.row, item.first);
	}
	return result;
}

function stored(value: Scalar): XlsCellValue {
	if (isError(value)) return { error: value.code };
	return value ?? 0;
}

function same(a: XlsCellValue, b: XlsCellValue): boolean {
	if (a && b && typeof a === 'object' && typeof b === 'object') return a.error === b.error;
	return a === b;
}

/** Local time as a serial, in hundredths of a second like Excel's clock. */
function serial(clock: Date, date1904: boolean): number {
	const local = Date.UTC(
		clock.getFullYear(),
		clock.getMonth(),
		clock.getDate(),
		clock.getHours(),
		clock.getMinutes(),
		clock.getSeconds(),
		Math.floor(clock.getMilliseconds() / 10) * 10,
	);
	return local / 86400000 + (date1904 ? 24107 : 25569);
}

type Resolver = (index: number, ixti?: number) => string | undefined;

const lazy = <T>(run: () => T): (() => T) => {
	let value: { done: T } | undefined;
	return () => (value ??= { done: run() }).done;
};

function names(editor: XlsWorkbookEditor): CalcWorkbook['names'] {
	const { globals } = editor.stream;
	const resolve = functionNames(editor);
	return editor.references.names().map(({ at, name, sheet }) => ({
		name,
		...(sheet === undefined ? {} : { tab: sheet }),
		tree: lazy((): CalcNode => {
			const data = joinRecord(globals, at);
			const start = 15 + data[3]! * (data[14]! & 1 ? 2 : 1);
			const end = start + viewOf(data).getUint16(4, true);
			if (end > data.length || end === start) throw new XlsUncalculated('damaged-formula');
			return parseCalcTokens(data.subarray(start, end), data.subarray(end), true, resolve);
		}),
	}));
}

/** Names of add-in and newer functions, as formulas refer to them. */
function functionNames(editor: XlsWorkbookEditor): Resolver {
	const own = editor.references.names();
	const { globals } = editor.stream;
	const books: string[][] = [];
	for (const [at, record] of globals.entries()) {
		if (record.op === 0x01ae) books.push([]);
		if (record.op !== 0x0023) continue;
		const data = joinRecord(globals, at);
		const wide = (data[7]! & 1) !== 0;
		let name = '';
		for (let i = 0; i < data[6]!; i++)
			name += String.fromCharCode(wide ? data[8 + i * 2]! | (data[9 + i * 2]! << 8) : data[8 + i]!);
		books.at(-1)?.push(name);
	}
	const xtis = editor.references.xtis();
	return (index, ixti) => {
		if (ixti !== undefined) {
			const name = books[xtis[ixti]?.book ?? -1]?.[index - 1]?.toUpperCase();
			return name !== undefined && XLS_ADDIN_FUNCTIONS.has(name) ? name : undefined;
		}
		const match = /^_xlfn\.(?:_xlws\.)?(.+)$/i.exec(own[index - 1]?.name ?? '');
		return match?.[1]!.toUpperCase();
	};
}

/** Reads areas from the cached cells of other workbooks. */
function externalCache(editor: XlsWorkbookEditor): (sheet: string) => ((area: XlsRange) => Matrix) | undefined {
	const sheets = new Map<string, Map<number, XlsCellValue>>();
	for (const { index, book } of externalBooks(editor.stream.globals))
		book.sheets.forEach(({ cells }, sheet) => {
			if (!cells) return;
			const values = new Map(cells.map(({ row, col, value }) => [row * 256 + col, value]));
			sheets.set(`${index}:${sheet}`, values);
		});
	return (sheet) => {
		const values = sheets.get(sheet);
		return (
			values &&
			(({ firstRow, lastRow, firstCol, lastCol }) =>
				Matrix.of(lastRow - firstRow + 1, lastCol - firstCol + 1, (r, c) => {
					const value = values.get((firstRow + r) * 256 + firstCol + c) ?? null;
					return typeof value === 'object' && value ? errorOf(value.error) : value;
				}))
		);
	};
}

function links(editor: XlsWorkbookEditor): Pick<CalcWorkbook, 'xti' | 'external'> {
	const xtis = editor.references.xtis();
	const self = editor.references.selfXtis();
	const cache = externalCache(editor);
	return {
		xti: (index) => {
			const item = xtis[index];
			if (!item || !self.has(index)) return undefined;
			if (item.first === 0xffff) return 'deleted';
			return { first: Math.min(item.first, item.last), last: Math.max(item.first, item.last) };
		},
		external: (index, area) => {
			const item = xtis[index];
			// Excel has no 3-D references into other workbooks.
			if (!item || item.first !== item.last) return undefined;
			return cache(`${item.book}:${item.first}`)?.(area);
		},
	};
}

/** Formula units of a worksheet by cell, with shared and array formulas resolved. */
function sheetUnits(
	editor: XlsWorkbookEditor,
	tab: number,
	resolve: Resolver,
): Map<number, { unit: CalcUnit; item: CellItem }> {
	const out = new Map<number, { unit: CalcUnit; item: CellItem }>();
	const shared = new Map<number, { range: XlsRange; tree: () => CalcNode }>();
	const arrays = new Map<number, CalcUnit>();
	const formulas: CellItem[] = [];
	const lotus = editor
		.records(tab, 0x0081)
		.some(({ data }) => data.length >= 2 && (viewOf(data).getUint16(0, true) & 0x4000) !== 0);
	const tokens = (data: Uint8Array, at: number, relative: boolean): (() => CalcNode) =>
		lazy(() => {
			if (lotus) throw new XlsUncalculated('transition-formula-evaluation');
			const size = viewOf(data).getUint16(at, true);
			if (at + 2 + size > data.length) throw new XlsUncalculated('damaged-formula');
			return parseCalcTokens(data.subarray(at + 2, at + 2 + size), data.subarray(at + 2 + size), relative, resolve);
		});
	const unit = (row: number, col: number, tree: () => CalcNode, range?: XlsRange): CalcUnit => ({
		tab,
		row,
		col,
		tree,
		state: 'new',
		result: null,
		...(range ? { range } : {}),
	});
	for (const item of editor.cells(tab).items()) {
		if (item.records[0]!.op !== FORMULA) continue;
		formulas.push(item);
		for (const { op, data } of item.records) {
			if (op !== SHRFMLA && op !== ARRAY) continue;
			const range = refU(data);
			const corner = range.firstRow * 256 + range.firstCol;
			const owner = item.row * 256 + item.first;
			if (op === SHRFMLA) {
				const definition = { range, tree: tokens(data, 8, true) };
				for (const key of [corner, owner]) shared.set(key, definition);
			} else arrays.set(corner, unit(range.firstRow, range.firstCol, tokens(data, 12, false), range));
		}
	}
	for (const item of formulas) {
		const { data } = item.records[0]!;
		const { row, first: col } = item;
		let found: CalcUnit | undefined;
		if (data.length >= 27 && viewOf(data).getUint16(20, true) === 5 && data[22] === 0x01) {
			const key = viewOf(data).getUint16(23, true) * 256 + viewOf(data).getUint16(25, true);
			const array = arrays.get(key);
			const definition = shared.get(key);
			if (array?.range && inRange(array.range, row, col)) found = array;
			else if (definition && inRange(definition.range, row, col)) found = unit(row, col, definition.tree);
		}
		found ??= unit(row, col, tokens(data, 20, false));
		out.set(row * 256 + col, { unit: found, item });
	}
	return out;
}
