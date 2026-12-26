/**
 * Calculates the formulas of a workbook and stores their results: builds the
 * calculator's view of the cells from the record model, runs it, and replaces
 * the cached results that changed.
 *
 * @module legacy-excel-calculate
 */
import { CalcContext, XlsCalculator, type CalcEntry, type CalcLook, type CalcSheet, type CalcUnit, type CalcView, type CalcWorkbook } from './legacy-excel-calc-engine.js';
import { XLS_CALC_FUNCTIONS } from './legacy-excel-calc-functions.js';
import { parseCalcTokens, type CalcNode } from './legacy-excel-calc-tokens.js';
import { errorOf, isError, Matrix, Reference, XlsUncalculated, type Operand, type Scalar, type XlsCalcError } from './legacy-excel-calc-values.js';
import { displayedValue } from './legacy-excel-calc-format.js';
import { FORMULA, inRange, refU, type CellItem } from './legacy-excel-cell-table.js';
import { compileFormula } from './legacy-excel-formula-compile.js';
import { XlsFormulaError } from './legacy-excel-formula-parse.js';
import { parseReferenceText } from './legacy-excel-calc-reference.js';
import { XLS_ADDIN_FUNCTIONS } from './legacy-excel-function-signatures.js';
import { ENGLISH, xlsLocale, type XlsLocaleInput } from './legacy-excel-locale.js';
import { calcLinks, updateLinks, type XlsLinkedWorkbook } from './legacy-excel-calc-links.js';
import { bookName, externalBooks } from './legacy-excel-external-books.js';
import { toR1C1 } from './legacy-excel-r1c1.js';
import { folderOf, type FormulaTextOptions } from './legacy-excel-workbook-globals.js';
import { joinRecord, refuse, viewOf, XlsRefusal } from './legacy-excel-stream-model.js';
import { pivotLookup } from './legacy-excel-pivot-lookup.js';
import type { PivotStreams } from './legacy-excel-pivots.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCellValue, XlsErrorCode, XlsRange, XlsWorkbook } from './legacy-excel-workbook-types.js';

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
	/** Currency symbol of the regional settings (default that of `locale`, or `$`). */
	currency?: string;
	/**
	 * Regional settings of Windows for the calculation: a region such as `de-DE`, or settings. They
	 * decide how numbers and dates are written in and read from text, and how `TEXT` reads a format.
	 * Without them English names and separators are used and dates such as `1/2/2020` are not read.
	 */
	locale?: XlsLocaleInput;
	/**
	 * Where the workbook is, such as `C:\\data\\Book.xls` or a URL. `CELL("filename")`, `CELL("address")` of
	 * another sheet and `FORMULATEXT` of a formula with links show it. A name without a folder is a
	 * workbook that was not saved yet, so it has no `CELL("filename")`.
	 */
	path?: string;
	/**
	 * Gives the results of functions that need something outside the workbook: VBA and add-in
	 * functions, `WEBSERVICE`, `RTD`, `CUBEVALUE` and the like, and what `INFO` and `CELL` tell of the
	 * computer and the file. It goes before what `path` and the file itself say. Without
	 * it, or where it returns undefined, such formulas keep their stored results. Nothing is ever
	 * loaded by the calculation itself, and the result has to be there at once.
	 */
	resolver?: (call: XlsFunctionCall) => XlsCellValue | XlsCellValue[][] | undefined;
	/**
	 * Gives the workbooks that formulas refer to, such as `parseXls(bytes).workbook`, by the path in
	 * `workbook.externalBooks`. The values the file keeps of them are updated first, as by Excel's
	 * "Update values". For other workbooks, where it returns undefined, the kept values are used.
	 */
	externalWorkbook?: (path: string) => XlsLinkedWorkbook | undefined;
}

/** A function the caller is asked to calculate. */
export interface XlsFunctionCall {
	name: string;
	/** Values of the arguments; ranges and arrays as rows. */
	args: (XlsCellValue | XlsCellValue[][])[];
	/** The formula's cell. */
	sheet: number;
	row: number;
	col: number;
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
const TABLE = 0x0236;

export function calculateWorkbook(
	editor: XlsWorkbookEditor,
	model: XlsWorkbook,
	options: XlsCalculationOptions,
	/** Told about every cell that gets a new result. */
	touched: (tab: number, row: number, col: number) => void,
	/** Streams of the pivot cache storage. */
	streams: PivotStreams = () => undefined,
	/** Reads the workbook again with other formula text, for `FORMULATEXT`. */
	readText?: (text: FormulaTextOptions) => XlsWorkbook,
): XlsCalculationResult {
	const { iterate, maxIterations, maxChange, precisionAsDisplayed } = model.calculation;
	const xf = precisionAsDisplayed ? cellFormats(model) : undefined;
	const clock = options.now ?? new Date();
	if (!(clock instanceof Date) || Number.isNaN(clock.getTime())) refuse('invalid-calculation-options');
	const file = fileOf(options.path);
	const locale = options.locale === undefined ? ENGLISH : xlsLocale(options.locale);
	const random = options.random ?? Math.random;
	const targets: Target[] = [];
	const book: CalcWorkbook = {
		sheets: [],
		names: [],
		units: [],
		...(iterate ? { iteration: { count: Math.max(1, Math.min(maxIterations, 32767)), change: maxChange } } : {}),
		...(xf ? { displayed: (value: number, tab: number, row: number, col: number) => displayedValue(value, xf(tab, row, col)) } : {}),
		xti: () => undefined,
		pivot: pivotLookup(editor, streams),
		rules: {
			date1904: model.date1904,
			dateOrder: options.dateOrder ?? (options.locale === undefined ? undefined : locale.dateOrder),
			currency: options.currency ?? locale.currency,
			locale,
			regional: options.locale !== undefined,
			year: () => clock.getFullYear(),
		},
		manual: manual(editor),
		appearance: appearance(model),
		view: viewOfWorkbook(editor, model, file),
		...(options.resolver ? { outside: outside(options.resolver) } : {}),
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
	const { externalWorkbook } = options;
	/** Workbooks that count as open, by path. */
	const opened = new Map<string, XlsLinkedWorkbook>();
	const supply = externalWorkbook && ((path: string) => {
		const source = externalWorkbook(path);
		if (source !== undefined) opened.set(path, source);
		return source;
	});
	const fresh = supply ? updateLinks(editor, book.units, names(editor), supply) : undefined;
	Object.assign(book, calcLinks(editor, fresh), { names: names(editor) });
	book.linked = linkedCells(editor, opened, file.folder);
	if (readText) book.formulaText = formulaTexts(readText, opened, file.folder, book.view!.r1c1);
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

/** The workbook as calculations on its stored values see it. */
function storedBook(editor: XlsWorkbookEditor, model: XlsWorkbook, known: CalcWorkbook['names'], now?: Date): CalcWorkbook {
	const none = (): never => {
		throw new XlsUncalculated('not-a-stored-value');
	};
	return {
		sheets: model.sheets.map((sheet) => {
			const rows = new Map<number, CalcEntry[]>();
			for (const { row, col, value } of sheet.cells) {
				if (value === null) continue;
				const entry = { col, value: typeof value === 'object' ? errorOf(value.error) : value };
				const list = rows.get(row);
				if (list) list.push(entry);
				else rows.set(row, [entry]);
			}
			for (const list of rows.values()) list.sort((a, b) => a.col - b.col);
			return { name: sheet.name, cells: sheet.kind === 'worksheet', rows, hiddenRows: new Set<number>(), filtered: false };
		}),
		names: known,
		units: [],
		...calcLinks(editor),
		rules: { date1904: model.date1904, dateOrder: undefined, currency: '$', locale: ENGLISH, year: now ? () => now.getFullYear() : none },
		now: now ? () => serial(now, model.date1904) : none,
		random: none,
		reference: (text, a1, tab, row, col) => parseReferenceText(text, a1, { tab, row, col }, editor.references),
	};
}

/** Result of a rule formula or a comparison with it; undefined when it cannot be calculated. */
export interface RuleCalculator {
	/** `formula` counts its relative references from `base`; `at` is the cell it is asked for. */
	value(formula: string, base: Place, at: Place): Scalar | undefined;
	/** Whether the formula is a name that stands for cells. */
	isNameOfCells(formula: string, base: Place): boolean;
	/** Whether `left` stands to `right` as `op`, such as `>=`, says; an error never does. */
	compare(left: Scalar, op: string, right: Scalar): boolean;
}
type Place = { row: number; col: number };

/** Calculates the formulas of conditional formats of a sheet from the stored values. */
export function ruleCalculator(editor: XlsWorkbookEditor, model: XlsWorkbook, tab: number, now: Date): RuleCalculator {
	const calculator = lazy(() => new XlsCalculator(storedBook(editor, model, names(editor), now), XLS_CALC_FUNCTIONS));
	const trees = new Map<string, CalcNode | undefined>();
	const compiled = (formula: string, base: Place): CalcNode | undefined => {
		const key = `${base.row},${base.col},${formula}`;
		if (trees.has(key)) return trees.get(key);
		const { references } = editor;
		const scope = references.scopeSheet;
		references.scopeSheet = tab;
		let tree: CalcNode | undefined;
		try {
			const { rgce, extra } = compileFormula(formula, references, { kind: 'condition', ...base, sheet: model.sheets[tab]!.name });
			tree = parseCalcTokens(rgce, extra, true, functionNames(editor));
		} catch (error) {
			if (!(error instanceof XlsUncalculated || error instanceof XlsRefusal || error instanceof XlsFormulaError)) throw error;
		} finally {
			references.scopeSheet = scope;
		}
		trees.set(key, tree);
		return tree;
	};
	const run = <T>(node: CalcNode, { row, col }: Place, take: (operand: Operand, context: CalcContext) => T): T | XlsCalcError | undefined => {
		try {
			// Rules calculate like array formulas, but show one value.
			const place = { tab, row, col, array: true, many: false, depth: 0 };
			const from = calculator();
			return take(from.evaluate(node, place, true), new CalcContext(from, place));
		} catch (error) {
			if (isError(error)) return error;
			if (error instanceof XlsUncalculated || error instanceof RangeError) return undefined;
			throw error;
		}
	};
	const evaluate = (node: CalcNode, at: Place): Scalar | undefined => run<Scalar>(node, at, (operand, context) => context.scalar(operand) ?? 0);
	return {
		value(formula, base, at) {
			const tree = compiled(formula, base);
			return tree && evaluate(tree, at);
		},
		isNameOfCells(formula, base) {
			const tree = compiled(formula, base);
			return tree?.type === 'name' && run({ ...tree, cls: 'R' }, base, (operand) => operand instanceof Reference) === true;
		},
		compare: (left, op, right) =>
			evaluate({ type: 'binary', op, left: { type: 'value', value: left }, right: { type: 'value', value: right } }, { row: 0, col: 0 }) === true,
	};
}

/** Cells that a defined name such as `OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),3)` stands for, by the stored values. */
export function calculatedNameRange(
	editor: XlsWorkbookEditor,
	model: XlsWorkbook,
	name: string,
	sheet?: number,
): { tab: number; range: XlsRange } | undefined {
	const known = names(editor);
	const found = known.find((item) => item.tab === sheet && item.name.toLowerCase() === name.toLowerCase());
	if (!found) return undefined;
	try {
		const place = { tab: sheet ?? 0, row: 0, col: 0, array: true, many: true, depth: 0 };
		const result = new XlsCalculator(storedBook(editor, model, known), XLS_CALC_FUNCTIONS).evaluate(found.tree(), place);
		const [area] = result instanceof Reference ? result.areas : [];
		if (!(result instanceof Reference) || result.areas.length !== 1 || !area || area.first !== area.last) return undefined;
		const { first: tab, r1, r2, c1, c2 } = area;
		return { tab, range: { firstRow: r1, lastRow: r2, firstCol: c1, lastCol: c2 } };
	} catch (error) {
		if (error instanceof XlsUncalculated || isError(error)) return undefined;
		throw error;
	}
}

/** Number format of a cell by its position. */
function cellFormats(model: XlsWorkbook): (tab: number, row: number, col: number) => string {
	const formats = model.sheets.map((sheet) => new Map(sheet.cells.map((cell) => [cell.row * 256 + cell.col, cell.xf])));
	return (tab, row, col) => model.xfs[formats[tab]?.get(row * 256 + col) ?? -1]?.numFmt ?? 'General';
}

interface FilePlace {
	folder: string | undefined;
	file: string | undefined;
}
function fileOf(path: string | undefined): FilePlace {
	if (path === undefined) return { folder: undefined, file: undefined };
	const file = typeof path === 'string' ? bookName(path) : '';
	if (!file || /[\u0000-\u001f[\]]/.test(file)) refuse('invalid-calculation-options');
	return { folder: path.slice(0, path.length - file.length) || undefined, file };
}

/** What `CELL` and `INFO` tell of the window. A workbook with several windows does not say which is in front. */
function viewOfWorkbook(editor: XlsWorkbookEditor, model: XlsWorkbook, file: FilePlace): CalcView {
	const windows = editor.stream.globals.filter(({ op }) => op === 0x003d).length;
	const front = model.sheets[model.activeSheet];
	return {
		...file,
		r1c1: front?.kind === 'worksheet' && editor.records(model.activeSheet, 0x000f)[0]?.data[0] === 0,
		active: () => {
			if (!front || windows > 1) return undefined;
			if (front.kind === 'chart') return 'chart';
			if (front.kind !== 'worksheet') return undefined;
			return { tab: model.activeSheet, ...(front.view.activeCell ?? { row: 0, col: 0 }) };
		},
		origin: (tab) => (windows > 1 ? undefined : { row: model.sheets[tab]!.view.topRow, col: model.sheets[tab]!.view.leftCol }),
	};
}

/** Cells of the workbooks that the caller supplied. */
function linkedCells(editor: XlsWorkbookEditor, opened: ReadonlyMap<string, XlsLinkedWorkbook>, own: string | undefined): NonNullable<CalcWorkbook['linked']> {
	const books = lazy(() => new Map(externalBooks(editor.stream.globals).map(({ index, book }) => [index, book])));
	return ({ link, range }) => {
		const book = link && books().get(link.book);
		const source = book && opened.get(book.path);
		const name = link && book?.sheets[link.sheet]?.name;
		const sheet = source?.sheets.find((item) => item.name.toLowerCase() === name?.toLowerCase());
		if (!sheet) return undefined;
		const { firstRow: row, firstCol: col } = range;
		const cell = sheet.cells.find((item) => item.row === row && item.col === col);
		const file = bookName(book!.path);
		const folder = folderOf(book!.path, own ?? false);
		return {
			sheet: sheet.name,
			file,
			folder: isWhole(folder) ? folder : undefined,
			cell,
			look: () => (source!.xfs && sheet.columns && sheet.rows ? lookOf(source!.xfs, { ...sheet, rows: sheet.rows, columns: sheet.columns }, cell?.xf, row, col) : undefined),
		};
	};
}
/** A folder from a drive, a server or a URL on. */
const isWhole = (folder: string): boolean => /^(?:[a-z][a-z\d+.-]*:|\\\\)/i.test(folder);

/** Formula text with the folders of workbooks that are not open, read when it is first asked for. */
function formulaTexts(read: (text: FormulaTextOptions) => XlsWorkbook, opened: ReadonlyMap<string, unknown>, own: string | undefined, r1c1: boolean): NonNullable<CalcWorkbook['formulaText']> {
	const UNKNOWN = '\u0001';
	const sheets = lazy(() =>
		read({
			marks: true,
			folder: (path) => {
				if (opened.has(path)) return '';
				const folder = folderOf(path, own ?? false);
				return isWhole(folder) ? folder : UNKNOWN;
			},
		}).sheets.map(({ cells }) => new Map(cells.map(({ row, col, formula }) => [row * 256 + col, formula]))),
	);
	return (tab, row, col) => {
		const text = sheets()[tab]?.get(row * 256 + col);
		if (text?.includes(UNKNOWN)) throw new XlsUncalculated('folder-of-linked-workbook');
		return text !== undefined && r1c1 ? toR1C1(text, row, col) : text;
	};
}

type LookSheet = Pick<XlsLinkedWorkbook['sheets'][number], 'defaultColWidth'> & Required<Pick<XlsLinkedWorkbook['sheets'][number], 'rows' | 'columns'>>;
function lookOf(xfs: NonNullable<XlsLinkedWorkbook['xfs']>, { rows, columns, defaultColWidth = 8 }: LookSheet, own: number | undefined, row: number, col: number): CalcLook {
	const column = columns.find((item) => col >= item.firstCol && col <= item.lastCol);
	const xf = xfs[own ?? rows.find((item) => item.row === row)?.xf ?? column?.xf ?? 15];
	return {
		format: xf?.numFmt ?? 'General',
		locked: xf?.locked ?? true,
		align: xf?.alignment?.horizontal ?? 'general',
		// The stored width includes the margins of a cell.
		width: column ? (column.hidden ? 0 : Math.round(column.width < 1.71 ? column.width / 1.71 : column.width - 0.71)) : defaultColWidth,
		customWidth: column?.customWidth ?? false,
	};
}

function appearance(model: XlsWorkbook): NonNullable<CalcWorkbook['appearance']> {
	const cells = lazy(() => model.sheets.map((sheet) => new Map(sheet.cells.map((cell) => [cell.row * 256 + cell.col, cell.xf]))));
	return (tab, row, col) => lookOf(model.xfs, model.sheets[tab]!, cells()[tab]!.get(row * 256 + col), row, col);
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

type Resolver = (index: number, ixti?: number) => { name: string; user?: boolean } | undefined;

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
			// Excel keeps names that were used but never defined.
			if (end === start) return { type: 'value', value: errorOf('#NAME?') };
			if (end > data.length) throw new XlsUncalculated('damaged-formula');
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
			return name === undefined ? undefined : XLS_ADDIN_FUNCTIONS.has(name) ? { name } : { name, user: true };
		}
		const name = own[index - 1]?.name;
		if (name === undefined) return undefined;
		const match = /^_xlfn\.(?:_xlws\.)?(.+)$/i.exec(name);
		return match ? { name: match[1]!.toUpperCase() } : { name, user: true };
	};
}

function manual(editor: XlsWorkbookEditor): boolean {
	const sheet = editor.stream.substreams.find((part) => part.kind === 0x0010);
	const mode = sheet?.records.find((record) => record.op === 0x000d);
	return mode !== undefined && mode.data.length >= 2 && viewOf(mode.data).getUint16(0, true) === 0;
}

const plainValue = (value: Scalar): XlsCellValue => (isError(value) ? { error: value.code } : value);
function outside(resolver: NonNullable<XlsCalculationOptions['resolver']>): NonNullable<CalcWorkbook['outside']> {
	const scalar = (value: unknown): Scalar => {
		if (value === null || typeof value === 'boolean') return value;
		if (typeof value === 'number') return Number.isFinite(value) ? value : refuse('invalid-resolver-result');
		if (typeof value === 'string') return value.length <= 32767 ? value : refuse('invalid-resolver-result');
		const { error } = value as { error?: XlsErrorCode };
		return typeof error === 'string' && errorOf(error).code === error ? errorOf(error) : refuse('invalid-resolver-result');
	};
	return (name, args, { tab, row, col }) => {
		const result = resolver({
			name,
			args: args.map((arg) =>
				arg instanceof Matrix
					? Array.from({ length: arg.rows }, (_, r) => Array.from({ length: arg.cols }, (__, c) => plainValue(arg.at(r, c))))
					: plainValue(arg),
			),
			sheet: tab,
			row,
			col,
		});
		if (result === undefined) return undefined;
		if (!Array.isArray(result)) return scalar(result);
		const width = result[0]?.length ?? 0;
		if (!width || result.some((line) => !Array.isArray(line) || line.length !== width)) refuse('invalid-resolver-result');
		return Matrix.of(result.length, width, (r, c) => scalar(result[r]![c]));
	};
}

/** Input cells of a `TABLE` record. */
function tableInputs(data: Uint8Array): NonNullable<CalcUnit['table']> {
	const view = viewOf(data);
	const flags = view.getUint16(6, true);
	const input = (at: number, deleted: number) =>
		flags & deleted
			? ('deleted' as const)
			: { row: view.getUint16(at, true), col: view.getUint16(at + 2, true) & 0xff };
	if (flags & 0x08) return { row: input(8, 0x10), col: input(12, 0x20) };
	return flags & 0x04 ? { row: input(8, 0x10) } : { col: input(8, 0x10) };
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
			if (op === TABLE && data.length >= 16) {
				const range = refU(data);
				const noTree = (): never => {
					throw new XlsUncalculated('data-table');
				};
				const table = unit(range.firstRow, range.firstCol, noTree, range);
				table.table = tableInputs(data);
				arrays.set(range.firstRow * 256 + range.firstCol, table);
				continue;
			}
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
		if (data.length >= 27 && viewOf(data).getUint16(20, true) === 5 && (data[22] === 0x01 || data[22] === 0x02)) {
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
