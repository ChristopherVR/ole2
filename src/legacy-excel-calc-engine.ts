/**
 * Formula calculation over the cells of a workbook.
 *
 * Every formula cell (or array formula) is one unit. Units are calculated in
 * dependency order with an explicit stack: references found in the tokens are
 * calculated first, and a unit that turns out to need another one while it is
 * calculated (through `INDIRECT`, `OFFSET` or a branch) is started again after
 * it. A unit that waits for itself is a circular reference.
 *
 * A unit that cannot be calculated keeps its stored result, and so does
 * everything that depends on it: a result is never derived from a stale one.
 *
 * @module legacy-excel-calc-engine
 */
import {
	argumentType,
	namedArgumentType,
	XLS_FUNCTION_SIGNATURES,
	XLS_FUTURE_FUNCTIONS,
} from './legacy-excel-function-signatures.js';
import type { CalcNode, Corner } from './legacy-excel-calc-tokens.js';
import {
	compare,
	E,
	finite,
	isError,
	LinkedMatrix,
	Matrix,
	MAX_ELEMENTS,
	Reference,
	round15,
	snapAdd,
	toBoolean,
	toNumber,
	toText,
	XlsCalcError,
	XlsUncalculated,
	raise,
	type Area,
	type Operand,
	type Scalar,
	type TextRules,
} from './legacy-excel-calc-values.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

/** One formula, over the range of an array formula or in a single cell. */
export interface CalcUnit {
	tab: number;
	row: number;
	col: number;
	/** Set for array formulas. */
	range?: XlsRange;
	/** The token tree, parsed on first use. Throws `XlsUncalculated`. */
	tree: () => CalcNode;
	/** Formula text, for `FORMULATEXT`. */
	text?: string;
	state: 'new' | 'done' | 'failed';
	result: Scalar | Matrix;
	reason?: string;
	subtotal?: boolean;
	/** Unit this one last waited for. */
	waits?: CalcUnit;
	/** Units it refers to that still have to be visited. */
	hints?: Iterator<CalcUnit>;
	/** Input cells of a data table over `range`: which one takes the top row, which the left column. */
	table?: { row?: CalcCell | 'deleted'; col?: CalcCell | 'deleted' };
	/** Part of a circular reference, or dependent on one. */
	circular?: boolean;
}

export interface CalcCell {
	row: number;
	col: number;
}

export interface CalcEntry {
	col: number;
	value: Scalar;
	unit?: CalcUnit;
}

export interface CalcSheet {
	name: string;
	/** False for chart and macro tabs. */
	cells: boolean;
	rows: Map<number, CalcEntry[]>;
	hiddenRows: ReadonlySet<number>;
	/** An active filter: whether a hidden row was filtered or hidden by hand is not stored. */
	filtered: boolean;
	order?: number[];
}

export interface CalcName {
	name: string;
	tab?: number;
	tree: () => CalcNode;
}

/** Format, protection and column of a cell. */
export interface CalcLook {
	format: string;
	locked: boolean;
	align: string;
	width: number;
	customWidth: boolean;
}

export interface CalcView {
	/** The selected cell of the sheet in front; `chart` for a sheet without cells, undefined when it is not known. */
	active(): { tab: number; row: number; col: number } | 'chart' | undefined;
	/** The first visible cell of a sheet. */
	origin(tab: number): CalcCell | undefined;
	/** The workbook shows references as `R1C1`. */
	r1c1: boolean;
	/** Folder of the file with the separator at its end, and its name. */
	folder: string | undefined;
	file: string | undefined;
}

/** First cell of a range in another workbook. */
export interface CalcLinkedCell {
	sheet: string;
	folder: string | undefined;
	file: string;
	cell: { formula?: string; arrayRange?: XlsRange } | undefined;
	look(): CalcLook | undefined;
}

export interface CalcWorkbook {
	sheets: CalcSheet[];
	names: CalcName[];
	/** Tabs an `XTI` index addresses, `deleted`, or undefined for another workbook. */
	xti(index: number): { first: number; last: number } | 'deleted' | undefined;
	/** Cached value of a cell in another workbook, when the file stores one. */
	external?(ixti: number, area: XlsRange): Operand | undefined;
	/** Cached values of the range that a name in another workbook stands for. */
	externalName?(ixti: number, index: number): Operand | undefined;
	units: CalcUnit[];
	/** The cell of a pivot table with a result. */
	pivot?(
		tab: number,
		row: number,
		col: number,
		value: string,
		items: readonly (readonly [string, Scalar])[],
	): { row: number; col: number } | undefined;
	/** Set when the workbook allows circular references. */
	iteration?: { count: number; change: number };
	/** Rounds a result to what its cell shows, in workbooks with "precision as displayed". */
	displayed?(value: number, tab: number, row: number, col: number): number;
	rules: TextRules;
	now(): number;
	random(): number;
	/** Format, protection and column of a cell, for `CELL`. */
	appearance?(tab: number, row: number, col: number): CalcLook;
	/** What the window of the workbook shows, and where its file is. */
	view?: CalcView;
	/** Formula text as `FORMULATEXT` gives it; undefined when it cannot be written. Throws `XlsUncalculated`. */
	formulaText?(tab: number, row: number, col: number): string | undefined;
	/** The workbook that a value was read from, when the caller supplied it. */
	linked?(value: LinkedMatrix): CalcLinkedCell | undefined;
	/** The workbook is calculated only when the user asks for it. */
	manual?: boolean;
	/** Asks the caller for the result of a function that needs something outside the workbook. */
	outside?(name: string, args: readonly (Scalar | Matrix)[], place: CalcPlace): Scalar | Matrix | undefined;
	/** Parse reference text for `INDIRECT`. */
	reference(text: string, a1: boolean, tab: number, row: number, col: number): CalcNode | undefined;
}

/** Thrown when a needed cell has not been calculated yet. */
class Waiting {
	constructor(readonly unit: CalcUnit) {}
}

/** Where an expression is calculated. */
export interface CalcPlace {
	tab: number;
	row: number;
	col: number;
	array: boolean;
	/** An array formula of more than one cell, or a name. */
	many: boolean;
	/** Nesting of names. */
	depth: number;
}

export interface CalcFunction {
	min: number;
	max: number;
	/**
	 * One letter per parameter, the last repeating:
	 * `n` number, `a` number but no logical value, `t` text, `b` logical, `x` any single value (these spread over arrays),
	 * `r` operand as it is, `m` matrix, `R` reference only, `l` unevaluated.
	 */
	types: string;
	// biome-ignore lint/suspicious/noExplicitAny: argument types follow `types`.
	run: (context: CalcContext, ...args: any[]) => Operand;
}

/** Cell visits and array elements one calculation may spend. */
const MAX_WORK = 400_000_000;

export class CalcContext {
	constructor(
		readonly calculator: XlsCalculator,
		readonly place: CalcPlace,
	) {}
	get rules(): TextRules {
		return this.calculator.workbook.rules;
	}
	/** Result the caller gives for a function, or what the file says (`known`), or `reason` for not calculating it. */
	outside(name: string, args: readonly (Scalar | Matrix)[], reason: string, known?: Scalar): Scalar | Matrix {
		const value = this.calculator.workbook.outside?.(name, args, this.place) ?? known;
		if (value === undefined) throw new XlsUncalculated(reason);
		return value;
	}
	number(value: Scalar): number {
		return toNumber(value, this.rules);
	}
	text(value: Scalar): string {
		return toText(value, this.rules);
	}
	evaluate(node: CalcNode): Operand {
		return this.calculator.evaluate(node, this.place);
	}
	/** Reference to its value or values; other operands unchanged. */
	values(operand: Operand): Scalar | Matrix {
		if (!(operand instanceof Reference)) return operand;
		return this.place.array ? this.matrix(operand) : this.calculator.intersect(operand, this.place);
	}
	/** One value: the first element of an array. */
	scalar(operand: Operand): Scalar {
		const value = this.values(operand);
		return value instanceof Matrix ? value.at(0, 0) : value;
	}
	matrix(operand: Operand): Matrix {
		if (operand instanceof Matrix) return operand;
		if (operand instanceof Reference) return this.calculator.read(operand);
		return new Matrix(1, 1, [operand]);
	}
	/** Every stored cell of a reference or element of an array, in row order. Blanks are skipped. */
	each(operand: Operand, visit: (value: Scalar, entry?: CalcEntry, row?: number, tab?: number) => void): void {
		if (operand instanceof Matrix) for (const value of operand.data) visit(value);
		else if (operand instanceof Reference)
			for (const area of operand.areas) this.calculator.visit(area, visit);
		else visit(operand);
	}
	/** Numbers of a list of arguments, as `SUM` takes them. */
	numbers(args: readonly Operand[]): number[] {
		const out: number[] = [];
		for (const arg of args) {
			if (arg instanceof Matrix || arg instanceof Reference)
				this.each(arg, (value) => {
					if (typeof value === 'number') out.push(value);
					else if (isError(value)) throw value;
				});
			else out.push(this.number(arg));
		}
		return out;
	}
}

/** Data tables whose formula depends on other data tables. */
const MAX_TABLE_DEPTH = 6;

/** A calculation with other values in some cells, for one cell of a data table. */
interface Trial {
	values: Map<CalcEntry, Scalar>;
	units: Map<CalcUnit, CalcUnit>;
	depth: number;
}

export class XlsCalculator {
	readonly #functions: ReadonlyMap<string, CalcFunction>;
	/** Shared with the calculations of data tables. */
	#work = { spent: 0 };
	#trial: Trial | undefined;

	constructor(
		readonly workbook: CalcWorkbook,
		functions: ReadonlyMap<string, CalcFunction>,
	) {
		this.#functions = functions;
	}

	/** Range of the array formula that covers a cell. */
	arrayAt(tab: number, row: number, col: number): XlsRange | undefined {
		return this.entry(tab, row, col)?.unit?.range;
	}

	/** Where a reference within the workbook points. */
	area(node: CalcNode, place: CalcPlace): Area | undefined {
		return node.type === 'ref' ? this.#area(node, place) : undefined;
	}

	/** Text of a name that has no definition. */
	undefinedName(index: number): string | undefined {
		const found = this.workbook.names[index - 1];
		const tree = found?.tree();
		return tree?.type === 'value' && tree.value === E.NAME ? found!.name : undefined;
	}

	#spend(amount: number): void {
		this.#work.spent += amount;
		if (this.#work.spent > MAX_WORK) throw new XlsUncalculated('calculation-too-large');
	}

	/** The unit this calculation uses for a formula: a copy of its own in a trial. */
	#own(unit: CalcUnit): CalcUnit {
		if (!this.#trial) return unit;
		let copy = this.#trial.units.get(unit);
		if (!copy) {
			const { hints, waits, reason, circular, ...rest } = unit;
			copy = { ...rest, state: 'new', result: null };
			this.#trial.units.set(unit, copy);
		}
		return copy;
	}

	/** Calculate every unit. */
	run(): void {
		const { units, iteration } = this.workbook;
		this.#solve(units);
		if (iteration) this.#iterate(iteration.count, iteration.change);
	}

	/**
	 * Circular references as Excel iterates them: sheet by sheet in the order of their names,
	 * cell by cell in row order, starting from the stored results.
	 */
	#iterate(count: number, change: number): void {
		let units = this.workbook.units.filter((unit) => unit.circular && unit.state === 'failed');
		if (!units.length) return;
		const { sheets } = this.workbook;
		const names = sheets.map((sheet, tab) => ({ name: sheet.name.toUpperCase(), tab }));
		names.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0));
		const order = new Map(names.map(({ tab }, i) => [tab, i]));
		units.sort((a, b) => order.get(a.tab)! - order.get(b.tab)! || a.row - b.row || a.col - b.col);
		const seed = (unit: CalcUnit, row: number, col: number): Scalar => this.entry(unit.tab, row, col)?.value ?? 0;
		// A cell that cannot be calculated takes its dependents out, and the rest starts over.
		for (let restart = 0; units.length && restart <= 1000; restart++) {
			for (const unit of units) {
				const { range, row, col } = unit;
				unit.state = 'done';
				unit.result = range
					? Matrix.of(range.lastRow - row + 1, range.lastCol - col + 1, (r, c) => seed(unit, row + r, col + c))
					: seed(unit, row, col);
			}
			let failed = false;
			for (let step = 0; step < count && !failed; step++) {
				let largest = 0;
				for (const unit of units) {
					const before = unit.result;
					this.#attempt(unit);
					if ((unit.state as CalcUnit['state']) === 'failed') failed = true;
					else largest = Math.max(largest, difference(before, unit.result));
				}
				if (largest < change) break;
			}
			if (!failed) return;
			units = units.filter((unit) => unit.state === 'done');
		}
		for (const unit of units) fail(unit, 'circular-reference');
	}

	#solve(units: readonly CalcUnit[]): void {
		for (const root of units) {
			if (root.state !== 'new') continue;
			const stack = [root];
			while (stack.length) {
				const unit = stack.at(-1)!;
				if (unit.state !== 'new') {
					stack.pop();
					continue;
				}
				const hint = (unit.hints ??= this.#precedents(unit)).next();
				if (!hint.done) {
					stack.push(hint.value);
					continue;
				}
				const needed = this.#attempt(unit);
				if (!needed) {
					stack.pop();
					continue;
				}
				unit.waits = needed;
				const loop = [unit];
				let at: CalcUnit | undefined = needed;
				while (at && at !== unit && at.state === 'new' && loop.length <= this.workbook.units.length) {
					loop.push(at);
					at = at.waits;
				}
				if (at === unit)
					for (const item of loop) {
						fail(item, 'circular-reference');
						item.circular = true;
					}
				else stack.push(needed);
			}
		}
	}

	#attempt(unit: CalcUnit): CalcUnit | undefined {
		const { tab, row, col, range } = unit;
		try {
			const place = { tab, row, col, array: range !== undefined, many: isWide(range), depth: 0 };
			const context = new CalcContext(this, place);
			if (unit.table && range) {
				unit.result = this.#table(tab, range, unit.table);
				unit.state = 'done';
				return undefined;
			}
			const tree = unit.tree();
			let value = this.evaluate(tree, place, true);
			if (range) {
				unit.result = context.matrix(value);
			} else {
				value = context.scalar(value);
				unit.result = value ?? 0;
			}
			if (this.workbook.displayed) unit.result = this.#displayed(unit, unit.result);
			unit.state = 'done';
		} catch (error) {
			if (error instanceof Waiting) return error.unit;
			if (error instanceof XlsUncalculated) {
				fail(unit, error.reason);
				if (error.circular) unit.circular = true;
			}
			else if (isError(error)) {
				unit.result = error;
				unit.state = 'done';
			} else if (error instanceof RangeError) fail(unit, 'calculation-too-large');
			else throw error;
		}
		return undefined;
	}

	/** Results of an array formula or a cell, rounded to what each cell shows. */
	#displayed(unit: CalcUnit, result: Scalar | Matrix): Scalar | Matrix {
		const { tab, row, col, range } = unit;
		const round = (value: Scalar, r: number, c: number): Scalar =>
			typeof value === 'number' ? this.workbook.displayed!(value, tab, row + r, col + c) : value;
		if (!(result instanceof Matrix)) return round(result, 0, 0);
		if (!range) return result;
		return Matrix.of(range.lastRow - row + 1, range.lastCol - col + 1, (r, c) => round(result.get(r, c), r, c));
	}

	/** Every cell of a data table: its formula, calculated with other values in the input cells. */
	#table(tab: number, range: XlsRange, { row, col }: NonNullable<CalcUnit['table']>): Matrix {
		const rows = range.lastRow - range.firstRow + 1;
		const cols = range.lastCol - range.firstCol + 1;
		if (row === 'deleted' || col === 'deleted') return Matrix.of(rows, cols, () => E.REF);
		const [top, left] = [range.firstRow - 1, range.firstCol - 1];
		if (top < 0 || left < 0) throw new XlsUncalculated('damaged-formula');
		const depth = (this.#trial?.depth ?? 0) + 1;
		if (depth > MAX_TABLE_DEPTH) throw new XlsUncalculated('circular-reference');
		// All inputs first: they are values of this calculation, not of the trials.
		const across = Array.from({ length: cols }, (_, i) => (row ? this.cell(tab, top, range.firstCol + i) : null));
		const down = Array.from({ length: rows }, (_, i) => (col ? this.cell(tab, range.firstRow + i, left) : null));
		return Matrix.of(rows, cols, (r, c) => {
			const trial = new XlsCalculator(this.workbook, this.#functions);
			trial.#work = this.#work;
			const values = new Map(this.#trial?.values);
			if (row) values.set(this.#input(tab, row), across[c]!);
			if (col) values.set(this.#input(tab, col), down[r]!);
			trial.#trial = { values, units: new Map(), depth };
			const entry = this.entry(tab, row && !col ? range.firstRow + r : top, row ? left : range.firstCol + c);
			if (!entry) return 0;
			if (entry.unit && !values.has(entry)) trial.#solve([trial.#own(entry.unit)]);
			const value = trial.#value(entry, row && !col ? range.firstRow + r : top) ?? 0;
			return typeof value === 'number' && this.workbook.displayed
				? this.workbook.displayed(value, tab, range.firstRow + r, range.firstCol + c)
				: value;
		});
	}

	/** The entry of an input cell; an empty one gets a blank entry. */
	#input(tab: number, { row, col }: CalcCell): CalcEntry {
		const known = this.entry(tab, row, col);
		if (known) return known;
		const sheet = this.workbook.sheets[tab]!;
		const list = sheet.rows.get(row) ?? [];
		const entry: CalcEntry = { col, value: null };
		list.splice(search(list.length, (i) => list[i]!.col, col), 0, entry);
		if (list.length === 1) {
			sheet.rows.set(row, list);
			sheet.order = undefined;
		}
		return entry;
	}

	/** Units in the ranges a formula names, as a hint for the order. */
	*#precedents(unit: CalcUnit): Generator<CalcUnit> {
		let tree: CalcNode;
		try {
			tree = unit.tree();
		} catch {
			return;
		}
		const place = { ...unit, array: false, many: false, depth: 0 };
		const nodes = [tree];
		while (nodes.length) {
			const node = nodes.pop()!;
			if (node.type === 'call') for (const arg of node.args) nodes.push(arg);
			else if (node.type === 'binary') nodes.push(node.left, node.right);
			else if (node.type === 'unary') nodes.push(node.arg);
			else if (node.type === 'group') nodes.push(node.inner);
			else if (node.type === 'ref') {
				let area: Area | undefined;
				try {
					area = this.#area(node, place);
				} catch {
					// Reported when the formula itself is calculated.
				}
				if (!area) continue;
				for (let tab = area.first; tab <= area.last; tab++) {
					const sheet = this.workbook.sheets[tab];
					if (!sheet) break;
					for (const row of rowsOf(sheet, area.r1, area.r2)) {
						const list = sheet.rows.get(row);
						if (!list) continue;
						let at = search(list.length, (i) => list[i]!.col, area.c1);
						for (; at < list.length && list[at]!.col <= area.c2; at++) {
							const found = list[at]!.unit;
							const other = found && !this.#trial?.values.has(list[at]!) ? this.#own(found) : undefined;
							if (++this.#work.spent > MAX_WORK) return;
							if (other?.state === 'new' && !other.hints) yield other;
						}
					}
				}
			}
		}
	}

	#corner(at: Corner, place: CalcPlace): { row: number; col: number } {
		return {
			row: at.offset && at.rowRel ? (at.row + place.row) & 0xffff : at.row,
			col: at.offset && at.colRel ? (at.col + place.col) & 0xff : at.col,
		};
	}

	#area(node: CalcNode & { type: 'ref' }, place: CalcPlace): Area | undefined {
		const tab = node.tab ?? place.tab;
		let span = { first: tab, last: tab };
		if (node.ixti !== undefined) {
			const target = this.workbook.xti(node.ixti);
			if (target === 'deleted') throw E.REF;
			if (!target) return undefined;
			span = target;
		}
		const a = this.#corner(node.first, place);
		const b = node.last === node.first ? a : this.#corner(node.last, place);
		return {
			...span,
			r1: Math.min(a.row, b.row),
			r2: Math.max(a.row, b.row),
			c1: Math.min(a.col, b.col),
			c2: Math.max(a.col, b.col),
		};
	}

	/** Stored cells of an area in tab, row and column order. */
	#entries(area: Area, visit: (entry: CalcEntry, row: number, tab: number) => void): void {
		for (let tab = area.first; tab <= area.last; tab++) {
			const sheet = this.workbook.sheets[tab];
			if (!sheet) throw E.REF;
			for (const row of rowsOf(sheet, area.r1, area.r2)) {
				const list = sheet.rows.get(row);
				this.#spend(1);
				if (!list) continue;
				let at = search(list.length, (i) => list[i]!.col, area.c1);
				const start = at;
				for (; at < list.length && list[at]!.col <= area.c2; at++) visit(list[at]!, row, tab);
				this.#spend(at - start);
			}
		}
	}

	#value(entry: CalcEntry, row: number): Scalar {
		const trial = this.#trial?.values.get(entry);
		if (trial !== undefined) return trial;
		if (!entry.unit) return entry.value;
		const unit = this.#own(entry.unit);
		if (unit.state === 'new') throw new Waiting(unit);
		if (unit.state === 'failed') throw new XlsUncalculated('depends-on-uncalculated-cell', unit.circular);
		if (!(unit.result instanceof Matrix)) return unit.result;
		return unit.result.get(row - unit.row, entry.col - unit.col) ?? 0;
	}

	visit(area: Area, visit: (value: Scalar, entry?: CalcEntry, row?: number, tab?: number) => void): void {
		this.#entries(area, (entry, row, tab) => {
			const value = this.#value(entry, row);
			if (value !== null) visit(value, entry, row, tab);
		});
	}

	/** Whether a formula holds a `SUBTOTAL` or `AGGREGATE`, which other subtotals leave out. */
	isSubtotal(unit: CalcUnit): boolean {
		if (unit.subtotal !== undefined) return unit.subtotal;
		if (unit.table) return false;
		const nodes = [unit.tree()];
		let found = false;
		while (nodes.length && !found) {
			const node = nodes.pop()!;
			if (node.type === 'call') {
				found = node.name === 'SUBTOTAL' || node.name === 'AGGREGATE';
				nodes.push(...node.args);
			} else if (node.type === 'binary') nodes.push(node.left, node.right);
			else if (node.type === 'unary') nodes.push(node.arg);
			else if (node.type === 'group') nodes.push(node.inner);
		}
		return (unit.subtotal = found);
	}

	/** Last row of a sheet that holds a cell. */
	lastRow(tab: number): number {
		const sheet = this.workbook.sheets[tab];
		if (!sheet) throw E.REF;
		sheet.order ??= [...sheet.rows.keys()].sort((a, b) => a - b);
		return sheet.order.at(-1) ?? 0;
	}

	/** Stored cells of an area with their position. */
	visitAll(area: Area, visit: (value: Scalar, row: number, col: number) => void): void {
		this.visit(area, (value, entry, row) => visit(value, row!, entry!.col));
	}

	entry(tab: number, row: number, col: number): CalcEntry | undefined {
		const list = this.workbook.sheets[tab]?.rows.get(row);
		if (!list) return undefined;
		const found = list[search(list.length, (i) => list[i]!.col, col)];
		return found?.col === col ? found : undefined;
	}

	cell(tab: number, row: number, col: number): Scalar {
		this.#spend(1);
		const entry = this.entry(tab, row, col);
		return entry ? this.#value(entry, row) : null;
	}

	/** Values of a one-area reference. */
	read(reference: Reference): Matrix {
		const [area] = reference.areas;
		if (!area || reference.areas.length !== 1 || area.first !== area.last) throw E.VALUE;
		const rows = area.r2 - area.r1 + 1;
		const cols = area.c2 - area.c1 + 1;
		if (rows * cols > MAX_ELEMENTS) throw new XlsUncalculated('array-too-large');
		this.#spend(rows * cols);
		const data = new Array<Scalar>(rows * cols).fill(null);
		this.#entries(area, (entry, row) => {
			data[(row - area.r1) * cols + entry.col - area.c1] = this.#value(entry, row);
		});
		return new Matrix(rows, cols, data);
	}

	/** Implicit intersection: the cell of a range in the formula's own row or column. */
	intersect(reference: Reference, place: CalcPlace): Scalar {
		const [area] = reference.areas;
		if (!area || reference.areas.length !== 1 || area.first !== area.last) throw E.VALUE;
		const { first: tab, r1, r2, c1, c2 } = area;
		if (r1 === r2 && c1 === c2) return this.cell(tab, r1, c1);
		if (c1 === c2 && place.row >= r1 && place.row <= r2) return this.cell(tab, place.row, c1);
		if (r1 === r2 && place.col >= c1 && place.col <= c2) return this.cell(tab, r1, place.col);
		throw E.VALUE;
	}

	#classed(operand: Operand, cls: 'R' | 'V' | 'A', place: CalcPlace): Operand {
		if (!(operand instanceof Reference) || cls === 'R') return operand;
		return cls === 'A' || place.array ? this.read(operand) : this.intersect(operand, place);
	}

	/** Value of an expression. `top` marks the outermost operator of a formula. */
	evaluate(node: CalcNode, place: CalcPlace, top = false): Operand {
		switch (node.type) {
			case 'value':
				return node.value;
			case 'missing':
				return null;
			case 'array':
				return node.cls === 'V' && !place.array ? node.value.at(0, 0) : node.value;
			case 'refError':
				return E.REF;
			case 'group':
				return this.evaluate(node.inner, place);
			case 'ref': {
				const area = this.#area(node, place);
				if (!area) {
					const a = this.#corner(node.first, place);
					const b = this.#corner(node.last, place);
					const cached = this.workbook.external?.(node.ixti!, {
						firstRow: a.row,
						lastRow: b.row,
						firstCol: a.col,
						lastCol: b.col,
					});
					if (cached === undefined) throw new XlsUncalculated('external-workbook');
					return this.#linked(cached, node.cls, place);
				}
				return this.#classed(new Reference([area]), node.cls, place);
			}
			case 'name':
				return this.#name(node, place);
			case 'unary': {
				const value = this.#operand(node.arg, place);
				if (node.op === '+') return value;
				const { rules } = this.workbook;
				return this.#map([value], ([item]) =>
					node.op === '-' ? 0 - toNumber(item!, rules) : toNumber(item!, rules) / 100,
				);
			}
			case 'binary':
				return this.#binary(node, place, top);
			case 'call':
				return this.#classed(this.#call(node, place), node.cls, place);
		}
	}

	/** Operand of an arithmetic operator. */
	#operand(node: CalcNode, place: CalcPlace): Scalar | Matrix {
		const value = this.evaluate(node, place);
		if (!(value instanceof Reference)) return value;
		return place.array ? this.read(value) : this.intersect(value, place);
	}

	/** Values of another workbook; one of them where the formula wants one. */
	#linked(value: Operand, cls: 'R' | 'V' | 'A', place: CalcPlace): Operand {
		if (!(value instanceof LinkedMatrix) || cls !== 'V' || place.array || value.data.length === 1) return value;
		const { firstRow, firstCol } = value.range;
		const row = value.rows === 1 ? 0 : place.row - firstRow;
		const col = value.cols === 1 ? 0 : place.col - firstCol;
		if ((value.rows > 1 && value.cols > 1) || row < 0 || row >= value.rows || col < 0 || col >= value.cols) throw E.VALUE;
		return value.at(row, col);
	}

	#name(node: CalcNode & { type: 'name' }, place: CalcPlace): Operand {
		if (node.ixti !== undefined && this.workbook.xti(node.ixti) === undefined) {
			const cached = this.workbook.externalName?.(node.ixti, node.index);
			if (cached === undefined) throw new XlsUncalculated('external-workbook');
			return this.#linked(cached, node.cls, place);
		}
		const name = this.workbook.names[node.index - 1];
		if (!name) throw E.NAME;
		if (place.depth > 40) throw new XlsUncalculated('circular-name');
		const value = this.evaluate(name.tree(), { ...place, array: true, many: true, depth: place.depth + 1 });
		return this.#classed(value, node.cls, place);
	}

	/** Apply a function of single values over arrays of them. */
	#map(args: readonly (Scalar | Matrix)[], run: (values: Scalar[]) => Scalar): Scalar | Matrix {
		let rows = 0;
		let cols = 0;
		for (const arg of args) {
			if (!(arg instanceof Matrix)) continue;
			rows = Math.max(rows, arg.rows);
			cols = Math.max(cols, arg.cols);
		}
		if (!rows) return run(args as Scalar[]);
		this.#spend(rows * cols * args.length);
		return Matrix.of(rows, cols, (r, c) => {
			try {
				return run(args.map((arg) => (arg instanceof Matrix ? arg.get(r, c) : arg)));
			} catch (error) {
				if (isError(error)) return error;
				throw error;
			}
		});
	}

	#binary(node: CalcNode & { type: 'binary' }, place: CalcPlace, top: boolean): Operand {
		const { op } = node;
		if (op === ':' || op === ',' || op === ' ') {
			const [left, right] = [this.evaluate(node.left, place), this.evaluate(node.right, place)];
			if (op === ',' && left instanceof LinkedMatrix && right instanceof LinkedMatrix) {
				// Such a union only goes to functions that take every value of it.
				const data = [...left.data, ...right.data];
				if (data.length > MAX_ELEMENTS) throw new XlsUncalculated('array-too-large');
				return new LinkedMatrix(data.length, 1, data, left.range);
			}
			const reference = (value: Operand): Reference => {
				if (value instanceof Reference) return value;
				throw isError(value) ? value : E.VALUE;
			};
			return combine(op, reference(left), reference(right));
		}
		// Long chains of operators lean to the left; walk them without recursion.
		const chain = [node];
		while (chain.at(-1)!.left.type === 'binary' && ![':', ',', ' '].includes((chain.at(-1)!.left as typeof node).op))
			chain.push(chain.at(-1)!.left as typeof node);
		let value = this.#operand(chain.at(-1)!.left, place);
		for (const item of chain.reverse()) {
			const right = this.#operand(item.right, place);
			const last = top && item === node;
			value = this.#map([value, right], ([a, b]) => this.#apply(item.op, a!, b!, last));
		}
		return value;
	}

	#apply(op: string, a: Scalar, b: Scalar, last: boolean): Scalar {
		if (isError(a)) throw a;
		if (isError(b)) throw b;
		const { rules } = this.workbook;
		switch (op) {
			case '&': {
				const text = toText(a, rules) + toText(b, rules);
				if (text.length > 32767) throw E.VALUE;
				return text;
			}
			case '=':
				return compare(a, b) === 0;
			case '<>':
				return compare(a, b) !== 0;
			case '<':
				return compare(a, b) < 0;
			case '>':
				return compare(a, b) > 0;
			case '<=':
				return compare(a, b) <= 0;
			case '>=':
				return compare(a, b) >= 0;
		}
		const x = toNumber(a, rules);
		const y = toNumber(b, rules);
		switch (op) {
			case '+':
				return finite(last ? snapAdd(x, y) : x + y);
			case '-':
				return finite(last ? snapAdd(x, -y) : x - y);
			case '*':
				return finite(x * y);
			case '/':
				if (y === 0) throw E.DIV;
				return finite(x / y);
			default:
				return power(x, y);
		}
	}

	#call(node: CalcNode & { type: 'call' }, place: CalcPlace): Operand {
		const definition = this.#functions.get(node.name);
		const { args } = node;
		if (!definition || node.user) {
			const context = new CalcContext(this, place);
			const values = this.workbook.outside
				? args.map((arg): Scalar | Matrix => {
						const value = catching(() => this.evaluate(arg, place));
						const matrix = value instanceof Reference ? context.matrix(value) : value;
						return matrix instanceof Matrix && matrix.data.length === 1 ? matrix.at(0, 0) : (matrix as Scalar | Matrix);
					})
				: [];
			const reason = node.user ? 'user-defined-function' : `function-not-supported: ${node.name}`;
			const result = context.outside(node.name, values, reason);
			return result instanceof Matrix && node.cls === 'V' && !place.array ? result.at(0, 0) : result;
		}
		const { types, min, max } = definition;
		if (args.length < min || args.length > max) throw new XlsUncalculated('damaged-formula');
		const context = new CalcContext(this, place);
		const values: unknown[] = [];
		let spread = false;
		const single = (type: string): boolean => type === 'n' || type === 'a' || type === 't' || type === 'b' || type === 'x';
		const typeAt = (i: number): string => types[Math.min(i, types.length - 1)] ?? 'x';
		args.forEach((arg, i) => {
			const type = typeAt(i);
			if (type === 'l') {
				values.push(arg);
				return;
			}
			const whole = arg.type === 'array' && SPREADS.has(node.name);
			let value = whole ? arg.value : catching(() => this.evaluate(arg, place));
			const cut = (list: Matrix): Operand => {
				if (place.many) throw new XlsUncalculated('array-argument-in-array-formula');
				return list.at(0, 0);
			};
			if (node.cls !== 'V' && place.array && arg.type === 'array' && arg.cls === 'V' && !whole) value = cut(arg.value);
			if (type === 'R' || type === 'L') {
				if (!(value instanceof Reference || (type === 'L' && value instanceof LinkedMatrix))) throw isError(value) ? value : E.VALUE;
			} else if (type === 'm') value = context.matrix(value);
			else if (single(type)) {
				// Add-in functions take one cell, never a range of them.
				if (type === 'a' && value instanceof Reference && !isCell(value)) value = E.VALUE;
				const all = node.cls === 'A' && value instanceof Reference;
				value = catching(() => (all ? context.matrix(value) : context.values(value)));
				if (value instanceof Matrix && value.data.length === 1) value = value.at(0, 0);
				if (value instanceof Matrix) {
					const kind = singleKind(node.name, i);
					if (kind === 'builtin' && node.cls === 'V' && !place.array) value = value.at(0, 0);
					else if (kind === 'future' && node.cls === 'A' && place.array) value = cut(value);
					else spread = true;
				}
			}
			values.push(value);
		});
		const { rules } = this.workbook;
		const convert = (list: readonly unknown[]): unknown[] =>
			list.map((value, i) => {
				const type = typeAt(i);
				if (type === 'n') return toNumber(value as Scalar, rules);
				if (type === 'a') {
					if (typeof value === 'boolean') throw E.VALUE;
					// Add-in functions read such dates with an offset of their own.
					if (rules.date1904 && typeof value === 'string' && /[^\d.\s]/.test(value))
						throw new XlsUncalculated('date-text-in-1904-system');
					return toNumber(value as Scalar, rules);
				}
				if (type === 't') return toText(value as Scalar, rules);
				if (type === 'b') return toBoolean(value as Scalar, rules);
				return value;
			});
		if (!spread) {
			const result = definition.run(context, ...convert(values));
			// A single value is taken from an array where the formula wants one.
			return result instanceof Matrix && node.cls === 'V' && !place.array && !MAPS.has(node.name) ? result.at(0, 0) : result;
		}
		const spreading = values.flatMap((value, i) => (single(typeAt(i)) ? [i] : []));
		return this.#map(
			spreading.map((i) => values[i] as Scalar | Matrix),
			(items) => {
				const list = [...values];
				spreading.forEach((i, at) => (list[i] = items[at]));
				const result = definition.run(context, ...convert(list));
				if (result instanceof Reference && node.name !== 'INDEX')
					throw new XlsUncalculated('array-of-references');
				return context.scalar(result);
			},
		);
	}
}

const isCell = ({ areas }: Reference): boolean =>
	areas.length === 1 && areas[0]!.r1 === areas[0]!.r2 && areas[0]!.c1 === areas[0]!.c2;
const isWide = (range: CalcUnit['range']): boolean =>
	!!range && (range.firstRow !== range.lastRow || range.firstCol !== range.lastCol);

/**
 * Whether Excel types an argument as one value. What then happens to an array
 * depends on the token classes and on the kind of function; measured.
 */
function singleKind(name: string, index: number): 'builtin' | 'future' | undefined {
	const builtin = XLS_FUNCTION_SIGNATURES.get(name);
	const future = XLS_FUTURE_FUNCTIONS.get(name);
	if (!builtin && (!future || SPREADS.has(name))) return undefined;
	const type = builtin ? argumentType(builtin, index) : namedArgumentType(future!, index);
	return type === 'P' || type === 'U' || type === 'T' ? (builtin ? 'builtin' : 'future') : undefined;
}
/** Conditional functions spread over an array of criteria whatever its token class. */
const SPREADS = new Set(['COUNTIFS', 'SUMIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS']);
/** Functions that map arrays themselves; their array results are not cut to one value. */
const MAPS = new Set(['N', 'T', 'AGGREGATE']);

function catching(run: () => Operand): Operand {
	try {
		return run();
	} catch (error) {
		if (error instanceof XlsCalcError) return error;
		throw error;
	}
}

/** Largest change of a number between two iterations. Other values do not count. */
function difference(before: Scalar | Matrix, after: Scalar | Matrix): number {
	if (typeof before === 'number' && typeof after === 'number') return Math.abs(after - before);
	if (!(before instanceof Matrix) || !(after instanceof Matrix)) return 0;
	let most = 0;
	before.data.forEach((value, i) => {
		const next = after.data[i];
		if (typeof value === 'number' && typeof next === 'number') most = Math.max(most, Math.abs(next - value));
	});
	return most;
}

function fail(unit: CalcUnit, reason: string): void {
	unit.state = 'failed';
	unit.reason = reason;
}

/** First position whose key is not below `key`. */
function search(length: number, keyAt: (index: number) => number, key: number): number {
	let low = 0;
	let high = length;
	while (low < high) {
		const middle = (low + high) >>> 1;
		if (keyAt(middle) < key) low = middle + 1;
		else high = middle;
	}
	return low;
}

export function power(x: number, y: number): number {
	if (x === 0 && y === 0) throw E.NUM;
	if (x === 0 && y < 0) throw E.DIV;
	// Odd roots of negative numbers.
	if (x < 0 && !Number.isInteger(y) && Math.abs(round15(1 / y)) % 2 === 1) return -finite(raise(-x, y));
	return finite(raise(x, y));
}

function combine(op: string, left: Reference, right: Reference): Reference {
	if (op === ',') {
		if (left.areas.length + right.areas.length > 1024) throw new XlsUncalculated('too-many-areas');
		return new Reference([...left.areas, ...right.areas]);
	}
	if (op === ':') {
		const all = [...left.areas, ...right.areas];
		const { first, last } = all[0]!;
		if (all.some((area) => area.first !== first || area.last !== last)) throw E.VALUE;
		const least = (key: 'r1' | 'c1'): number => Math.min(...all.map((area) => area[key]));
		const most = (key: 'r2' | 'c2'): number => Math.max(...all.map((area) => area[key]));
		return new Reference([{ first, last, r1: least('r1'), c1: least('c1'), r2: most('r2'), c2: most('c2') }]);
	}
	const out: Area[] = [];
	for (const a of left.areas) {
		for (const b of right.areas) {
			const area = {
				first: a.first,
				last: a.last,
				r1: Math.max(a.r1, b.r1),
				c1: Math.max(a.c1, b.c1),
				r2: Math.min(a.r2, b.r2),
				c2: Math.min(a.c2, b.c2),
			};
			if (a.first === b.first && area.r1 <= area.r2 && area.c1 <= area.c2) out.push(area);
		}
	}
	if (!out.length) throw E.NULL;
	if (out.length > 1024) throw new XlsUncalculated('too-many-areas');
	return new Reference(out);
}

/** Rows between two bounds, skipping absent ones when that is quicker. */
function* rowsOf(sheet: CalcSheet, first: number, last: number): Generator<number> {
	if (last - first < sheet.rows.size) {
		for (let row = first; row <= last; row++) yield row;
		return;
	}
	const order = (sheet.order ??= [...sheet.rows.keys()].sort((a, b) => a - b));
	let at = search(order.length, (i) => order[i]!, first);
	for (; at < order.length && order[at]! <= last; at++) yield order[at]!;
}
