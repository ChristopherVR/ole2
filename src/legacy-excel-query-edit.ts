/**
 * Adding, refreshing and removing query tables. The rows always come from the caller:
 * this library opens no files and no connections.
 *
 * @module legacy-excel-query-edit
 */
import { ListEditor, type XlsNewListInput } from './legacy-excel-list-edit.js';
import {
	columnRecords, listOf, QUERY, queryFlags, queryName, queryRecords, querySpan, rangeName, readColumns, COLUMNS, COLUMN,
	type QueryColumn, type XlsQuerySource,
} from './legacy-excel-query-codec.js';
import { followQueryTables } from './legacy-excel-query-table.js';
import { clearHyperlinks } from './legacy-excel-rules-edit.js';
import { fromR1C1, toR1C1 } from './legacy-excel-r1c1.js';
import { refuse, type XlsRec } from './legacy-excel-stream-model.js';
import { extendRules, inTurns, ruleKey } from './legacy-excel-query-rules.js';
import { querySteps } from './legacy-excel-query-shift.js';
import type { ShiftStep } from './legacy-excel-shift.js';
import { checkCell, overlaps, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsCell, XlsCellValue, XlsQueryTable, XlsRange, XlsSheet, XlsWorkbook } from './legacy-excel-workbook-types.js';

/** What a query returned. */
export interface XlsQueryRows {
	/** Names of the fields, one for each column. */
	columns: readonly string[];
	rows: readonly (readonly XlsCellValue[])[];
	/**
	 * Write over the cells around the previous range and leave all others where they are. Otherwise a
	 * refresh moves the cells below and beside it as Excel does, unless the query table itself says
	 * that it overwrites. A new query table needs empty cells or this.
	 */
	overwrite?: boolean;
	/** The time that filters such as `today` work with; the present unless given. */
	now?: Date;
}

export interface XlsQueryTableInput extends XlsQueryRows {
	name?: string;
	source: Exclude<XlsQuerySource, { type: 'other' }>;
	/** Top left cell. */
	row: number;
	col: number;
	/** Show the names of the fields above the rows; on by default. */
	headerRow?: boolean;
	refreshOnOpen?: boolean;
	/** Show the rows in a list; only for `odbc` and `oledb`, as in Excel. */
	list?: boolean | Pick<XlsNewListInput, 'name' | 'style'>;
}

const MAX_NAME = 255;
const USUAL_ROWS = 5;
/** Records of a sheet that come after its query tables. */
const AFTER: ReadonlySet<number> = new Set([0x00ef, 0x01b0, 0x0879, 0x01b8, 0x01b2, 0x0862, 0x0867, 0x0868, 0x0871, 0x0872, 0x0878, 0x0877]);
const fold = (text: string): string => text.toLowerCase();

/** What a refresh needs to know about the sheet before cells move. */
export interface QueryMoves {
	steps: ShiftStep[];
	range: XlsRange;
	calculated: Map<number, string>;
	list?: string;
}

export class QueryEditor {
	readonly touched = new Set<string>();

	constructor(
		private readonly editor: XlsWorkbookEditor,
		private readonly workbook: XlsWorkbook,
		private readonly tab: number,
	) {}

	get #sheet(): XlsSheet {
		return this.workbook.sheets[this.tab]!;
	}

	get #records(): XlsRec[] {
		return this.editor.sheet(this.tab).records;
	}

	add(input: XlsQueryTableInput): void {
		const { row, col, source, headerRow = true, refreshOnOpen = false, overwrite = false } = input;
		checkCell(row, col);
		this.#checkRows(input);
		const list = input.list ? (input.list === true ? {} : input.list) : undefined;
		if (list && source.type !== 'odbc' && source.type !== 'oledb') refuse('query-list-needs-database');
		if (list && (!headerRow || !input.rows.length)) refuse('list-needs-data-row');
		const name = this.#freeName(input.name);
		const lines = input.rows.length + (headerRow ? 1 : 0);
		if (!lines) refuse('invalid-query-rows');
		const range = this.#area(row, col, lines, input.columns.length);
		const written = this.#write(range, undefined, input, headerRow, 0, overwrite);
		const records = queryRecords(source, { name, headerRow, refreshOnOpen, overwrite: false, list: list !== undefined });
		let owner: { id: number; fields: number[] } | undefined;
		if (list) {
			const lists = new ListEditor(this.editor, written, this.tab);
			owner = lists.addForQuery({ ...list, range });
			this.#take(lists);
		}
		if (source.type === 'odbc' || source.type === 'oledb') {
			const columns = input.columns.map((caption, i): QueryColumn => ({ id: i + 1, field: owner?.fields[i] ?? 0, added: false, name: caption, flags: 0 }));
			records.push(...columnRecords(range, columns, headerRow, owner?.id ?? 0));
		}
		const all = this.#records;
		const at = all.findIndex(({ op }, i) => AFTER.has(op) && !this.#nested(i));
		all.splice(at < 0 ? all.length - 1 : at, 0, ...records);
		this.#setRange(name, range);
	}

	/** The moves of cells that a refresh starts with, and the list and last row of the query before them. */
	moves(name: string, input: XlsQueryRows): QueryMoves {
		this.#checkRows(input);
		const { parts, table } = this.#find(name);
		const range = table.range ?? refuse('query-range-missing');
		const { headerRow, rowNumbers, overwrite, moveCells } = queryFlags(parts[0]!.data);
		const added = readColumns(parts).filter((column) => column.added).length;
		const list = this.#sheet.lists?.find((item) => item.name === table.list);
		const lines = input.rows.length + (headerRow ? 1 : 0);
		const steps = querySteps({
			range, added, lines: Math.max(1, lines), columns: lines ? input.columns.length + (rowNumbers ? 1 : 0) : 1,
			style: (input.overwrite ?? overwrite) ? 'overwrite' : moveCells ? 'cells' : 'rows',
			...(list ? { list: { header: headerRow, total: list.totalRow } } : {}),
		}, this.#sheet.cells);
		return { steps, range, calculated: this.#calculated(range, headerRow, added), ...(table.list === undefined ? {} : { list: table.list }) };
	}

	/** The formulas of columns that have the same one in every row. */
	#calculated(range: XlsRange, headerRow: boolean, added: number): Map<number, string> {
		const out = new Map<number, string>();
		const first = range.firstRow + (headerRow ? 1 : 0);
		for (let col = range.lastCol + 1; col <= range.lastCol + added; col++) {
			const cells = this.#sheet.cells.filter((cell) => cell.col === col && cell.row >= first && cell.row <= range.lastRow);
			if (cells.length !== range.lastRow - first + 1 || cells.some(({ formula, arrayRange }) => formula === undefined || arrayRange)) continue;
			const formulas = new Set(cells.map(({ row, formula }) => toR1C1(formula!, row, col)));
			if (formulas.size === 1) out.set(col, [...formulas][0]!);
		}
		return out;
	}


	/** `filledTo` is the last row before cells were moved for this refresh. */
	refresh(name: string, input: XlsQueryRows, before?: QueryMoves): void {
		this.#checkRows(input);
		const { at, parts, table } = this.#find(name);
		// Moving the cells can move the name of the range too.
		const range = before?.range ?? table.range ?? refuse('query-range-missing');
		const filledTo = before?.steps.some(({ cells }) => cells.count) ? before.range.lastRow : undefined;
		const flags = queryFlags(parts[0]!.data);
		const lead = flags.rowNumbers ? 1 : 0;
		const listId = listOf(parts);
		const columns = readColumns(parts);
		const added = columns.filter((column) => column.added);
		const lines = input.rows.length + (flags.headerRow ? 1 : 0);
		if (listId && (!table.list || !input.rows.length)) refuse(table.list ? 'list-needs-data-row' : 'list-not-supported');
		// Excel leaves one empty row of a query that returned nothing.
		const own = this.#area(range.firstRow, range.firstCol, Math.max(lines, 1), lines ? input.columns.length + lead : 1);
		const list = table.list === undefined ? undefined : this.#sheet.lists!.find((item) => item.name === table.list)!;
		if (added.length && own.lastCol !== range.lastCol) refuse('query-columns-changed');
		// The total row of a list and the columns that the user added are not part of the query.
		// Rows that were deleted are not there to be cleared; other cells took their place.
		const gone = before?.steps.reduce((sum, { cells }) => sum + Math.min(0, cells.count), 0) ?? 0;
		const old = list ? list.range : { ...range, lastRow: range.lastRow + gone };
		const grown = { ...own, lastCol: own.lastCol + added.length, lastRow: own.lastRow + (list?.totalRow ? 1 : 0) };
		const written = this.#write(own, old, input, flags.headerRow, lead, input.overwrite ?? flags.overwrite, grown, added.length, list?.totalRow, filledTo, before?.calculated, table.name, list !== undefined, before);
		const next = this.#nextColumns(columns, input.columns, lead);
		if (list) {
			const lists = new ListEditor(this.editor, written, this.tab);
			const ids = lists.refreshed(list.name, grown, next.map(({ id, name: caption, added: extra }) => ({ id, caption, extra })), input.now ?? new Date());
			next.forEach((column, i) => (column.field = ids[i]!));
			this.#take(lists);
		}
		if (columns.length) {
			const first = parts.findIndex(({ op }) => op === COLUMNS);
			const count = parts.filter(({ op }) => op === COLUMNS || op === COLUMN).length;
			// A list can have moved the records of the sheet.
			const now = this.#records.indexOf(parts[0]!, at);
			this.#records.splice(now + first, count, ...columnRecords(own, next, flags.headerRow, listId));
		}
		// Links on the old rows would not fit the new ones, so Excel removes them.
		clearHyperlinks(this.editor, this.tab, own);
		this.#setRange(name, own);
	}

	/** Leave the cells as they are, or empty them too. A list of the query becomes a plain one. */
	remove(name: string, clear: boolean): void {
		const { at, parts, table } = this.#find(name);
		followQueryTables(this.editor.stream.globals, [parts[0]!], this.#sheet.name, undefined);
		this.#records.splice(at, parts.length);
		if (table.list !== undefined) {
			const lists = new ListEditor(this.editor, this.workbook, this.tab);
			lists.detach(table.list);
			if (clear) lists.remove(table.list, true);
			this.#take(lists);
		} else if (clear && table.range) this.#clear(table.range);
		const { references } = this.editor;
		const entry = references.names().find((item) => item.sheet === this.tab && fold(item.name) === fold(rangeName(name)));
		// A formula can use the name; it then stays as an ordinary one.
		if (entry && !this.#used(entry.name)) references.removeEntries([entry]);
	}

	#used(name: string): boolean {
		const pattern = new RegExp(`(?<![\\p{L}\\p{N}_.])${name.replaceAll('.', '\\.')}(?![\\p{L}\\p{N}_.])`, 'iu');
		return (
			this.workbook.sheets.some(({ cells }) => cells.some(({ formula }) => formula !== undefined && pattern.test(formula))) ||
			this.workbook.names.some((item) => fold(item.name) !== fold(name) && item.formula !== undefined && pattern.test(item.formula))
		);
	}

	#take(lists: ListEditor): void {
		for (const cell of lists.touched) this.touched.add(cell);
	}

	#nested(index: number): boolean {
		let depth = 0;
		for (let i = 0; i <= index; i++) {
			const { op } = this.#records[i]!;
			if (op === 0x0809) depth++;
			if (op === 0x000a) depth--;
		}
		return depth !== 1;
	}

	#find(name: string): { at: number; parts: XlsRec[]; table: XlsQueryTable } {
		const records = this.#records;
		const at = records.findIndex(({ op, data }) => op === QUERY && data.length >= 13 && fold(queryName(data)) === fold(name));
		const table = this.#sheet.queries?.find((item) => fold(item.name) === fold(name));
		if (at < 0 || !table) refuse('query-not-found');
		return { at, parts: records.slice(at, at + querySpan(records, at)), table };
	}

	#freeName(name: string | undefined): string {
		const used = new Set(this.editor.references.names().filter(({ sheet }) => sheet === this.tab || sheet === undefined).map((item) => fold(item.name)));
		for (const query of this.#sheet.queries ?? []) used.add(fold(rangeName(query.name)));
		if (name !== undefined) {
			if (typeof name !== 'string' || !name || name.length > MAX_NAME) refuse('invalid-name');
			if (used.has(fold(rangeName(name)))) refuse('name-in-use');
			return name;
		}
		let number = 1;
		while (used.has(`externaldata_${number}`)) number++;
		return `ExternalData_${number}`;
	}

	#checkRows({ columns, rows }: XlsQueryRows): void {
		if (!Array.isArray(columns) || !columns.length || !Array.isArray(rows)) refuse('invalid-query-rows');
		if (columns.some((column) => typeof column !== 'string' || column.length > MAX_NAME)) refuse('invalid-query-rows');
		if (rows.some((row) => !Array.isArray(row) || row.length !== columns.length)) refuse('invalid-query-rows');
	}

	#area(row: number, col: number, lines: number, columns: number): XlsRange {
		const range = { firstRow: row, firstCol: col, lastRow: row + lines - 1, lastCol: col + columns - 1 };
		if (range.lastRow > 65535 || range.lastCol > 255) refuse('invalid-range');
		return range;
	}

	#clear(range: XlsRange): void {
		for (let row = range.firstRow; row <= range.lastRow; row++)
			for (let col = range.firstCol; col <= range.lastCol; col++) this.touched.add(`${row},${col}`);
		this.editor.clear(this.tab, range);
	}

	/**
	 * Write the rows and return the workbook with them in place, for the parts that read cells.
	 * `whole` is the area with the columns that the user added and with the total row.
	 */
	#write(
		own: XlsRange, old: XlsRange | undefined, input: XlsQueryRows, headerRow: boolean, lead: number, overwrite: boolean,
		whole = own, added = 0, totalRow = false, filledTo?: number, calculated?: ReadonlyMap<number, string>, self?: string, list = false, before?: QueryMoves,
	): XlsWorkbook {
		const sheet = this.#sheet;
		const inside = ({ row, col }: XlsCell, range: XlsRange | undefined): boolean =>
			range !== undefined && row >= range.firstRow && row <= range.lastRow && col >= range.firstCol && col <= range.lastCol;
		const free = sheet.cells.every((cell) => !inside(cell, whole) || inside(cell, old) || (cell.value === null && cell.formula === undefined));
		if (!free && !overwrite) refuse('query-overlaps-cells');
		const other = (range: XlsRange): boolean => overlaps(range, whole) && !(old && overlaps(range, old));
		if (this.editor.merges(this.tab).some((merge) => overlaps(merge, whole))) refuse('merged-cell');
		if (sheet.lists?.some(({ range }) => other(range))) refuse('list-overlap');
		if (sheet.queries?.some(({ name, range }) => name !== self && range && other(range))) refuse('query-overlap');
		if (sheet.pivotTables?.some(({ range }) => overlaps(range, whole))) refuse('pivot-table-overlap');
		if (sheet.cells.some(({ arrayRange }) => arrayRange && overlaps(arrayRange, whole))) refuse('array-formula-range');

		const known = new Map(sheet.cells.map((cell) => [`${cell.row},${cell.col}`, cell]));
		const first = own.firstRow + (headerRow ? 1 : 0);
		const cells: XlsCell[] = [];
		const filled = old && Math.min(filledTo ?? Infinity, old.lastRow - (totalRow ? 1 : 0));
		if (old && filled !== undefined) this.#extendRules(list ? first : own.firstRow, filled, own, old.lastCol, list || filledTo !== undefined, before?.steps.some(({ refilled }) => refilled) ? filled : undefined);
		const usual = new Map<number, number | undefined>();
		const usualFormat = (col: number): number | undefined => {
			if (!usual.has(col)) usual.set(col, filled === undefined || !old || col > old.lastCol ? undefined : list ? this.#sameFormat(first, filled, col) : this.#usualFormat(old.firstRow, filled, col));
			return usual.get(col);
		};
		const put = (row: number, col: number, content: { value: XlsCellValue } | { formula: string }): void => {
			const key = `${row},${col}`;
			const xf = filled === undefined
				? (known.get(key)?.xf ?? (row > first ? known.get(`${first},${col}`)?.xf : undefined))
				: ((row > filled ? usualFormat(col) : undefined) ?? known.get(key)?.xf);
			this.touched.add(key);
			this.editor.setCell(this.tab, row, col, content, xf);
			const value = 'value' in content ? content.value : null;
			if (value !== null || 'formula' in content)
				cells.push({ row, col, value, xf: xf ?? this.editor.cellFormat(this.tab, row, col), ...('formula' in content ? { formula: content.formula } : {}) } as XlsCell);
		};
		if (headerRow) {
			if (lead) put(own.firstRow, own.firstCol, { value: null });
			input.columns.forEach((value, i) => put(own.firstRow, own.firstCol + lead + i, { value }));
		}
		input.rows.forEach((values, i) => {
			if (lead) put(first + i, own.firstCol, { value: i });
			values.forEach((value, j) => put(first + i, own.firstCol + lead + j, { value }));
		});
		if (!headerRow && !input.rows.length) put(own.firstRow, own.firstCol, { value: null });
		// Formulas next to the query go down with its rows.
		for (let col = own.lastCol + 1; col <= own.lastCol + added; col++) {
			const model = known.get(`${first},${col}`);
			const same = calculated?.get(col);
			if (same !== undefined) {
				for (let row = first; row < first + input.rows.length; row++) put(row, col, { formula: fromR1C1(same, row, col) });
				continue;
			}
			if (model?.formula === undefined || model.arrayRange) continue;
			const formula = toR1C1(model.formula, first, col);
			const last = filled ?? first;
			for (let row = last + 1; row < first + input.rows.length; row++) put(row, col, { formula: fromR1C1(formula, row, col) });
		}
		if (old) {
			// The list writes its total row itself.
			const end = whole.lastRow - (totalRow ? 1 : 0);
			if (old.lastRow > whole.lastRow || (totalRow && old.lastRow !== whole.lastRow))
				this.#clearOld({ ...old, firstRow: Math.min(old.lastRow, end + 1) }, end);
			// Cells of columns that are gone did not move with the others.
			if (old.lastCol > whole.lastCol) this.#clear({ ...old, firstCol: whole.lastCol + 1, lastRow: before ? before.range.lastRow + (totalRow ? 1 : 0) : old.lastRow });
		}
		const sheets = this.workbook.sheets.slice();
		const kept = sheet.cells.filter((cell) => !this.touched.has(`${cell.row},${cell.col}`));
		sheets[this.tab] = { ...sheet, cells: [...kept, ...cells].sort((a, b) => a.row - b.row || a.col - b.col) };
		return { ...this.workbook, sheets };
	}

	/**
	 * The format of new rows: the one that most of the first five rows have, with the header. Two of
	 * them have to share it, and of two that are as frequent the one that starts later counts. Of
	 * two in turns it is the one that the last of these rows does not have, as in Excel 16.
	 */
	#usualFormat(firstRow: number, lastRow: number, col: number): number | undefined {
		const counts = new Map<number, number>();
		const end = Math.min(lastRow, firstRow + USUAL_ROWS - 1);
		const looks = Array.from({ length: end - firstRow + 1 }, (_, i) => this.editor.cellFormat(this.tab, firstRow + i, col));
		if (inTurns(looks, Object.is) && inTurns(looks.map((xf, i) => `${xf};${ruleKey(this.#records, firstRow + i, col)}`), Object.is)) return looks.at(-2);
		for (const xf of looks) counts.set(xf, (counts.get(xf) ?? 0) + 1);
		let best: number | undefined;
		for (const [xf, count] of counts) if (count >= Math.min(2, end - firstRow + 1) && count >= (counts.get(best ?? -1) ?? 0)) best = xf;
		return best;
	}

	/** New rows get the conditional formats that are usual in the first rows. */
	#extendRules(firstRow: number, lastRow: number, own: XlsRange, lastCol: number, inserted: boolean, refilled?: number): void {
		if (own.lastRow <= lastRow) return;
		const rows = Array.from({ length: Math.min(lastRow - firstRow + 1, USUAL_ROWS) }, (_, i) => firstRow + i);
		const columns = Array.from({ length: Math.min(own.lastCol, lastCol) - own.firstCol + 1 }, (_, i) => {
			const col = own.firstCol + i;
			const usual = this.#usualFormat(firstRow, lastRow, col);
			return { col, rows: rows.filter((row) => this.editor.cellFormat(this.tab, row, col) === usual) };
		});
		extendRules(this.#records, { first: lastRow + 1, last: own.lastRow, inserted, ...(refilled === undefined ? {} : { refilled }), columns });
	}

	/** New rows of a list have the format of a column only when all its rows have it. */
	#sameFormat(firstRow: number, lastRow: number, col: number): number | undefined {
		const xf = this.editor.cellFormat(this.tab, firstRow, col);
		for (let row = firstRow + 1; row <= lastRow; row++) if (this.editor.cellFormat(this.tab, row, col) !== xf) return undefined;
		return xf;
	}

	/** Empty the rows of the old range below `end`. */
	#clearOld(range: XlsRange, end: number): void {
		const firstRow = Math.max(range.firstRow, end + 1);
		if (firstRow <= range.lastRow) this.#clear({ ...range, firstRow });
	}

	#nextColumns(old: readonly QueryColumn[], names: readonly string[], lead: number): QueryColumn[] {
		let id = Math.max(0, ...old.map((column) => column.id)) + 1;
		const own = old.filter(({ added }) => !added);
		const rowNumbers = lead ? own.splice(0, 1) : [];
		const next = names.map((name): QueryColumn => {
			const at = own.findIndex((column) => fold(column.name) === fold(name));
			return at >= 0 ? { ...own.splice(at, 1)[0]!, name } : { id: id++, field: 0, added: false, name, flags: 0 };
		});
		return [...rowNumbers, ...next, ...old.filter(({ added }) => added)];
	}

	#setRange(name: string, { firstRow, lastRow, firstCol, lastCol }: XlsRange): void {
		const formula = fromR1C1(`'${this.#sheet.name.replaceAll("'", "''")}'!R${firstRow + 1}C${firstCol + 1}:R${lastRow + 1}C${lastCol + 1}`, 0, 0);
		this.editor.references.define(rangeName(name), formula, { sheet: this.tab });
	}
}
