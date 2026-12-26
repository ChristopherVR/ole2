/**
 * Lists (tables) of a sheet: adding, changing and removing them. The records follow the
 * ones Excel 16 writes when it saves a table in a `.xls` file.
 *
 * @module legacy-excel-list-edit
 */
import { AUTO_FILTER_12, AUTO_FILTER_CRITERIA, encodeFilter, extendedRecords, type XlsFilter } from './legacy-excel-auto-filter.js';
import { compileFormula } from './legacy-excel-formula-compile.js';
import { applyFilters, filterCells, filterContext, shownText } from './legacy-excel-filter-rows.js';
import {
	describeFields, hasFilterButtons, LIST_STYLE, lookRecords, newField, newList, QUERY_LIST, readList, readListFilters, readLooks,
	setFieldButton, setFieldTotal, setFilterButtons, SHAREPOINT, SUBTOTALS, unlinkList, writeList,
	type ListData, type ListField, type XlsListStyle, type XlsListTotal,
} from './legacy-excel-list-codec.js';
import { isListRecord, joinList, listSpan, splitList, type XlsList } from './legacy-excel-list-record.js';
import { checkName } from './legacy-excel-reference-tables.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { checkRange, overlaps, type XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsRange, XlsSheet, XlsWorkbook } from './legacy-excel-workbook-types.js';

const FEATURE_HEADER = 0x0871;
const SORT = 0x0895;
const MAX_CAPTION = 255;
const XML_LIST = 2;
const DEFAULT_STYLE = 'TableStyleMedium2';

export interface XlsListColumnInput {
	/** New name; it is also written to the header cell. */
	name?: string;
	/** Result in the total row, a formula of its own or a label. */
	total?: XlsListTotal | { formula: string } | { text: string };
	/** `null` shows everything again. */
	filter?: XlsFilter | null;
	/** False hides the button of this column. */
	filterButton?: boolean;
	/** Formula for every data cell of the column, such as `[@Price]*[@Quantity]`. */
	formula?: string;
}

export interface XlsListInput {
	name?: string;
	/** All cells of the list, with its header and total rows. The first row and the filters stay. */
	range?: XlsRange;
	headerRow?: boolean;
	/** A new total row goes below the range and needs empty cells there. */
	totalRow?: boolean;
	filterButtons?: boolean;
	/** Name of a table style, or its settings; `null` for none. */
	style?: string | Partial<XlsListStyle> | null;
	/**
	 * Ends the link to a SharePoint server or an XML map: the list keeps its cells and is an ordinary
	 * one. The list of a query goes with `removeQueryTable`.
	 */
	source?: 'range';
	/** Changes by the current name of the column. */
	columns?: Readonly<Record<string, XlsListColumnInput>>;
	/** The time that filters such as `today` work with; the present unless given. */
	now?: Date;
}

export interface XlsNewListInput extends XlsListInput {
	range: XlsRange;
	/** Names for the columns; without them the header cells give the names. */
	columnNames?: readonly string[];
}

interface Stored {
	list: ListData;
	/** Position of the list and number of its records, with the filters, looks and sorting. */
	at: number;
	span: number;
	style: XlsListStyle;
	filters: Map<number, XlsFilter>;
	sorting: XlsRec[];
	/** Records about the list that this module does not know. */
	others: XlsRec[];
}

const fold = (text: string): string => text.toLowerCase();
const LIST_PARTS = new Set([LIST_STYLE, AUTO_FILTER_12, AUTO_FILTER_CRITERIA, SORT]);

/** Cells that an edit of lists writes, for the check of the result. */
export class ListEditor {
	readonly touched = new Set<string>();

	constructor(
		private readonly editor: XlsWorkbookEditor,
		private readonly workbook: XlsWorkbook,
		private readonly tab: number,
	) {}

	/** Returns the name of the list. */
	add(input: XlsNewListInput): string {
		const { range, headerRow = true, totalRow = false, columnNames, ...rest } = input;
		if (input.source !== undefined && input.source !== 'range') refuse('invalid-list-source');
		const area = checkRange(range);
		if (headerRow && area.lastRow === area.firstRow) refuse('list-needs-data-row');
		const id = this.#nextId();
		const list = newList(id, this.#freeName(input.name), area);
		this.#checkCells(area, undefined);
		list.header = headerRow;
		if (columnNames && columnNames.length !== area.lastCol - area.firstCol + 1) refuse('list-column-count');
		this.#renewFields(list, [], columnNames);
		const stored: Stored = {
			list, at: -1, span: 0, filters: new Map(), sorting: [], others: [],
			style: { name: DEFAULT_STYLE, firstColumn: false, lastColumn: false, rowStripes: true, columnStripes: false },
		};
		setFilterButtons(list, input.filterButtons ?? headerRow);
		delete rest.name;
		this.#change(stored, { ...rest, totalRow });
		this.#store(stored);
		return list.name;
	}

	update(name: string, change: XlsListInput): void {
		const stored = this.#find(name);
		const { list } = stored;
		if (change.name !== undefined && change.name !== list.name) list.name = this.#freeName(change.name, list.id);
		if (change.source !== undefined) {
			if (change.source !== 'range') refuse('invalid-list-source');
			if (list.source === QUERY_LIST) refuse('list-is-query');
			if (list.source !== 0) unlinkList(list);
		}
		// The server decides about the rows and columns of its lists.
		if (list.source === SHAREPOINT && (change.range || change.headerRow !== undefined || Object.values(change.columns ?? {}).some(({ formula }) => formula !== undefined)))
			refuse('list-is-sharepoint');
		if (change.range) this.#resize(stored, checkRange(change.range));
		this.#change(stored, change);
		this.#store(stored);
	}

	/** Leave the cells as a plain range, or empty them too. */
	remove(name: string, clear: boolean): void {
		const stored = this.#find(name);
		const { list } = stored;
		if (list.source === QUERY_LIST) refuse('list-is-query');
		if (stored.filters.size) this.#filterRows(list, new Map(), new Date());
		if (clear) this.#clear(list.range);
		this.editor.sheet(this.tab).records.splice(stored.at, stored.span);
		this.#dropHeader();
		this.editor.references.listsChanged();
	}

	/** Add a list over cells that a query has written; returns its number and those of its fields. */
	addForQuery(input: XlsNewListInput): { id: number; fields: number[] } {
		const stored = this.#find(this.add(input));
		const { list } = stored;
		list.source = QUERY_LIST;
		list.fields.forEach((field, i) => (field.query = i + 1));
		this.#store(stored);
		return { id: list.id, fields: list.fields.map(({ id }) => id) };
	}

	/** Give a list of a query its new cells and columns; returns the numbers of the fields. */
	refreshed(name: string, range: XlsRange, columns: readonly { id: number; caption: string; extra: boolean }[], now: Date): number[] {
		const stored = this.#find(name);
		const { list, filters } = stored;
		const old = list.fields;
		const moved = list.total && list.range.lastRow !== range.lastRow;
		// Totals first: they still name the columns that a formula can belong to.
		if (moved && old.some(({ totalFormula }) => totalFormula)) refuse('list-total-formula');
		if (filters.size) this.#showRows(list.range);
		const used = new Set<string>();
		const kept = new Map<number, XlsFilter>();
		list.fields = columns.map(({ id, caption, extra }, i) => {
			const at = old.findIndex((field) => field.query === id);
			const text = extra && at >= 0 ? old[at]!.caption : caption;
			if (!text || used.has(fold(text))) refuse('invalid-list-column');
			used.add(fold(text));
			const filter = filters.get(at);
			if (filter) kept.set(i, filter);
			if (filter && extra) refuse('filter-not-supported');
			const field = at < 0 ? newField(list.nextField++, text, hasFilterButtons(list)) : { ...old[at]!, caption: text };
			return { ...field, query: id };
		});
		list.range = range;
		stored.filters = kept;
		if (old.length !== columns.length) stored.sorting = [];
		if (list.total) this.#writeTotals(list);
		if (filters.size) {
			this.#filterRows(list, kept, now);
			this.#encodeFilters(stored, now);
		}
		this.#store(stored);
		return list.fields.map(({ id }) => id);
	}

	/** Take over a new text of a header cell; one that is no name for a column leaves the list as it is. */
	headerWritten(row: number, col: number, text: string): void {
		const item = headerAt(this.workbook.sheets[this.tab]!, row, col);
		if (!item || !text || text.length > MAX_CAPTION) return;
		const stored = this.#find(item.name);
		const at = col - stored.list.range.firstCol;
		if (stored.list.fields.some((field, i) => i !== at && fold(field.caption) === fold(text))) return;
		stored.list.fields[at]!.caption = text;
		this.#store(stored);
	}

	/** Make the list of a query an ordinary one. */
	detach(name: string): void {
		const stored = this.#find(name);
		stored.list.source = 0;
		for (const field of stored.list.fields) delete field.query;
		this.#store(stored);
	}

	get #records(): XlsRec[] {
		return this.editor.sheet(this.tab).records;
	}

	#find(name: string): Stored {
		const records = this.#records;
		for (let at = 0; at < records.length; at++) {
			if (!isListRecord(records[at]!.op)) continue;
			const joined = joinList(records, at);
			const list = readList(joined);
			if (!list || fold(list.name) !== fold(name)) continue;
			let span = listSpan(records, at);
			const own = (record: XlsRec): boolean => {
				if (!LIST_PARTS.has(record.op)) return false;
				const view = viewOf(record.data);
				if (record.op === LIST_STYLE) return view.getUint32(14, true) === list.id;
				if (record.op === AUTO_FILTER_12) return view.getUint32(40, true) === list.id;
				return true;
			};
			while (records[at + span] && own(records[at + span]!)) span++;
			const parts = records.slice(at, at + span);
			const looks = readLooks(parts).get(list.id);
			const filters = new Map<number, XlsFilter>();
			describeFields(list, readListFilters(parts)).forEach(({ filter }, column) => {
				if (filter) filters.set(column, filter);
			});
			const sortAt = parts.findIndex(({ op }) => op === SORT);
			return {
				list, at, span, filters,
				style: looks?.style ?? { firstColumn: false, lastColumn: false, rowStripes: false, columnStripes: false },
				sorting: sortAt < 0 ? [] : parts.slice(sortAt),
				others: parts.filter(({ op, data }) => op === LIST_STYLE && viewOf(data).getUint16(12, true) === 0),
			};
		}
		return refuse(this.workbook.sheets[this.tab]?.lists?.some((item) => fold(item.name) === fold(name)) ? 'list-not-supported' : 'list-not-found');
	}

	#nextId(): number {
		const ids = this.editor.references.lists().map(({ list }) => list.id);
		// Lists that cannot be read keep their numbers too.
		for (const { lists } of this.workbook.sheets) for (const { id } of lists ?? []) ids.push(id);
		return Math.max(0, ...ids) + 1;
	}

	#freeName(name: string | undefined, own?: number): string {
		const used = new Set(this.editor.references.names().map((item) => fold(item.name)));
		for (const { lists } of this.workbook.sheets) for (const item of lists ?? []) if (item.id !== own) used.add(fold(item.name));
		if (name !== undefined) {
			checkName(name);
			if (used.has(fold(name))) refuse('name-in-use');
			return name;
		}
		let number = 1;
		while (used.has(`table${number}`)) number++;
		return `Table${number}`;
	}

	/** Refuse cells that a list cannot cover. */
	#checkCells(range: XlsRange, own: number | undefined): void {
		const sheet = this.workbook.sheets[this.tab]!;
		if (this.editor.merges(this.tab).some((merge) => overlaps(merge, range))) refuse('merged-cell');
		if (sheet.lists?.some((item) => item.id !== own && overlaps(item.range, range))) refuse('list-overlap');
		if (sheet.pivotTables?.some((item) => overlaps(item.range, range))) refuse('pivot-table-overlap');
		if (sheet.autoFilter && overlaps(sheet.autoFilter.range, range)) refuse('sheet-filter-overlap');
		if (sheet.cells.some(({ arrayRange }) => arrayRange && overlaps(arrayRange, range))) refuse('array-formula-range');
	}

	#cell(row: number, col: number) {
		return this.workbook.sheets[this.tab]!.cells.find((cell) => cell.row === row && cell.col === col);
	}

	#set(row: number, col: number, content: Parameters<XlsWorkbookEditor['setCell']>[3], xf?: number): void {
		this.touched.add(`${row},${col}`);
		this.editor.setCell(this.tab, row, col, content, xf);
	}

	#clear(range: XlsRange): void {
		for (let row = range.firstRow; row <= range.lastRow; row++)
			for (let col = range.firstCol; col <= range.lastCol; col++) this.touched.add(`${row},${col}`);
		this.editor.clear(this.tab, range);
	}

	#needEmpty(range: XlsRange): void {
		const filled = ({ row, col, value, formula }: XlsWorkbook['sheets'][number]['cells'][number]): boolean =>
			row >= range.firstRow && row <= range.lastRow && col >= range.firstCol && col <= range.lastCol && (value !== null || formula !== undefined);
		if (this.workbook.sheets[this.tab]!.cells.some(filled)) refuse('list-overlaps-cells');
	}

	/** One field for every column of the range: a known one where `old` has it, otherwise a new one. */
	#renewFields(list: ListData, old: readonly (ListField | undefined)[], names?: readonly string[]): void {
		const { firstRow, firstCol, lastCol } = list.range;
		const used = new Set(old.flatMap((field) => (field ? [fold(field.caption)] : [])));
		let next = Math.max(list.nextField, 1);
		const fields: ListField[] = [];
		for (let col = firstCol; col <= lastCol; col++) {
			const known = old[col - firstCol];
			if (known) {
				fields.push(known);
				continue;
			}
			const cell = list.header ? this.#cell(firstRow, col) : undefined;
			const text = names?.[col - firstCol] ?? shownText(this.workbook, cell);
			if (names && (typeof text !== 'string' || !text || used.has(fold(text)))) refuse('invalid-list-column');
			const base = (text || `Column${col - firstCol + 1}`).slice(0, MAX_CAPTION - 5);
			let caption = base;
			for (let number = 2; used.has(fold(caption)); number++) caption = `${base}${number}`;
			used.add(fold(caption));
			fields.push(newField(next++, caption, hasFilterButtons(list)));
			if (list.header && (typeof cell?.value !== 'string' || cell.value !== caption || cell.formula !== undefined))
				this.#set(firstRow, col, { value: caption });
		}
		list.fields = fields;
		list.nextField = next;
	}

	#resize(stored: Stored, range: XlsRange): void {
		const { list } = stored;
		const old = list.range;
		if (JSON.stringify(old) === JSON.stringify(range)) return;
		if (list.source === QUERY_LIST) refuse('list-is-query');
		if (range.firstRow !== old.firstRow || !overlaps(old, range)) refuse('invalid-list-range');
		if (range.lastRow - range.firstRow + 1 <= (list.header ? 1 : 0) + (list.total ? 1 : 0)) refuse('list-needs-data-row');
		this.#checkCells(range, list.id);
		const totals = list.total && range.lastRow !== old.lastRow;
		if (list.total) {
			if (totals) this.#needEmpty({ ...range, firstRow: range.lastRow });
			this.#clear({ ...old, firstRow: old.lastRow });
		}
		list.range = range;
		const kept = Array.from({ length: range.lastCol - range.firstCol + 1 }, (_, i) => list.fields[range.firstCol + i - old.firstCol]);
		const filters = [...stored.filters];
		stored.filters.clear();
		for (const [column, filter] of filters) {
			const at = column + old.firstCol - range.firstCol;
			if (at >= 0 && at < kept.length) stored.filters.set(at, filter);
		}
		this.#renewFields(list, kept);
		// Without a column of the XML map the list is an ordinary one.
		if (list.source === XML_LIST && !list.fields.some(({ xml }) => xml.length)) unlinkList(list);
		// The cells to sort by can have left the list, so its order is no longer described.
		stored.sorting = [];
		if (stored.filters.size !== filters.length || range.lastRow !== old.lastRow) this.#showRows(old);
	}

	/** Rows that were hidden by a filter come back before the filters are worked out again. */
	#showRows(range: XlsRange): void {
		applyFilters(this.editor, this.workbook, this.tab, range, new Map(), filterContext(this.editor, this.workbook, new Date()));
	}

	#dataRange({ range, header, total }: ListData): XlsRange {
		return { ...range, firstRow: range.firstRow + (header ? 1 : 0), lastRow: range.lastRow - (total ? 1 : 0) };
	}

	#filterRows(list: ListData, filters: ReadonlyMap<number, XlsFilter>, now: Date): void {
		const byColumn = new Map([...filters].map(([column, filter]) => [column + list.range.firstCol, filter]));
		applyFilters(this.editor, this.workbook, this.tab, this.#dataRange(list), byColumn, filterContext(this.editor, this.workbook, now));
	}

	#change(stored: Stored, change: XlsListInput): void {
		const { list, filters } = stored;
		const now = change.now ?? new Date();
		if (change.headerRow !== undefined && change.headerRow !== list.header && stored.at >= 0) this.#setHeader(stored, change.headerRow);
		if (change.filterButtons !== undefined && change.filterButtons !== hasFilterButtons(list)) {
			if (change.filterButtons && !list.header) refuse('list-has-no-header');
			setFilterButtons(list, change.filterButtons);
			if (!change.filterButtons && filters.size) {
				filters.clear();
				this.#extended = [];
				this.#filterRows(list, filters, now);
			}
		}
		const { style } = change;
		if (style === null) stored.style = { firstColumn: false, lastColumn: false, rowStripes: false, columnStripes: false };
		else if (typeof style === 'string') stored.style = { ...stored.style, name: style };
		else if (style) stored.style = { ...stored.style, ...style };
		if (stored.style.name !== undefined && (typeof stored.style.name !== 'string' || stored.style.name.length > MAX_CAPTION)) refuse('invalid-style');
		if (change.totalRow !== undefined && change.totalRow !== list.total) this.#setTotalRow(list, change.totalRow);
		else if (change.range && list.total) this.#writeTotals(list);
		let filtered = change.range !== undefined && filters.size > 0;
		// The whole list has to be in place before formulas refer to it.
		const columns = Object.entries(change.columns ?? {}).map(([name, input]) => {
			const at = list.fields.findIndex((field) => fold(field.caption) === fold(name));
			return at < 0 ? refuse('list-column-not-found') : { at, input };
		});
		for (const { at, input } of columns) if (input.name !== undefined) this.#rename(list, at, input.name);
		this.#publish(stored);
		for (const { at, input } of columns) {
			const field = list.fields[at]!;
			const col = list.range.firstCol + at;
			if (input.formula !== undefined) {
				const { firstRow, lastRow } = this.#dataRange(list);
				for (let row = firstRow; row <= lastRow; row++) this.#set(row, col, { formula: input.formula });
			}
			if (input.total !== undefined) this.#setTotal(list, at, input.total);
			if (input.filterButton !== undefined) {
				if (!hasFilterButtons(list)) refuse('list-has-no-filter');
				setFieldButton(field, input.filterButton);
			}
			// The results of new formulas are not known yet.
			if (input.formula !== undefined && (input.filter || filters.has(at))) refuse('filter-not-supported');
			if (input.filter === undefined) continue;
			if (input.filter && !hasFilterButtons(list)) refuse('list-has-no-filter');
			filtered = true;
			if (input.filter) filters.set(at, input.filter);
			else filters.delete(at);
			field.filter = new Uint8Array();
		}
		if (filtered) this.#filterRows(list, filters, now);
		if (filtered) this.#encodeFilters(stored, now);
	}

	/** Records of filters that need more than `AUTOFILTER`, made when filters change. */
	#extended: XlsRec[] | undefined;

	#encodeFilters({ list, filters }: Stored, now: Date): void {
		const data = this.#dataRange(list);
		const context = filterContext(this.editor, this.workbook, now);
		this.#extended = [];
		for (const field of list.fields) field.filter = new Uint8Array();
		for (const [column, filter] of [...filters].sort(([a], [b]) => a - b)) {
			const cells = filterCells(this.workbook, this.tab, data, list.range.firstCol + column);
			const { body, extended } = encodeFilter(filter, cells, context);
			list.fields[column]!.filter = new ByteWriter().u16(0).bytes(body).done();
			if (extended) this.#extended.push(...extendedRecords(extended, column, { ...list.range, lastRow: data.lastRow }, list.id, false));
		}
	}

	#setHeader({ list, filters }: Stored, on: boolean): void {
		const { range } = list;
		if (!on) {
			if (filters.size) {
				filters.clear();
				this.#extended = [];
				this.#filterRows(list, filters, new Date());
			}
			setFilterButtons(list, false);
			this.#clear({ ...range, lastRow: range.firstRow });
			list.range = { ...range, firstRow: range.firstRow + 1 };
			list.header = false;
			return;
		}
		if (range.firstRow === 0) refuse('list-overlaps-cells');
		const row = { ...range, firstRow: range.firstRow - 1, lastRow: range.firstRow - 1 };
		this.#checkCells(row, list.id);
		this.#needEmpty(row);
		list.range = { ...range, firstRow: row.firstRow };
		list.header = true;
		for (const field of list.fields) {
			field.headerFormat = new Uint8Array();
			delete field.headerStyle;
		}
		list.fields.forEach((field, i) => this.#set(row.firstRow, range.firstCol + i, { value: field.caption }));
		setFilterButtons(list, true);
	}

	#setTotalRow(list: ListData, on: boolean): void {
		const { range } = list;
		if (!on) {
			this.#clear({ ...range, firstRow: range.lastRow });
			list.range = { ...range, lastRow: range.lastRow - 1 };
			list.total = false;
			for (const field of list.fields) setFieldTotal(field, 'none');
			return;
		}
		if (range.lastRow === 65535) refuse('list-overlaps-cells');
		const row = { ...range, firstRow: range.lastRow + 1, lastRow: range.lastRow + 1 };
		this.#checkCells(row, list.id);
		this.#needEmpty(row);
		list.range = { ...range, lastRow: row.lastRow };
		list.total = true;
		if (list.fields.every(({ total, totalText }) => !total && totalText === undefined)) setFieldTotal(list.fields[0]!, 'none', { text: 'Total' });
		this.#writeTotals(list);
	}

	/** Write the cells of the total row from what the columns say. */
	#writeTotals(list: ListData): void {
		list.fields.forEach((field, at) => {
			const name = describeFields(list, new Map())[at]!.total;
			if (name === 'custom') refuse('list-total-formula');
			this.#writeTotal(list, at, name === 'none' ? { value: field.totalText ?? null } : { formula: this.#subtotal(list, at, name) });
		});
	}

	#subtotal(list: ListData, at: number, total: string): string {
		const { firstRow, lastRow } = this.#dataRange(list);
		const letters = columnName(list.range.firstCol + at);
		return `SUBTOTAL(${SUBTOTALS[total]},${letters}${firstRow + 1}:${letters}${lastRow + 1})`;
	}

	#writeTotal(list: ListData, at: number, content: { value: string | null } | { formula: string }): void {
		const { lastRow, firstCol } = list.range;
		const col = firstCol + at;
		// A result looks like the numbers above it.
		const xf = 'formula' in content && !this.#cell(lastRow, col) ? this.#cell(lastRow - 1, col)?.xf : undefined;
		this.#set(lastRow, col, content, xf);
	}

	#setTotal(list: ListData, at: number, total: NonNullable<XlsListColumnInput['total']>): void {
		if (!list.total) refuse('list-has-no-total');
		const field = list.fields[at]!;
		if (typeof total === 'string') {
			if (total !== 'none' && !(total in SUBTOTALS)) refuse('invalid-list-total');
			setFieldTotal(field, total);
			this.#writeTotal(list, at, total === 'none' ? { value: null } : { formula: this.#subtotal(list, at, total) });
			return;
		}
		if ('text' in total) {
			if (typeof total.text !== 'string') refuse('invalid-list-total');
			setFieldTotal(field, 'none', { text: total.text });
			this.#writeTotal(list, at, { value: total.text });
			return;
		}
		const { references } = this.editor;
		references.scopeSheet = this.tab;
		const place = { row: list.range.lastRow, col: list.range.firstCol + at };
		const { rgce, extra } = compileFormula(total.formula, references, { kind: 'cell', ...place });
		// The record has no room for the constants of an array.
		if (extra.length) refuse('invalid-list-total');
		setFieldTotal(field, 'custom', { formula: rgce });
		this.#writeTotal(list, at, { formula: total.formula });
	}

	#rename(list: ListData, at: number, name: string): void {
		if (typeof name !== 'string' || !name || name.length > MAX_CAPTION) refuse('invalid-list-column');
		if (list.fields.some((field, i) => i !== at && fold(field.caption) === fold(name))) refuse('invalid-list-column');
		list.fields[at]!.caption = name;
		if (list.header) this.#set(list.range.firstRow, list.range.firstCol + at, { value: name });
	}

	/** Write the list as it is, so that formulas compiled next can refer to it. */
	#publish(stored: Stored): void {
		this.#store(stored, true);
	}

	#store(stored: Stored, draft = false): void {
		const { list } = stored;
		const records = this.#records;
		if (!records.some(({ op }) => op === FEATURE_HEADER)) {
			const header = new ByteWriter().u16(FEATURE_HEADER).bytes(new Uint8Array(10)).u16(5).u8(1).u32(NO_LIST).u32(NO_LIST).u32(1).u16(0);
			const first = records.findIndex(({ op }) => isListRecord(op) || op === LIST_STYLE);
			records.splice(first < 0 ? records.length - 1 : first, 0, rec(FEATURE_HEADER, header.done()));
			if (stored.at >= 0 && first >= 0) stored.at++;
		}
		const joined = writeList(list);
		const parts = splitList(joined.op, joined.data);
		const extended = this.#extended ?? records.slice(stored.at, stored.at + stored.span).filter(({ op }) => op === AUTO_FILTER_12 || op === AUTO_FILTER_CRITERIA);
		if (stored.at < 0) stored.at = records.length - 1;
		const looks = lookRecords(list.id, list.name, stored.style);
		// Formats of the rows that the file gave apart from the style.
		if (stored.others[0]) looks[0] = stored.others[0];
		const next = [...parts, ...extended, ...looks, ...stored.sorting];
		records.splice(stored.at, stored.span, ...next);
		stored.span = next.length;
		this.editor.references.listsChanged();
		if (draft) return;
		const highest = Math.max(this.#nextId(), list.id + 1);
		for (const { records: all } of this.editor.stream.substreams)
			for (const record of all) {
				if (record.op !== FEATURE_HEADER || record.data.length < 27) continue;
				record.data = record.data.slice();
				viewOf(record.data).setUint32(23, highest, true);
			}
	}

	#dropHeader(): void {
		const records = this.#records;
		if (records.some(({ op }) => isListRecord(op))) return;
		const at = records.findIndex(({ op }) => op === FEATURE_HEADER);
		if (at >= 0) records.splice(at, 1);
	}
}

/** The list whose header has this cell. */
export function headerAt({ lists }: XlsSheet, row: number, col: number): XlsList | undefined {
	return lists?.find(({ range, headerRow, fields }) => fields && headerRow && row === range.firstRow && col >= range.firstCol && col <= range.lastCol);
}

const NO_LIST = 0xffffffff;

function columnName(col: number): string {
	return col < 26 ? String.fromCharCode(65 + col) : columnName(Math.floor(col / 26) - 1) + String.fromCharCode(65 + (col % 26));
}
