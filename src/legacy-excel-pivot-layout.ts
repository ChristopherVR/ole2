/**
 * Calculates a pivot table from its cache: which items each axis shows and in what
 * order, the lines with subtotals and grand totals, the summaries, and the cells
 * they fill, in the tabular form that `.xls` tables have.
 *
 * @module legacy-excel-pivot-layout
 */
import { compareText, errorOf, generalText, round15, XlsCalcError, type Scalar } from './legacy-excel-calc-values.js';
import { axisIndex, axisItems, recordValue, type PivotCacheData } from './legacy-excel-pivot-cache.js';
import { PivotFormula } from './legacy-excel-pivot-formula.js';
import { byValue, labelPasses, quickSort, valuePasses } from './legacy-excel-pivot-filters.js';
import { sortFunction, sortValue } from './legacy-excel-pivot-rules.js';
import { readNewer, type NewerView, type PivotFilter } from './legacy-excel-pivot-newer.js';
import { mergeRuns, middles, newerCells, newerHead, type PivotLook } from './legacy-excel-pivot-newer-cells.js';
import { dateParts, isDate, itemKey, type PivotItem } from './legacy-excel-pivot-items.js';
import {
	ALL_ITEMS,
	BLANK_LINE,
	FIELD_BITS,
	isClosed,
	mergesLabels,
	ADDL,
	emptyResults,
	grandCaption,
	isBare,
	NEXT,
	pageLayout,
	PREVIOUS,
	totalsAtTop,
	VALUES,
	type PivotLine,
	type PivotView,
	type ViewField,
} from './legacy-excel-pivot-view.js';
import { refuse } from './legacy-excel-stream-model.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg-text.js';
import type { XlsCellValue, XlsErrorCode } from './legacy-excel-workbook-types.js';

/** What a cell is for; decides its border and number format. */
export interface PivotCell {
	row: number;
	col: number;
	value: XlsCellValue;
	/** Edges drawn, as in Excel's classic format; `follow` cells continue a label. */
	left: 'line' | 'none' | 'white' | 'auto';
	top: 'line' | 'none' | 'white' | 'auto';
	right: boolean;
	bottom: boolean;
	/** A field caption, which gets a drop-down. */
	button: boolean;
	numFmt?: number;
	date?: boolean;
	align?: 'left' | 'center';
	/** Centered between the edges above and below, with line breaks. */
	middle?: boolean;
	/** Last row and column of the merged cell that starts here. */
	to?: [number, number];
	/** Format in the layouts of Excel 2007 and later, which replaces the borders. */
	look?: PivotLook;
}

const MAX_CELLS = 1_000_000;
const MAX_LINES = 65536;
/** Paths of items that a filter by value looks at, those without data among them. */
const MAX_PATHS = 2_000_000;
/** Subtotal bit to summary function: sum, count, average, max, min, product, numbers, deviations, variances. */
const SUBTOTAL_NAMES = ['', 'Sum', 'Count', 'Average', 'Max', 'Min', 'Product', 'Count', 'StdDev', 'StdDevp', 'Var', 'Varp'];
/** Averages, deviations and variances, which are an error without values. */
const FAILING = [2, 7, 8, 9, 10];
const ERROR_CODES = new Map(Object.entries(BIFF_ERRORS).map(([code, text]) => [text, Number(code)]));
const COUNT_NUMBERS = 6;
/** What each function is calculated from. Records are always counted. */
const GATHERED = [['sum'], [], ['sum', 'count'], ['max'], ['min'], ['product'], ['count'], ...Array.from({ length: 4 }, () => ['sum', 'count', 'squares'])];
/** Lists that sort by position, not by text. */
const LISTS = [
	'sun mon tue wed thu fri sat',
	'sunday monday tuesday wednesday thursday friday saturday',
	'jan feb mar apr may jun jul aug sep oct nov dec',
	'january february march april may june july august september october november december',
].map((list) => list.split(' '));

/** Ascending order of items: numbers and dates, text, logical values, errors, blank. */
export function compareItems(a: PivotItem, b: PivotItem): number {
	const rank = (item: PivotItem): number =>
		item === null ? 4 : typeof item === 'number' || isDate(item) ? 0 : typeof item === 'string' ? 1 : typeof item === 'boolean' ? 2 : 3;
	const [x, y] = [rank(a), rank(b)];
	if (x !== y) return x - y;
	if (typeof a === 'string' && typeof b === 'string') {
		for (const list of LISTS) {
			const [i, k] = [list.indexOf(a.toLowerCase()), list.indexOf(b.toLowerCase())];
			if (i >= 0 && k >= 0) return i - k;
		}
		return compareText(a, b);
	}
	if (x === 0) return amount(a) - amount(b);
	if (x === 2) return Number(a) - Number(b);
	return itemKey(a) < itemKey(b) ? -1 : itemKey(a) > itemKey(b) ? 1 : 0;
}
const amount = (item: PivotItem): number => (typeof item === 'number' ? item : isDate(item) ? item.date : 0);

type Result = number | null | { error: XlsErrorCode };

/** Summary of values; blank when there is nothing to summarize. */
function summarize(values: readonly PivotItem[], fn: number): Result {
	const present = values.filter((value) => value !== null);
	if (!present.length) return null;
	if (fn === 1) return present.length;
	const numbers: number[] = [];
	for (const value of present) {
		if (typeof value === 'object' && !isDate(value)) {
			if (fn !== 6) return { error: value.error };
		} else if (typeof value === 'number' || isDate(value)) numbers.push(amount(value));
	}
	const count = numbers.length;
	const total = numbers.reduce((sum, value) => sum + value, 0);
	switch (fn) {
		case 0:
			return total;
		case 2:
			return count ? total / count : { error: '#DIV/0!' };
		case 3:
			return numbers.reduce((max, value) => Math.max(max, value), count ? -Infinity : 0);
		case 4:
			return numbers.reduce((min, value) => Math.min(min, value), count ? Infinity : 0);
		case 5:
			return count ? numbers.reduce((product, value) => product * value, 1) : 0;
		case 6:
			return count;
	}
	const sample = fn === 7 || fn === 9;
	if (count < (sample ? 2 : 1)) return { error: '#DIV/0!' };
	const mean = total / count;
	const variance = numbers.reduce((sum, value) => sum + (value - mean) ** 2, 0) / (sample ? count - 1 : count);
	return fn > 8 ? variance : Math.sqrt(variance);
}

function evaluate(formula: PivotFormula, values: readonly Result[]): Result {
	const result = formula.evaluate(
		values.map((value): Scalar => (typeof value === 'object' && value ? errorOf(value.error) : value)),
	);
	if (result instanceof XlsCalcError) return { error: result.code };
	return typeof result === 'string' ? { error: '#VALUE!' } : Number(result);
}

type Record = PivotCacheData['records'][number];

/** What a filter by value left of the items without data. */
interface Chosen {
	/** Number of fields down to the one with the filter. */
	depth: number;
	/** Paths of items without data that passed. */
	empties: number[][];
	/** The one value whose lines it bears on. */
	value?: number;
}

export class PivotLayout {
	#records: Record[];
	readonly #cache: PivotCacheData;
	readonly #view: PivotView;
	/** Items of each placed field that the table shows, by position in the field. */
	readonly #shown = new Map<number, Set<number>>();
	readonly #positions = new Map<number, Map<number, number>>();
	#totals = new Map<string, Result>();
	readonly #newer: NewerView | undefined;
	readonly #empty: ReturnType<typeof emptyResults>;

	constructor(
		cache: PivotCacheData,
		view: PivotView,
		private readonly date1904 = false,
		private readonly now = new Date(),
	) {
		// A sort moves the items of the table; the results of a cube keep the order of its members.
		const { cube } = cache;
		const stored = (places: readonly (readonly [number, number])[]) => places.map(([field, item]) => [field, view.fields[field]!.items?.[item]?.cache ?? item] as const);
		this.#cache = !cube ? cache : {
			...cache,
			cube: { ...cube, result: (places, value) => cube.result(stored(places), value), exists: (places) => cube.exists(stored(places)), order: (places) => cube.order(stored(places)) },
		};
		this.#view = view;
		this.#newer = readNewer(view);
		this.#empty = emptyResults(view);
		if (!view.values.length) refuse('pivot-needs-value');
		for (const [index, field] of view.fields.entries()) {
			if (!field.items) continue;
			this.#index(index);
		}
		const pages = view.pages.map(({ field, item }) => ({ field, item: item === ALL_ITEMS ? undefined : item }));
		const formulas = this.#formulaFields();
		const records = cache.records.filter((record) => {
			for (const { field, item } of pages)
				if (item !== undefined && this.#position(record, field) !== item) return false;
			for (const [field] of this.#positions) {
				// Formulas work with hidden items as well.
				if (formulas.includes(field) || pages.some((page) => page.field === field && page.item !== undefined)) continue;
				if (view.fields[field]!.items![this.#position(record, field)]?.hidden) return false;
			}
			return true;
		});
		this.#records =
			!formulas.length
				? records
				: [...records, ...this.#calculateItems(records, formulas)].filter((record) =>
						formulas.every((field) => !view.fields[field]!.items![this.#position(record, field)]!.hidden),
					);
		for (const field of [...view.rows, ...view.columns]) if (field !== VALUES) this.#sort(field);
		// Every field picks its best items out of all records, not of what others leave.
		const kept = [...view.rows, ...view.columns].flatMap((field) => (field === VALUES ? [] : [this.#best(field)]));
		for (const set of kept) if (set) this.#shown.set(set.field, set.items);
		if (this.#shown.size)
			this.#records = this.#records.filter((record) =>
				[...this.#shown].every(([field, items]) => items.has(this.#position(record, field))),
			);
		// The results of a cube are what its filters leave.
		if (this.#newer?.filters.length && !cache.cube) this.#applyFilters(this.#newer.filters);
		this.#totals.clear();
	}

	/** Filters by label come first; those by value look at the items of a field beside each other. */
	#applyFilters(filters: readonly PivotFilter[]): void {
		const { rows, columns } = this.#view;
		for (const filter of filters) {
			if (byValue(filter)) continue;
			const { field } = filter;
			const items = this.#view.fields[field]!.items ?? refuse('pivot-filter-not-supported');
			const passed = new Set(items.flatMap((_, at) => (labelPasses(filter, this.#label(field, at), this.now) ? [at] : [])));
			this.#shown.set(field, passed);
			this.#records = this.#records.filter((record) => passed.has(this.#position(record, field)));
		}
		// A filter by value leaves the items of the other axis alone, even those without data after it.
		// Each filter does look at what the ones before it left, on either axis.
		const axes = [rows, columns];
		for (const [field, items] of this.#shown) this.#allowed.set(field, items);
		const lines = [this.#records, this.#records];
		for (const filter of filters) {
			if (!byValue(filter)) continue;
			const { field, value } = filter;
			const at = axes.findIndex((axis) => axis.includes(field));
			const axis = axes[at] ?? refuse('pivot-filter-not-supported');
			const list = axis.indexOf(VALUES);
			const placed = axis.slice(0, axis.indexOf(field) + 1).filter((other) => other !== VALUES);
			const key = (record: Record): string => placed.map((other) => this.#position(record, other)).join();
			// Inside the list of values it only bears on the lines of its own value.
			if (list >= 0 && list < axis.indexOf(field)) {
				const own = this.#valueRecords[at]!.get(value) ?? lines[at]!;
				const passed = this.#passing(filter, placed, own, at, value);
				this.#valueRecords[at]!.set(value, own.filter((record) => passed.has(key(record))));
				continue;
			}
			const kept = this.#keepsEmpty();
			const passed = this.#passing(filter, placed, this.#records, at);
			if (!passed.size && placed.length > 1 && (this.#records.length || kept) && !this.#chosen[at]!.at(-1)!.empties.length) this.#emptied.add(axis);
			const test = (record: Record): boolean => passed.has(key(record));
			// Once nothing is left there is no total to keep either, unless items without data are.
			if (this.#records.length || !kept) this.#before = this.#records.length ? this.#records : undefined;
			this.#first ??= this.#records;
			lines[at] = lines[at]!.filter(test);
			this.#records = this.#records.filter(test);
			this.#shown.set(field, new Set(lines[at].map((record) => this.#position(record, field))));
			// Columns keep a total in this way only where there are no rows.
			if (at === 0 || !rows.some((other) => other !== VALUES)) this.#findStale(axis);
		}
		this.#lineRecords = lines;
	}

	/** Records before the first and before the last filter by value. */
	#first: Record[] | undefined;
	#before: Record[] | undefined;
	/** Lines whose results Excel leaves as they were, with the items or the records they still tell of. */
	readonly #left = new Map<PivotLine, { line: PivotLine; before: boolean }>();
	/** Items of each axis without a record left, by their path, with the path whose total they show. */
	readonly #stale = new Map<readonly number[], Map<string, { path: number[]; before: boolean }>>();

	/**
	 * Excel does not clear the total of an item when a filter by value takes all its records. It shows
	 * that of the item before it, or what the filter had worked out last when there is none.
	 */
	#findStale(axis: readonly number[]): void {
		const found = new Map<string, { path: number[]; before: boolean }>();
		this.#stale.set(axis, found);
		const before = this.#before;
		if (!before) return;
		const real = axis.filter((field) => field !== VALUES);
		const paths = (records: readonly Record[], level: number): Set<string> =>
			new Set(records.map((record) => real.slice(0, level + 1).map((field) => this.#position(record, field)).join()));
		const sorted = (keys: Iterable<string>): number[][] =>
			[...keys].map((key) => key.split(',').map(Number)).sort((a, b) => a.map((at, i) => at - b[i]!).find((order) => order) ?? 0);
		for (let level = 0; level < real.length - 1; level++) {
			const live = paths(this.#records, level);
			const earlier = sorted(paths(before, level)).at(-1);
			let last: number[] | undefined;
			for (const path of sorted(paths(this.#first!, level))) {
				if (live.has(path.join())) last = path;
				else if (last) found.set(path.join(), { path: last, before: false });
				else if (earlier) found.set(path.join(), { path: earlier, before: true });
			}
		}
	}

	/** Whether the lines of both axes are known. */
	#laid = false;

	/** Records behind the total that an item without a record left shows. */
	#staleRecords(axis: readonly number[], path: readonly number[]): Record[] | undefined {
		const from = this.#stale.get(axis)?.get(path.join());
		const real = axis.filter((field) => field !== VALUES);
		return from && this.#under(from.before ? this.#before! : this.#records, real, from.path);
	}

	/** Records by the items of the outer fields of an axis, for each list of records and number of fields. */
	readonly #paths = new WeakMap<readonly Record[], Map<string, Map<string, Record[]>>>();

	/** Records that have the items of a path. */
	#under(records: readonly Record[], placed: readonly number[], path: readonly number[]): Record[] {
		const fields = placed.slice(0, path.length);
		let known = this.#paths.get(records);
		if (!known) this.#paths.set(records, (known = new Map()));
		let groups = known.get(fields.join());
		if (!groups) {
			known.set(fields.join(), (groups = new Map()));
			for (const record of records) {
				const key = fields.map((field) => this.#position(record, field)).join();
				const group = groups.get(key);
				if (group) group.push(record);
				else groups.set(key, [record]);
			}
		}
		return groups.get(path.join()) ?? [];
	}

	/** The next item of each path without data, by the items before it. */
	readonly #next = new WeakMap<readonly number[][], Map<string, Set<number>>>();

	/** Items without data that a filter by value left right inside a path. */
	#emptyInside(empties: readonly number[][], path: readonly number[]): Iterable<number> {
		let next = this.#next.get(empties);
		if (!next) {
			this.#next.set(empties, (next = new Map()));
			for (const empty of empties)
				for (let level = 0; level < empty.length; level++) {
					const key = empty.slice(0, level).join();
					const items = next.get(key);
					if (items) items.add(empty[level]!);
					else next.set(key, new Set([empty[level]!]));
				}
		}
		return next.get(path.join()) ?? [];
	}

	/** Notes the lines of an axis that show a total of something else. */
	#findLeft(axis: readonly number[], lines: readonly PivotLine[]): void {
		const stale = this.#stale.get(axis);
		if (!stale) return;
		for (const line of lines) {
			const { type, path } = line;
			if (type === BLANK_LINE || line.block) continue;
			if (type === 13) {
				if (this.#before && !this.#records.length && this.#keepsEmpty()) this.#left.set(line, { line, before: true });
				continue;
			}
			// A collapsed item has no items at the levels between it and the list of values.
			const from = stale.get(path.filter((at, i) => axis[i] !== VALUES && at >= 0).join());
			if (!from) continue;
			let next = 0;
			this.#left.set(line, { line: { ...line, path: path.map((at, i) => (axis[i] === VALUES || at < 0 ? at : from.path[next++]!)) }, before: from.before });
		}
	}

	/** Whether filters by value took items without data. */
	#keepsEmpty(): boolean {
		return this.#chosen.flat().some(({ empties }) => empties.length);
	}

	/** Result with the records before the last filter by value. */
	#earlier(row: PivotLine, column: PivotLine, value: number): XlsCellValue {
		const [records, totals, groups] = [this.#records, this.#totals, this.#groups];
		[this.#records, this.#totals, this.#groups] = [this.#before!, this.#oldTotals, this.#oldGroups];
		try {
			return this.#cell(row, column, value);
		} finally {
			[this.#records, this.#totals, this.#groups] = [records, totals, groups];
		}
	}
	/** Results and records by their items before the last filter by value. */
	readonly #oldTotals = new Map<string, Result>();
	readonly #oldGroups = new Map<string, Record[]>();

	/**
	 * Paths of the items that pass a filter by value, each beside those with the same outer items. Items
	 * that the table shows without data take part with a zero, and so does everything inside of them.
	 */
	#passing(filter: PivotFilter, placed: readonly number[], records: readonly Record[], at: number, value?: number): Set<string> {
		const state = this.#chosen[at]!;
		const axis = [this.#view.rows, this.#view.columns][at]!;
		const earlier = state.filter((one) => one.value === undefined || one.value === value);
		const fails = this.#fails(filter.value);
		const passed = new Set<string>();
		const empties: number[][] = [];
		const slots: number[] = [];
		let opened = 0;
		const open = (level: number, group: readonly Record[], path: number[]): void => {
			const field = placed[level]!;
			const groups = this.#split(field, group);
			const bare = new Set(this.#withoutData(field, path, group, groups, earlier));
			for (const item of bare) groups.set(item, []);
			// When another filter by value has left nothing, the items that had data before it take part.
			if (!this.#records.length && !earlier.length)
				for (const record of this.#under(this.#first ?? [], placed, path)) {
					const item = this.#position(record, field);
					if (!groups.has(item)) groups.set(item, []);
				}
			if ((opened += groups.size) > MAX_PATHS) refuse('pivot-table-too-large');
			if (level < placed.length - 1) {
				for (const [item, inner] of [...groups].sort(([a], [b]) => a - b)) {
					// A filter does not look into a collapsed item without data, so that one stays.
					if (bare.has(item) && this.#view.fields[field]!.items![item]!.collapsed && !this.#under(this.#first ?? [], placed, [...path, item]).length) empties.push([...path, item]);
					else open(level + 1, inner, [...path, item]);
				}
				return;
			}
			const totals = this.#ranking(field, filter.value, group);
			// Where the filters before have left nothing, items keep the results they had.
			const over = !this.#records.length && !earlier.length && this.#before !== undefined && this.#keepsEmpty();
			const codes = new Map<number, number>();
			// Without a number to add up, a result counts as zero too.
			for (const [item, own] of groups) {
				const left = own.length ? undefined : this.#staleRecords(axis, [...path, item]) ?? (over ? this.#under(this.#before!, placed, [...path, item]) : undefined);
				const result = this.#summary(left ?? own, filter.value);
				if (result && typeof result === 'object') codes.set(item, ERROR_CODES.get(result.error)!);
				if (left && typeof result === 'number') totals.set(item, result);
				else if (result && typeof result === 'object') totals.set(item, NaN);
				// Without any value it depends on what the table shows for that.
				else if (!own.length || result === null) totals.set(item, fails ? NaN : 0);
			}
			for (const item of valuePasses(filter, totals, slots, codes)) {
				const next = [...path, item];
				passed.add(next.join());
				if (!groups.get(item)!.length) empties.push(next);
			}
		};
		open(0, records, []);
		const depth = placed.length;
		for (const one of earlier) one.empties = one.empties.filter((path) => path.length > depth && passed.has(path.slice(0, depth).join()));
		state.push({ depth, empties, ...(value === undefined ? {} : { value }) });
		return passed;
	}

	/** Where each record stands in the table: by its line in the rows, then by its column. */
	#places(): ReadonlyMap<Record, number> {
		if (this.#placed) return this.#placed;
		const { rows, columns, rowLines, columnLines } = this.#view;
		const number = (axis: readonly number[], lines: readonly PivotLine[]): Map<Record, number> => {
			const found = new Map<Record, number>();
			lines.forEach((line, at) => {
				if (line.type || line.block || line.path.length < axis.length) return;
				for (const record of this.#group(this.#filter(axis, line))) if (!found.has(record)) found.set(record, at);
			});
			return found;
		};
		const [down, across] = [number(rows, rowLines), number(columns, columnLines)];
		const last = [rowLines.length, columnLines.length] as const;
		return (this.#placed = new Map(this.#records.map((record) => [record, (down.get(record) ?? last[0]) * (last[1] + 1) + (across.get(record) ?? last[1])])));
	}
	#placed: ReadonlyMap<Record, number> | undefined;

	/** Of several errors in a total, Excel shows the one that comes first in the table. */
	#firstError(records: readonly Record[], field: number): Result | undefined {
		let first: { place: number; error: XlsErrorCode } | undefined;
		let several = false;
		for (const record of records) {
			const value = this.#made.has(record) ? null : recordValue(this.#cache, record, field);
			if (typeof value !== 'object' || !value || isDate(value)) continue;
			const place = this.#places().get(record) ?? Infinity;
			several ||= first !== undefined && first.error !== value.error;
			if (!first || place < first.place) first = { place, error: value.error };
		}
		return several ? { error: first!.error } : undefined;
	}

	/** Records by the item of a field. */
	#split(field: number, records: readonly Record[]): Map<number, Record[]> {
		const groups = new Map<number, Record[]>();
		for (const record of records) {
			const at = this.#position(record, field);
			const group = groups.get(at);
			if (group) group.push(record);
			else groups.set(at, [record]);
		}
		return groups;
	}

	/** Items of a field that the table shows inside a path of outer ones although no record has them. */
	#withoutData(field: number, path: readonly number[], records: readonly Record[], groups: ReadonlyMap<number, unknown>, filters: readonly Chosen[], opening = false): number[] {
		const level = path.length;
		// A filter by value of this field or one inside it has chosen them.
		if (filters.some(({ depth }) => depth > level)) {
			const inside = new Set(filters.flatMap(({ empties }) => [...this.#emptyInside(empties, path)]));
			return [...inside].filter((at) => !groups.has(at));
		}
		const { flags, items } = this.#view.fields[field]!;
		// An item without data shows everything inside it.
		if (!(flags & FIELD_BITS.showAll) && (!level || records.length)) return [];
		// So it does for items that a filter by label takes, but not where a collapsed item opens.
		const whole = level > 0 && !records.length && !opening;
		return items!.flatMap((item, at) => (groups.has(at) || item.hidden || !(whole || (this.#allowed.get(field)?.has(at) ?? true)) ? [] : [at]));
	}

	/** Filters by value that were applied, for the rows and for the columns. */
	readonly #chosen: [Chosen[], Chosen[]] = [[], []];
	/** Items that filters by label and the best items leave. */
	readonly #allowed = new Map<number, Set<number>>();

	/** Records for the lines of one value on an axis, where a filter bears on it alone. */
	readonly #valueRecords: [Map<number, Record[]>, Map<number, Record[]>] = [new Map(), new Map()];
	/** Axes on which a filter by value of an inner field left nothing: Excel shows no grand total there. */
	readonly #emptied = new Set<readonly number[]>();
	/** Records that give the items of the rows and of the columns, where filters by value tell them apart. */
	#lineRecords: Record[][] | undefined;


	/** The settings of Excel 2007 and later that the layout followed. */
	get settings(): NewerView | undefined {
		return this.#newer;
	}

	get records(): number {
		return this.#records.length;
	}

	#index(field: number): void {
		this.#positions.set(field, new Map(this.#view.fields[field]!.items!.map((item, i) => [item.cache, i])));
		if (this.#cache.cube) this.#positions.get(field)!.set(-1, -1);
	}

	#position(record: Record, field: number): number {
		const made = this.#made.get(record);
		if (made) return made.places.get(field)!;
		return this.#positions.get(field)!.get(axisIndex(this.#cache, record, field)) ?? refuse('pivot-table-not-supported');
	}

	#summary(records: readonly Record[], value: number, fn = this.#view.values[value]!.fn): Result {
		const { field } = this.#view.values[value]!;
		if (this.#cache.fields[field]!.calculated) return this.#calculate(records, field, 0);
		return this.#summarize(records, field, fn);
	}

	/** Results of calculated items, for each combination of the other items, that stand among the records. */
	readonly #made = new Map<Record, { places: Map<number, number>; results: Map<string, Result> }>();

	#summarize(records: readonly Record[], field: number, fn: number): Result {
		const real = this.#made.size ? records.filter((record) => !this.#made.has(record)) : records;
		const total = summarize(real.map((record) => recordValue(this.#cache, record, field)), fn);
		if (real.length === records.length) return total;
		const parts = [total, ...records.flatMap((record) => this.#made.get(record)?.results.get(`${field};${fn}`) ?? [])];
		// Counts add up like sums.
		return summarize(parts, fn === 1 || fn === 6 ? 0 : fn);
	}

	/** The placed fields with calculated items. */
	#formulaFields(): number[] {
		const { rows, columns, pages, values, fields } = this.#view;
		const has = ({ formulas }: PivotCacheData['fields'][number]): boolean => formulas !== undefined;
		if (!this.#cache.fields.some(has)) return [];
		// Excel allows neither these functions nor a field twice.
		if (values.some(({ fn }) => ![0, 1, 3, 4, 5, 6].includes(fn))) refuse('invalid-pivot-function');
		if (new Set(values.map(({ field }) => field)).size !== values.length) refuse('pivot-field-used-twice');
		const placed = [...rows, ...columns].filter((field) => field !== VALUES);
		const found = placed.filter((field) => has(this.#cache.fields[field]!));
		if (pages.some(({ field }) => has(this.#cache.fields[field]!))) refuse('pivot-calculated-item-on-page');
		if (!found.length) return [];
		if (placed.some((field) => this.#cache.fields[field]!.group)) refuse('pivot-field-is-grouped');
		// "Calculated items do not work with custom subtotals", says Excel.
		if (placed.some((field) => fields[field]!.subtotals > 1)) refuse('pivot-calculated-item-with-subtotal');
		return found;
	}

	/**
	 * Excel calculates an item for every combination of the items beside it, also for those without
	 * data. Where calculated items of several fields meet, the formula that was added last applies.
	 */
	#calculateItems(records: readonly Record[], own: readonly number[]): Record[] {
		const { rows, columns, values, fields } = this.#view;
		const others = [...rows, ...columns].filter((other) => other !== VALUES && !own.includes(other));
		const sizes = own.map((field) => {
			const { items, formulas } = this.#cache.fields[field]!;
			return { all: items!.length, source: items!.length - formulas!.length };
		});
		const product = (list: readonly number[]): number => list.reduce((total, size) => total * size, 1);
		const total = product(sizes.map(({ all }) => all));
		if (total > MAX_CELLS) refuse('pivot-table-too-large');
		const made = total - product(sizes.map(({ source }) => source));
		if (made * product(others.map((other) => fields[other]!.items!.length)) > MAX_LINES) refuse('pivot-table-too-large');
		/** Every summary that the values need, of fields of the source. */
		const needs = new Map<string, { source: number; fn: number }>();
		const need = (source: number, fn: number, depth: number): void => {
			const { calculated } = this.#cache.fields[source]!;
			if (depth > 20) refuse('pivot-formula-circular');
			if (calculated) for (const other of calculated.fields) need(other, 0, depth + 1);
			else needs.set(`${source};${fn}`, { source, fn });
		};
		for (const { field: source, fn } of values) need(source, fn, 0);
		const groups = new Map<string, Map<string, Record[]>>();
		for (const record of records) {
			const key = others.map((other) => this.#position(record, other)).join();
			let group = groups.get(key);
			if (!group) groups.set(key, (group = new Map()));
			const items = own.map((field) => record[field] as number).join();
			const list = group.get(items);
			if (list) list.push(record);
			else group.set(items, [record]);
		}
		const compiled = own.map(
			(field) =>
				new Map(
					this.#cache.fields[field]!.formulas!.map(({ item, formula, order }) => [
						item,
						{ formula: new PivotFormula(formula, this.date1904), order },
					]),
				),
		);
		/** The formula that applies to a combination of items, and the field it belongs to. */
		const rule = (items: readonly number[]): { formula: PivotFormula; at: number } | undefined => {
			let found: { formula: PivotFormula; order: number; at: number } | undefined;
			items.forEach((item, at) => {
				const entry = compiled[at]!.get(item);
				if (entry && (!found || entry.order > found.order)) found = { ...entry, at };
			});
			return found;
		};
		let places: number[][] = [[]];
		for (const other of others)
			places = places.flatMap((path) =>
				fields[other]!.items!.flatMap((item, at) => (item.hidden ? [] : [[...path, at]])),
			);
		let combinations: number[][] = [[]];
		for (const { all } of sizes)
			combinations = combinations.flatMap((path) => Array.from({ length: all }, (_, item) => [...path, item]));
		combinations = combinations.filter((items) => rule(items));
		return places.flatMap((path) => {
			const group = groups.get(path.join());
			const known = new Map<string, Result>();
			const value = (items: readonly number[], key: string, depth: number): Result => {
				const id = `${items.join()};${key}`;
				const old = known.get(id);
				if (old !== undefined) return old;
				if (depth > 50) refuse('pivot-formula-circular');
				const calculated = rule(items);
				const { source, fn } = needs.get(key)!;
				let result: Result;
				if (!calculated)
					result = summarize((group?.get(items.join()) ?? []).map((record) => recordValue(this.#cache, record, source)), fn);
				else {
					const { formula, at } = calculated;
					result = evaluate(
						formula,
						formula.source.fields.map((other) => value(items.map((item, i) => (i === at ? other : item)), key, depth + 1)),
					);
				}
				known.set(id, result);
				return result;
			};
			return combinations.map((items): Record => {
				const record: Record = [];
				this.#made.set(record, {
					places: new Map([
						...others.map((other, i) => [other, path[i]!] as const),
						...own.map((field, i) => [field, this.#positions.get(field)!.get(items[i]!)!] as const),
					]),
					results: new Map([...needs.keys()].map((key) => [key, value(items, key, 0)])),
				});
				return record;
			});
		});
	}

	readonly #formulas = new Map<number, PivotFormula>();
	/** Result of a calculated field: its formula over the sums of the fields it names. */
	#calculate(records: readonly Record[], index: number, depth: number): Result {
		if (depth > 20) refuse('pivot-formula-circular');
		// Excel calculates a field for combinations without data too, with nothing but zeros.
		let formula = this.#formulas.get(index);
		if (!formula) {
			formula = new PivotFormula(this.#cache.fields[index]!.calculated!, this.date1904);
			this.#formulas.set(index, formula);
		}
		const sums = formula.source.fields.map((field): Result => {
			const source = this.#cache.fields[field];
			if (!source || (source.group && field >= this.#cache.own)) return refuse('pivot-formula-not-supported');
			return source.calculated ? this.#calculate(records, field, depth + 1) : this.#summarize(records, field, 0);
		});
		return evaluate(formula, sums);
	}

	/** Total of every item of a field, for sorting and filtering by a value. */
	#ranking(field: number, value: number, all: readonly Record[] = this.#records): Map<number, number> {
		const groups = new Map<number, Record[]>();
		for (const record of all) {
			const at = this.#position(record, field);
			const list = groups.get(at);
			if (list) list.push(record);
			else groups.set(at, [record]);
		}
		return new Map(
			[...groups].map(([at, records]) => {
				const total = this.#summary(records, value);
				return [at, typeof total === 'number' ? round15(total) : -Infinity];
			}),
		);
	}

	#sort(index: number): void {
		const field = this.#view.fields[index]!;
		if (!(field.flags & FIELD_BITS.autoSort) || this.#newer?.sorts.some((sort) => sort.field === index)) return;
		const up = field.flags & FIELD_BITS.ascending ? 1 : -1;
		const source = this.#cache.fields[index]!;
		const values = axisItems(source);
		const text = (item: { cache: number; name?: string }): PivotItem => item.name ?? values![item.cache]!;
		const byText = (a: { cache: number; name?: string }, b: { cache: number; name?: string }): number =>
			// Periods and intervals keep their own order.
			source.group?.range && !a.name && !b.name ? a.cache - b.cache : compareItems(text(a), text(b));
		// Excel leaves the items in their own order when it sorts by a value.
		if (field.sortBy >= 0) return;
		const items = field.items!.map((item, at) => ({ item, at })).sort((a, b) => byText(a.item, b.item) * up);
		const moved = new Map(items.map(({ at }, next) => [at, next]));
		for (const page of this.#view.pages)
			if (page.field === index && page.item !== ALL_ITEMS) page.item = moved.get(page.item)!;
		for (const value of this.#view.values)
			if (value.show >= 1 && value.show <= 3 && value.baseField === index && moved.has(value.baseItem)) value.baseItem = moved.get(value.baseItem)!;
		field.items = items.map(({ item }) => item);
		this.#index(index);
	}

	readonly #known = new Map<string, Set<string>>();
	/** Whether the cache has a record for the items of a path, hidden ones included. */
	#exists(axis: readonly number[], path: readonly number[]): boolean {
		const placed = path.flatMap((at, i) => (axis[i] === VALUES ? [] : [[axis[i]!, at] as const]));
		const key = placed.map(([field]) => field).join();
		let known = this.#known.get(key);
		if (!known) {
			known = new Set(this.#cache.records.map((record) => placed.map(([field]) => this.#position(record, field)).join()));
			this.#known.set(key, known);
		}
		return known.has(placed.map(([, at]) => at).join());
	}

	/** Items of a field in the order that the lines of one group have them. */
	#ordered(field: number, items: number[], groups: ReadonlyMap<number, readonly Record[]>, stale: (at: number) => readonly Record[] | undefined): number[] {
		const { flags, sortBy: whole } = this.#view.fields[field]!;
		const rule = this.#newer?.sorts.find((sort) => sort.field === field);
		const sortBy = rule ? sortValue(rule) : whole;
		const { cube } = this.#cache;
		if (cube) {
			// The members of a cube come as the query on it had them, inside each outer one, or by their captions.
			if (cube.ordered.has(field)) items.sort((a, b) => a - b);
			else if (!rule && whole < 0 && (flags & FIELD_BITS.autoSort || this.#view.fields[field]!.items!.some(({ cache }, at) => cache !== at))) return items.sort((a, b) => a - b);
			else {
				const first = new Map(items.map((at) => [at, cube.order([...this.#outer(field, groups.get(at)?.[0]), [field, at]])]));
				items.sort((a, b) => first.get(a)! - first.get(b)!);
			}
		}
		if ((!rule && !(flags & FIELD_BITS.autoSort)) || sortBy < 0) return items;
		const up = rule ? rule.up : (flags & FIELD_BITS.ascending) !== 0;
		// Errors go last in both directions, and nothing counts as zero.
		const last = up ? Infinity : -Infinity;
		const among = this.#lineRecords && new Set(this.#records);
		// Sorted by one row or column, only the records there count.
		const filters = rule?.rule.filters.filter((filter) => filter.field >= 0 && filter.items.length);
		const places = filters?.map((filter) => ({ field: filter.field, items: new Set(filter.items.map((item) => this.#view.fields[filter.field]!.items!.indexOf(item))) }));
		if (cube) {
			const { rows, columns } = this.#view;
			const axis = rows.includes(field) ? rows : columns;
			// They stay so without the results to sort by.
			const used = [...axis.slice(0, axis.indexOf(field) + 1).filter((other) => other !== VALUES), ...(places ?? []).map((place) => place.field)];
			if (!cube.knows(used, sortBy)) return items;
		}
		const counts = (record: Record): boolean => (!among || among.has(record)) && (!places || places.every((place) => place.items.has(this.#position(record, place.field))));
		const totals = new Map(
			items.map((at) => {
				const left = groups.get(at)?.length ? undefined : stale(at);
				const group = left ?? groups.get(at) ?? [];
				// Filters by value on the other axis bear on the totals as well.
				const total = this.#cache.cube ? this.#ofCube(field, group[0], at, places, sortBy) : this.#summary(!left && (among || places) ? group.filter(counts) : group, sortBy, rule && sortFunction(rule));
				return [at, typeof total === 'number' ? round15(total) : total || this.#fails(sortBy) ? last : 0];
			}),
		);
		quickSort(items, (at) => totals.get(at)!, up);
		return items;
	}

	/** The items outside of a field in a record. */
	#outer(field: number, record: Record | undefined): [number, number][] {
		const { rows, columns } = this.#view;
		const axis = rows.includes(field) ? rows : columns;
		return axis.slice(0, axis.indexOf(field)).flatMap((other): [number, number][] => {
			const item = other === VALUES || !record ? -1 : this.#position(record, other);
			return item < 0 ? [] : [[other, item]];
		});
	}

	/** Result of a cube for an item beside its outer ones, in the row or column that sorts it or over all. */
	#ofCube(field: number, record: Record | undefined, at: number, places: readonly { field: number; items: ReadonlySet<number> }[] | undefined, value: number): Result {
		if (!record) return null;
		return this.#total([...this.#outer(field, record), [field, at], ...(places ?? []).map((place): [number, number] => [place.field, [...place.items][0]!])], value, 0);
	}

	#best(field: number): { field: number; items: Set<number> } | undefined {
		const { flags, showBy } = this.#view.fields[field]!;
		if (!(flags & FIELD_BITS.autoShow) || showBy < 0) return undefined;
		const totals = [...this.#ranking(field, showBy)];
		const up = flags & FIELD_BITS.top ? 1 : -1;
		const limit = totals.map(([, total]) => total * up).sort((a, b) => b - a)[Math.max(1, flags >>> 24) - 1];
		// Items that tie with the last one are shown as well.
		const items = totals.filter(([, total]) => limit === undefined || total * up >= limit).map(([at]) => at);
		return { field, items: new Set(items) };
	}

	#lines(axis: readonly number[], grand: boolean): PivotLine[] {
		const { fields, values } = this.#view;
		const list = axis.indexOf(VALUES);
		const real = axis.filter((field) => field !== VALUES);
		const onRows = axis === this.#view.rows;
		const source = this.#lineRecords?.[onRows ? 0 : 1] ?? this.#records;
		const lines: PivotLine[] = [];
		const filters = this.#chosen[onRows ? 0 : 1];
		const add = (line: PivotLine): void => {
			const last = lines.at(-1);
			// No line between groups that end and start with the same inner item.
			const level = last?.type === BLANK_LINE ? last.path.length - 1 : 0;
			if (level && !line.type && line.path.length > level && line.path[level] === last!.path[level]) lines.pop();
			if (lines.push(line) > MAX_LINES) refuse('pivot-table-too-large');
		};
		/** One line, or one for every value when the list of values lies inside. */
		const total = (type: number, path: number[], value: number, each: boolean, block = false): void => {
			const line = { type, path, ...(block ? { block } : {}) };
			if (each) values.forEach((_, i) => add({ ...line, value: i }));
			else add({ ...line, value });
		};
		/** Totals of the innermost items over everything outside of them. */
		const blocks = (): void => {
			// With the values inside, or a collapsed item outside, Excel leaves them out.
			if (this.#cache.cube || real.length < 2 || list > axis.indexOf(real.at(-1)!)) return;
			if (!source.length || this.#newer?.filters.some((filter) => byValue(filter) && real.includes(filter.field)) || real.slice(0, -1).some((field) => fields[field]!.items!.some((item) => item.collapsed && !item.hidden))) return;
			const level = axis.indexOf(real.at(-1)!);
			const { items, subtotals } = fields[axis[level]!]!;
			if (subtotals < 2) return;
			const outer = axis.slice(0, level).map(() => -1);
			items!.forEach(({ hidden }, at) => {
				if (hidden || !(this.#shown.get(axis[level]!)?.has(at) ?? true)) return;
				for (let bit = 0; bit < 12; bit++) {
					if (!(subtotals & (1 << bit))) continue;
					total(bit + 1, [...outer, at], 0, list >= 0, true);
				}
			});
		};
		// Items without data keep their value when an outer field shows them too, or an item is collapsed.
		const kept = real.some((field, i) => fields[field]!.items!.some((item) => item.collapsed) || (i < real.length - 1 && fields[field]!.flags & FIELD_BITS.showAll));
		// Whether the items of a collapsed one are being listed: of those inside it only the next field opens.
		let inside = false;
		const walk = (level: number, records: readonly Record[], path: number[], index: number, opening = false): void => {
			const field = axis[level]!;
			const last = level === axis.length - 1;
			if (field === VALUES) {
				values.forEach((_, i) => {
					const own = this.#valueRecords[onRows ? 0 : 1].get(i);
					// A value without any items has no line but its total.
					if (!last && !path.length && !(own ?? records).length) return;
					// In outline form each value has a line of its own above its items.
					if (last || (onRows && this.#newer?.outlineData)) add({ type: 0, path: [...path, i], value: i });
					if (last) return;
					const among = own && new Set(records);
					walk(level + 1, own ? own.filter((record) => among!.has(record)) : records, [...path, i], i);
				});
				return;
			}
			const { items, flags, subtotals } = fields[field]!;
			// The members of a cube that are not open have nothing at the levels below them.
			if (this.#cache.cube && records.every((record) => this.#position(record, field) < 0)) {
				walk(level + 1, records, [...path, -1], index);
				return;
			}
			const groups = this.#split(field, records);
			const deeper = axis.slice(level + 1).filter((item) => item !== VALUES);
			const inner = deeper.length > 0;
			const within = list >= 0 && list < level;
			const applied = filters.filter((filter) => filter.value === undefined || (within && filter.value === index));
			const placed = path.filter((_, i) => axis[i] !== VALUES);
			const empty = new Set(this.#withoutData(field, placed, records, groups, applied, opening));
			const present = items!.flatMap((_, at) => (groups.has(at) || empty.has(at) ? [at] : []));
			const stale = (at: number): Record[] | undefined => this.#staleRecords(axis, [...placed, at]);
			this.#ordered(field, present, groups, stale).forEach((at) => {
				const item = items![at]!;
				const group = groups.get(at);
				// Items without data in the source belong to no value.
				const value = group || !index || !this.#newer || kept || lines.at(-1)?.path[list] !== path[list] || this.#exists(axis, [...path, at]) ? index : 0;
				const next = [...path, at];
				const closed = this.#cache.cube !== undefined && inner && deeper.every((other) => group!.every((record) => this.#position(record, other) < 0));
				if (last) add({ type: 0, path: next, value });
				else if ((item.collapsed || closed) && inner) {
					// A filter by value of a field inside brings out the totals of other functions, under the name of the item.
					const chosen = applied.some(({ depth }) => depth > placed.length + 1);
					const owns = chosen && group?.length ? Array.from({ length: 11 }, (_, i) => i + 2).filter((type) => subtotals & (1 << (type - 1))) : [];
					if (list <= level) {
						add({ type: 0, path: next, value, ...(closed ? { closed } : {}) });
						for (const own of owns) add({ type: 0, path: next, value, own });
					}
					else {
						if (onRows && flags & FIELD_BITS.outline) add({ type: 0, path: next, value, ...(closed ? { closed } : {}) });
						// Every field inside that shows items without data does so here too, but without results.
						// Not so with a filter by value inside, or for an item without data beside one.
						for (let open = level + 1; !chosen && (group?.length || !applied.length) && open < (inside ? level + 2 : list); open++) {
							if (!(fields[axis[open]!]!.flags & FIELD_BITS.showAll)) continue;
							const from = lines.length;
							const outer = inside;
							inside = true;
							walk(open, [], [...next, ...axis.slice(level + 1, open).map(() => -1)], value, true);
							inside = outer;
							for (const line of lines.slice(from)) line.empty = true;
						}
						const gap = axis.slice(level + 1, list).map(() => -1);
						values.forEach((_, i) => add({ type: 0, path: [...next, ...gap, i], value: i }));
						for (const own of owns) values.forEach((_, i) => add({ type: 0, path: [...next, ...gap, i], value: i, own }));
					}
				}
				else {
					const outline = onRows && (flags & FIELD_BITS.outline) !== 0;
					if (outline) add({ type: 0, path: next, value });
					walk(level + 1, group ?? [], next, value);
					// With nothing left, the items above the list of values have totals too.
					if ((inner || !source.length) && !(outline && totalsAtTop(this.#view, level)))
						for (let bit = 0; bit < 12; bit++)
							if (subtotals & (1 << bit)) total(bit + 1, next, value, list > level);
				}
				// No blank line after that of its last item, unless the item has no totals and a filter by value lies inside.
				const twice = !subtotals && applied.some(({ depth }) => depth > placed.length + 1);
				if (!last && onRows && flags & FIELD_BITS.blankRow && (twice || lines.at(-1)?.type !== BLANK_LINE)) add({ type: BLANK_LINE, path: next, value });
			});
		};
		// Where a filter leaves nothing of a cube, only a list of values alone has lines.
		if (this.#cache.cube && !source.length) return real.length || !axis.length ? [] : values.map((_, value) => ({ type: 0, path: [value], value }));
		if (!axis.length) return [{ type: 0, path: [], value: 0 }];
		walk(0, source, [], 0);
		if (!source.length && real.length) for (const line of lines) line.bare = true;
		blocks();
		// Excel has no grand totals beside a named set of a cube, or a hierarchy without a member for all.
		if (grand && real.length && !this.#emptied.has(axis) && !real.some((field) => this.#cache.cube?.alone.has(field))) total(13, [], 0, list >= 0);
		return lines;
	}

	/** Lay the table out: sets its lines and area, and returns its cells. */
	run(): PivotCell[] {
		const view = this.#view;
		const { rows, columns, values } = view;
		const several = values.length > 1;
		if (several !== (rows.includes(VALUES) || columns.includes(VALUES))) refuse('pivot-table-not-supported');
		view.rowLines = this.#lines(rows, (view.flags & 1) !== 0);
		view.columnLines = this.#lines(columns, (view.flags & 2) !== 0);
		this.#laid = true;
		this.#totals.clear();
		this.#findLeft(rows, view.rowLines);
		this.#findLeft(columns, view.columnLines);
		const [high, wide] = [view.rowLines.length, view.columnLines.length];
		if (high * wide > MAX_CELLS) refuse('pivot-table-too-large');
		const newer = this.#newer && newerHead(view, this.#newer);
		const labels = newer?.labels ?? Math.max(1, rows.length);
		// Several values listed in the rows need no line above the captions.
		const heads = newer ? newer.heads - 1 : columns.length || (several || !rows.length ? 0 : 1);
		view.firstHead = view.row + (newer?.firstHead ?? 1 + (columns.length || several || !rows.length ? 0 : 1));
		view.firstData = view.row + 1 + heads;
		view.firstDataCol = view.col + labels;
		view.lastRow = view.firstData + (high || rows[0] !== VALUES ? high : 1) - 1;
		// The captions of the columns may need more room than their items.
		const captions = this.#newer && columns.some((field) => field !== VALUES) && (!this.#newer.compact || columns.indexOf(VALUES) > 0) ? columns.length : 1;
		view.lastCol = view.firstDataCol + Math.max(captions, wide) - 1;
		if (view.lastRow > 65535 || view.lastCol > 255) refuse('pivot-table-too-large');
		if (this.#newer) return [...this.#pageCells(), ...this.#newerCells(this.#newer)];
		const cells = [...this.#headCells(labels, heads), ...this.#bodyCells(labels)];
		if (mergesLabels(view)) this.#mergeLabels(cells);
		return [...this.#pageCells(), ...cells];
	}

	/** Centers the captions and labels of a classic table, and merges the cells that a label stands for. */
	#mergeLabels(cells: PivotCell[]): void {
		const { rows, columns, firstData, firstDataCol } = this.#view;
		const outline = rows.some((field) => this.#isOutline(field));
		const top = firstData - columns.length;
		const items: PivotCell[] = [];
		for (const cell of cells) {
			if (cell.row >= firstData && cell.col >= firstDataCol) continue;
			cell.align = 'center';
			const item = cell.row >= firstData ? rows.length > 0 && !outline : cell.col >= firstDataCol && columns.length > 0 && cell.row >= top;
			cell.middle = false;
			if (item) items.push(cell);
		}
		mergeRuns(this.#view, cells, outline ? [] : rows.map((_, level) => level));
		for (const [cell, middle] of middles(items)) cell.middle = middle;
	}

	/** Whether a value is an error where there is nothing to calculate it from. */
	#fails(value: number): boolean {
		return this.#empty.zero && this.#empty.errors && !this.#view.values[value]!.show && FAILING.includes(this.#view.values[value]!.fn);
	}

	/** A result as the table shows it, with its own texts for errors and nothing. */
	#shownCell(row: PivotLine, column: PivotLine, value: number): XlsCellValue {
		const { zero, errors, text } = this.#empty;
		const { show } = this.#view.values[value]!;
		const [left, across] = [this.#left.get(row), this.#left.get(column)];
		// Where filters by value leave nothing, nothing stands for the results.
		if (!left && !across && !this.#records.length && !(this.#before && this.#keepsEmpty()) && (row.bare || column.bare || this.#first?.length)) return null;
		const empty = row.empty || column.empty;
		let result = empty ? null : left?.before || across?.before ? this.#earlier(left?.line ?? row, across?.line ?? column, value) : this.#cell(left?.line ?? row, across?.line ?? column, value);
		if (result === null && zero) {
			// With the values side by side, items without any data take the function of the first one.
			const known = !this.#view.columns.includes(VALUES) || [this.#filter(this.#view.rows, row), this.#filter(this.#view.columns, column)].every((filter) => !filter.length || this.#group(filter).length > 0);
			result = errors && !show && FAILING.includes(this.#function(row, column, known ? value : 0) ?? 0) ? { error: '#DIV/0!' } : 0;
		}
		return text !== undefined && typeof result === 'object' && result && 'error' in result ? text || null : result;
	}

	#newerCells(newer: NewerView): PivotCell[] {
		const edge = { left: 'none', top: 'none', right: false, bottom: false, button: false } as const;
		return newerCells(this.#view, newer, {
			caption: (field) => this.#caption(field),
			label: (field, item) => this.#label(field, item),
			...(this.#cache.cube ? { cube: (row, column) => this.#cache.cube!.exists([...this.#filter(this.#view.rows, row), ...this.#filter(this.#view.columns, column)]) } : {}),
			total: (axis, line) => this.#totalLabel(axis, line),
			cell: (row, column, value) => this.#shownCell(row, column, value),
		}).map((cell) => ({ ...edge, ...cell }));
	}

	/** What Excel stores in a pivot chart: the lines of both axes without totals, but with a point
	 * for the total row of the table. A series is named after its field and its item. */
	chartData(): { categories: string[]; series: { name: string; values: XlsCellValue[] }[] } {
		const { rows, columns, rowLines, columnLines, fields, values } = this.#view;
		const shown = (axis: readonly number[], lines: readonly PivotLine[]): PivotLine[] =>
			lines.filter(
				({ type, path }) =>
					!type && (path.length === axis.length || fields[axis[path.length - 1]!]?.items?.[path.at(-1)!]?.collapsed === true),
			);
		const label = (axis: readonly number[], line: PivotLine, joint: string): string =>
			line.type ? this.#totalLabel(axis, line) : line.path.flatMap((at, i) => (at < 0 ? [] : [this.#label(axis[i]!, at).text])).join(joint);
		const totals = rowLines.filter(({ type }) => type === 13);
		const [across, down] = [[...shown(rows, rowLines), ...totals], shown(columns, columnLines)];
		// Only for one field is it known how Excel builds the name.
		const field = columns.length === 1 && columns[0] !== VALUES ? `${this.#caption(columns[0]!)} ` : '';
		const list = rows.includes(VALUES);
		return {
			categories: across.map((line) => label(rows, line, ' ') || values[0]!.name),
			series: down.map((column) => ({
				name: field + label(columns, column, ' - ') || 'Total',
				values: across.map((row) => this.#cell(row, column, list ? row.value : columns.includes(VALUES) ? column.value : 0)),
			})),
		};
	}

	#caption(field: number): string {
		if (field === VALUES) return this.#view.valuesCaption;
		return this.#view.fields[field]!.caption ?? this.#cache.fields[field]!.name;
	}

	/** Label of an item: its own value, so that numbers and dates stay numbers. */
	#label(field: number, at: number): { value: XlsCellValue; date?: boolean; text: string } {
		if (field === VALUES) return { value: this.#view.values[at]!.name, text: this.#view.values[at]!.name };
		const item = this.#view.fields[field]!.items![at]!;
		const value = item.name ?? axisItems(this.#cache.fields[field]!)![item.cache]!;
		if (value === null) return { value: '(blank)', text: '(blank)' };
		if (typeof value === 'object') {
			if (!('date' in value)) return { value, text: value.error };
			const [year, month, day] = dateParts(value.date);
			return {
				value: value.date,
				date: true,
				text: `${month}/${day}/${year}`,
			};
		}
		if (typeof value === 'number') return { value, text: generalText(value) };
		return { value, text: typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value };
	}

	#totalLabel(axis: readonly number[], { type, path, value, block }: PivotLine): string {
		const list = axis.indexOf(VALUES);
		const each = this.#view.values.length > 1 && (list >= path.length || (block === true && list >= 0));
		const name = this.#view.values[value]!.name;
		if (type === 13) return each ? `Total ${name}` : grandCaption(this.#view);
		const { text } = this.#label(axis[path.length - 1]!, path.at(-1)!);
		if (type === 1) return each ? `${text} ${name}` : `${text} Total`;
		const fn = SUBTOTAL_NAMES[type - 1]!;
		return each ? `${text} ${fn} of ${this.#caption(this.#view.values[value]!.field)}` : `${text} ${fn}`;
	}

	#pageCells(): PivotCell[] {
		const { pages, row, col } = this.#view;
		const { high, places } = pageLayout(this.#view);
		// Tables of Excel 2000 do not tell a choice of several items from all of them.
		const several = this.#view.rest.some(({ op }) => op === ADDL);
		return pages.flatMap(({ field, item }, i) => {
			const [down, across] = places[i]!;
			const line = { left: 'line', top: 'line', right: true, bottom: true } as const;
			const at = this.#newer ? { left: 'none', top: 'none', right: false, bottom: false } as const : line;
			const place = { ...at, row: row - 1 - high + down };
			const shown = this.#view.fields[field]!.items ?? [];
			const cube = this.#cache.cube?.pages[i];
			const label = cube
				? { value: cube.caption }
				: item === ALL_ITEMS
					? { value: several && shown.some((entry) => entry.hidden) ? '(Multiple Items)' : '(All)' }
					: this.#label(field, item);
			const start = col + across * 3;
			const { numFmt } = this.#view.fields[field]!;
			const look: PivotLook = 'date' in label ? { align: 'left', numFmt: numFmt || 14 } : {};
			const plain = this.#newer ? { look } : 'date' in label ? { date: true, align: 'left' as const, ...this.#format(field) } : {};
			return [
				{ ...place, col: start, value: cube?.name ?? this.#caption(field), button: true, ...(this.#newer ? { look: { button: true } } : {}) },
				{
					...{ ...place, col: start + 1, value: label.value, button: false },
					...plain,
				},
			];
		});
	}

	/** Number format of the labels of a field. */
	#format(field: number | undefined): { numFmt?: number } {
		const numFmt = field === undefined || field === VALUES ? 0 : this.#view.fields[field]!.numFmt;
		return numFmt ? { numFmt } : {};
	}

	#headCells(labels: number, heads: number): PivotCell[] {
		const { row, col, rows, columns, values, columnLines, firstDataCol } = this.#view;
		const out: PivotCell[] = [];
		const cell = (r: number, c: number, value: XlsCellValue, more: Partial<PivotCell> = {}): void => {
			const last = c === firstDataCol + columnLines.length - 1;
			const at = { row: row + r, col: c, value, left: 'line', top: 'line', right: last, bottom: false, button: false };
			out.push({ ...(at as PivotCell), ...more });
		};
		// The first row holds the captions of the column fields, the last one those of the row fields.
		const single = values.length > 1 ? null : values[0]!.name;
		for (let r = 0; r <= heads; r++) {
			for (let i = 0; i < labels; i++) {
				const value = r === 0 && i === 0 && (heads || !rows.length) ? single : r === heads && rows.length ? this.#caption(rows[i]!) : null;
				const button = value !== null;
				if (button || (r === 0 && i === 0)) cell(r, col + i, value, { button });
				else if (r === 0) cell(r, col + i, null, { left: 'auto' });
				else cell(r, col + i, null, i ? { left: 'auto', top: 'auto' } : { top: 'white' });
			}
			if (r === 0 && heads)
				columnLines.forEach((_, i) => {
					const field = columns[i];
					if (field !== undefined) cell(0, firstDataCol + i, this.#caption(field), { button: true, ...(i ? { left: 'auto' } : {}) });
					else cell(0, firstDataCol + i, null, i ? { left: 'auto' } : {});
				});
			else if (!columns.length)
				cell(r, firstDataCol, 'Total');
			else this.#columnHeads(r - 1, cell);
		}
		return out;
	}

	#columnHeads(level: number, cell: (r: number, c: number, value: XlsCellValue, more?: Partial<PivotCell>) => void): void {
		const { columns, columnLines, firstDataCol } = this.#view;
		let last: number[] = [];
		let closed = true;
		columnLines.forEach((line, i) => {
			const { type, path } = line;
			const block = line.block === true && columnLines[i - 1]?.block === true;
			let same = 0;
			while (same < path.length - 1 && last[same] === path[same]) same++;
			const ends = Math.max(1, path.length) - 1;
			const inner = level === columns.length - 1;
			// Items of the innermost field stand side by side without a line between them.
			const left = !block && (i === 0 || type || closed || same < columns.length - 1) ? 'line' : 'none';
			if (type && level === (type === 13 ? 0 : ends))
				cell(level + 1, firstDataCol + i, this.#totalLabel(columns, line), { left, ...this.#format(columns[level]) });
			else if (!type && level < path.length && level >= same && path[level]! >= 0) {
				const { value, date } = this.#label(columns[level]!, path[level]!);
				cell(level + 1, firstDataCol + i, value, { left: inner ? left : 'line', ...(date ? { date } : {}), ...this.#format(columns[level]) });
			} else if (level < (type ? ends : same)) cell(level + 1, firstDataCol + i, null, {
				...(line.block && !block ? {} : { left: 'auto' }),
				// Totals over all outer items have a line above them only in the first row.
				...(line.block && level ? { top: block ? 'auto' : 'white' } : {}),
			});
			else cell(level + 1, firstDataCol + i, null, { top: 'white' });
			last = type ? path.slice(0, -1) : path;
			closed = type > 0;
		});
	}

	#bodyCells(labels: number): PivotCell[] {
		const { rows, columns, col, firstData, firstDataCol, rowLines, columnLines, values } = this.#view;
		const out: PivotCell[] = [];
		const lefts = this.#columnEdges();
		let last: number[] = [];
		let closed = true;
		// An outline has lines around its totals only.
		const outline = rows.some((field) => this.#isOutline(field));
		rowLines.forEach((line, i) => {
			const { type, path } = line;
			const row = firstData + i;
			const bottom = i === rowLines.length - 1;
			let same = 0;
			while (same < path.length - 1 && last[same] === path[same]) same++;
			const start = type ? Math.max(0, path.length - 1) : same;
			const block = line.block === true;
			const shut = isClosed(this.#view, rows, line);
			const before = rowLines[i - 1];
			const ruled =
				!(block && before?.block) &&
				(i === 0 || (type > 0 && !(outline && (block || type === BLANK_LINE))) || shut || (outline && this.#collapsed(rows, line)) || closed || (!outline && start < labels - 1));
			const plain = !outline ? 'none' : bottom ? 'white' : 'auto';
			const afterShut = before !== undefined && isClosed(this.#view, rows, before);
			const edges = (c: number): Pick<PivotCell, 'left' | 'top'> => {
				const follows = c > start && (type > 0 || c >= path.length);
				const gap = !type && path[c]! < 0;
				const free = c > 0 && (outline || (block && c < start) || gap);
				const left = (follows || (free && c > 0)) && bottom ? 'white' : free || follows ? 'auto' : 'line';
				// In an outline a total of inner items has no line at the items outside of it.
				const within = outline && before !== undefined && (before.type > 0 || afterShut) && c < before.path.length - 1;
				if (c < start) return { left, top: (ruled && block && !within) || (type === BLANK_LINE && afterShut && rows[c] === VALUES) ? 'line' : !free ? 'white' : bottom ? 'white' : 'auto' };
				if (outline && !c && i && rows[0] === VALUES && !type && !afterShut && !shut) return { left, top: 'white' };
				if (within && !shut && (!type || type === BLANK_LINE)) return { left, top: c ? plain : 'white' };
				return { left, top: ruled ? 'line' : c || !outline ? plain : 'white' };
			};
			for (let c = 0; c < labels; c++) {
				let value: XlsCellValue = null;
				let date: boolean | undefined;
				if (type === BLANK_LINE) value = null;
				else if (type && c === start) value = this.#totalLabel(rows, line);
				else if (!rows.length) value = 'Total';
				else if (!type && c >= start && c < path.length && path[c]! >= 0) ({ value, date } = this.#label(rows[c]!, path[c]!));
				out.push({
					row,
					col: col + c,
					value,
					...edges(c),
					right: false,
					bottom,
					button: false,
					...(date ? { date } : {}),
					...(value !== null || (type === BLANK_LINE && c === start) ? this.#format(rows[c]) : {}),
				});
			}
			columnLines.forEach((column, c) => {
				const value = rows.includes(VALUES) ? (type === BLANK_LINE ? 0 : line.value) : columns.includes(VALUES) ? column.value : 0;
				out.push({
					row,
					col: firstDataCol + c,
					value: isBare(this.#view, rows, line) ? null : this.#shownCell(line, column, value),
					left: lefts[c] ? 'line' : 'none',
					top: ruled ? 'line' : outline && (lefts[c] || c === columnLines.length - 1) ? 'white' : plain,
					right: c === columnLines.length - 1,
					bottom,
					button: false,
					numFmt: values[value]!.numFmt,
				});
			});
			last = type ? path.slice(0, -1) : path;
			// Lines for the values of a collapsed item go on below it.
			closed = type === BLANK_LINE ? false : type > 0 || (shut && rows.indexOf(VALUES) < path.length);
		});
		return out;
	}

	#collapsed(axis: readonly number[], { type, path }: PivotLine): boolean {
		const field = axis[path.length - 1];
		return !type && path.length < axis.length && field !== undefined && field !== VALUES && this.#view.fields[field]!.items![path.at(-1)!]?.collapsed === true;
	}

	#isOutline(field: number): boolean {
		return field !== VALUES && (this.#view.fields[field]!.flags & FIELD_BITS.outline) !== 0;
	}

	/** Columns of the data that start with a line. */
	#columnEdges(): boolean[] {
		const { columns, columnLines } = this.#view;
		let last: number[] = [];
		let closed = true;
		return columnLines.map(({ type, path, block }, i) => {
			let same = 0;
			while (same < path.length - 1 && last[same] === path[same]) same++;
			const line = (i === 0 || type > 0 || closed || same < columns.length - 1) && !(block && columnLines[i - 1]?.block);
			last = type ? [] : path;
			closed = type > 0;
			return line;
		});
	}

	/** Whether an outline item shows a total of another function than that of the values. */
	#above({ type, path }: PivotLine): boolean {
		const { rows, fields } = this.#view;
		const level = path.length - 1;
		const field = fields[rows[level]!];
		if (type || !field || level >= rows.length - 1 || field.subtotals < 2) return false;
		// A filter by value of a field inside brings the function of the values back.
		const depth = rows.slice(0, level + 1).filter((other) => other !== VALUES).length;
		if (this.#chosen[0].some((filter) => filter.depth > depth)) return false;
		return field.items?.[path[level]!]?.collapsed !== true && totalsAtTop(this.#view, level);
	}

	/** Function of a cell: that of its value unless a subtotal has its own. Undefined where two subtotals disagree. */
	#function(row: PivotLine, column: PivotLine, value: number): number | undefined {
		const { rows, fields, values } = this.#view;
		const own = (type: number): number => (type > 1 && type < 13 ? type : 0);
		if (row.own || column.own) return (row.own || column.own)! - 2;
		const above = this.#above(row) && fields[rows[row.path.length - 1]!]!.subtotals;
		const [a, b] = [above ? Math.log2(above) + 1 : own(row.type), own(column.type)];
		if (a && b && a !== b) return undefined;
		return a || b ? (a || b) - 2 : values[value]!.fn;
	}

	/** Items that a line stands for, by field. */
	#filter(axis: readonly number[], { path }: PivotLine): [number, number][] {
		return path.flatMap((at, i) => (axis[i] === VALUES || at < 0 ? [] : [[axis[i]!, at] as [number, number]]));
	}

	#total(filter: readonly [number, number][], value: number, fn: number): Result {
		if (this.#cache.cube) return this.#cache.cube.result(filter, value) as Result;
		const key = `${value};${fn};${[...filter].sort((a, b) => a[0] - b[0]).join(';')}`;
		const known = this.#totals.get(key);
		if (known !== undefined) return known;
		const own = this.#ownRecords(value);
		const records = own ? this.#group(filter).filter((record) => own.has(record)) : this.#group(filter);
		let total = this.#summary(records, value, fn);
		const { field } = this.#view.values[value]!;
		if (this.#laid && total && typeof total === 'object' && !this.#cache.fields[field]!.calculated) total = this.#firstError(records, field) ?? total;
		this.#totals.set(key, total);
		return total;
	}

	readonly #own = new Map<number, Set<Record>>();
	/** A filter inside the list of values bears on all results of its value, totals included. */
	#ownRecords(value: number): Set<Record> | undefined {
		const list = this.#valueRecords[0].get(value) ?? this.#valueRecords[1].get(value);
		// A value that no item passes for keeps its totals.
		if (list?.length && !this.#own.has(value)) this.#own.set(value, new Set(list));
		return this.#own.get(value);
	}

	#groups = new Map<string, Record[]>();
	#group(filter: readonly [number, number][]): Record[] {
		if (!filter.length) return this.#records;
		const sorted = [...filter].sort((a, b) => a[0] - b[0]);
		const key = sorted.map(([field]) => field).join();
		// One pass per set of fields, so that large tables stay linear.
		if (!this.#groups.has(`${key}!`)) {
			this.#groups.set(`${key}!`, []);
			for (const record of this.#records) {
				const at = `${key}:${sorted.map(([field]) => this.#position(record, field)).join()}`;
				const list = this.#groups.get(at);
				if (list) list.push(record);
				else this.#groups.set(at, [record]);
			}
		}
		return this.#groups.get(`${key}:${sorted.map(([, at]) => at).join()}`) ?? [];
	}

	/**
	 * Where a grand total meets a total of a middle field, Excel has only gathered what the values,
	 * the fields outside and, without a list of values, the last field need. The rest is counted as nothing.
	 */
	#gathered(row: PivotLine, column: PivotLine, value: number, fn: number): Result | undefined {
		if (this.#cache.cube) return undefined;
		const { rows, columns, fields, values } = this.#view;
		const [line, axis] = row.type === 13 ? [column, columns] : column.type === 13 ? [row, rows] : [];
		if (!line || !axis || line.type === 13 || line.block || (line.type < 2 && !(line === row && this.#above(line)))) return undefined;
		const listed = axis.includes(VALUES);
		const real = axis.filter((field) => field !== VALUES);
		const level = real.indexOf(axis[line.path.length - 1]!);
		if (level < 1 || level === real.length - 1) return undefined;
		const helping = real.filter((_, i) => i < level || (i === real.length - 1 && !listed));
		const functions = helping.flatMap((field) => Array.from({ length: 11 }, (_, i) => i).filter((i) => fields[field]!.subtotals & (2 << i)));
		const kept = new Set([...values.map((one) => one.fn), ...functions].flatMap((one) => GATHERED[one]!));
		if (GATHERED[fn]!.every((part) => kept.has(part))) return undefined;
		const filter = [...this.#filter(rows, row), ...this.#filter(columns, column)];
		const count = this.#total(filter, value, COUNT_NUMBERS);
		if (typeof count !== 'number') return undefined;
		const n = kept.has('count') ? count : 0;
		const missing = fn === 2 || fn === 8 || fn === 10 ? n < 1 : fn === 7 || fn === 9 ? n < 2 : false;
		return missing ? { error: '#DIV/0!' } : 0;
	}

	#cell(row: PivotLine, column: PivotLine, value: number): XlsCellValue {
		const { rows, columns, values } = this.#view;
		const { show, baseField, baseItem } = values[value]!;
		const use = this.#function(row, column, value);
		if (use === undefined) return null;
		const across = this.#filter(rows, row);
		const down = this.#filter(columns, column);
		const all = [...across, ...down];
		// In tables of Excel 2003 and earlier such an item has nothing for the totals of columns to work with.
		if (!this.#newer && !row.type && this.#above(row) && (column.type === 1 || column.type === 13))
			return FAILING.includes(use) && this.#group(all).length ? { error: '#DIV/0!' } : null;
		const plain = this.#gathered(row, column, value, use) ?? this.#total(all, value, use);
		if (!show) return plain;
		const ratio = (part: Result, whole: Result): XlsCellValue => {
			if (typeof part === 'object' && part) return part;
			if (typeof whole === 'object' && whole) return whole;
			if (show < 5) {
				if (part === null) return { error: '#NULL!' };
				if (whole === null) return null;
			}
			return whole ? (part ?? 0) / whole : { error: whole === null ? '#NULL!' : '#DIV/0!' };
		};
		if (show === 5) return ratio(plain, this.#total(across, value, use));
		if (show === 6) return ratio(plain, this.#total(down, value, use));
		if (show === 7) return ratio(plain, this.#total([], value, use));
		if (show === 8) {
			const [r, c, t] = [across, down, []].map((filter) => this.#total(filter as [number, number][], value, use));
			const error = [plain, r, c, t].find((item) => typeof item === 'object' && item);
			if (error !== undefined) return error as XlsCellValue;
			return ratio(((plain ?? 0) as number) * ((t ?? 0) as number), ((r ?? 0) as number) * ((c ?? 0) as number));
		}
		const at = all.findIndex(([field]) => field === baseField);
		if (at < 0) return null;
		const items = this.#view.fields[baseField]!.items!;
		const position = all[at]![1];
		const other = (item: number): Result =>
			this.#total(all.map((entry, i) => (i === at ? [baseField, item] : entry)), value, use);
		if (show === 4) {
			let sum = 0;
			for (let i = 0; i <= position; i++) {
				if (items[i]!.hidden || !(this.#shown.get(baseField)?.has(i) ?? true)) continue;
				const part = other(i);
				if (typeof part === 'object' && part) return part;
				sum += part ?? 0;
			}
			return sum;
		}
		// Only items that have a line with the same outer and inner items can be compared with.
		const beside = across.some(([field]) => field === baseField) ? across : down;
		const visible = this.#visible(baseField).filter((item) =>
			this.#group(beside.map((entry) => (entry[0] === baseField ? [baseField, item] : entry))).length,
		);
		const step = baseItem === PREVIOUS ? -1 : baseItem === NEXT ? 1 : 0;
		const target = step ? visible[visible.indexOf(position) + step] : baseItem;
		if (target === undefined) return show === 2 && plain !== null ? 1 : null;
		if (target === position) return show === 2 && plain !== null ? ratio(plain, plain) : null;
		if (!visible.includes(target)) return { error: '#N/A' };
		const base = other(target);
		if (show === 2) return ratio(plain, base);
		if (typeof plain === 'object' && plain) return plain;
		if (typeof base === 'object' && base) return base;
		const difference = (plain ?? 0) - (base ?? 0);
		if (show === 1) return difference;
		if (plain === null) return { error: '#NULL!' };
		if (base === null) return null;
		return base ? difference / base : { error: '#DIV/0!' };
	}

	#visible(field: number): number[] {
		const present = new Set(this.#records.map((record) => this.#position(record, field)));
		return this.#view.fields[field]!.items!.flatMap((_, i) => (present.has(i) ? [i] : []));
	}
}

/** Order of the items of a new field, or of items that a refresh adds. */
export function sortedItems(items: readonly PivotItem[]): number[] {
	return items.map((_, i) => i).sort((a, b) => compareItems(items[a]!, items[b]!));
}

/** Subtotals that a field shows, as function numbers; 0 is the automatic one. */
export const subtotalList = (field: ViewField): number[] =>
	Array.from({ length: 12 }, (_, bit) => bit).filter((bit) => field.subtotals & (1 << bit));
