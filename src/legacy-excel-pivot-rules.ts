/**
 * Rules of pivot tables of Excel 2007 and later that point at cells by their items: sorting by one
 * row or column (`SXADDLAUTOSORT`) and conditional formats that belong to a table (`SXADDLCONDFMTS`).
 *
 * @module legacy-excel-pivot-rules
 */
import { rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ADDL, axisFields, BLANK_LINE, FIELD_BITS, isCube, VALUES, type PivotLine, type PivotView, type ViewItem } from './legacy-excel-pivot-view.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

/** Classes of `SXAddl`, its fifth byte. */
export const RULE = 0x0c;
export const RULE_FILTER = 0x0d;
export const AUTO_SORT = 0x12;
export const CONDITIONS = 0x1a;
export const CONDITION = 0x1b;
const END = 0xff;
const [ON_ROWS, ON_COLUMNS, ON_DATA] = [0x01, 0x02, 0x08];
const PART = 0x0100;
const [GRAND_ROWS, GRAND_COLUMNS] = [0x0800, 0x1000];
/** `sxcondfmtScope`: chosen cells, all cells of a value, all cells of a level. */
const [CHOSEN, VALUE] = [0, 1];
/** More ranges do not fit into one conditional format. */
const MAX_RANGES = 513;

interface RuleFilter {
	data: Uint8Array;
	/** A field, the list of values, or -1. */
	field: number;
	/** Items of a field; none stands for all. */
	items: ViewItem[];
	/** Values, for the list of values. */
	values: number[];
}

export interface PivotRule {
	data: Uint8Array;
	filters: RuleFilter[];
}

/** A field sorted by the results in one row or column. */
export interface PivotSort {
	field: number;
	up: boolean;
	rule: PivotRule;
}

/** A conditional format that belongs to the table. */
export interface PivotCondition {
	data: Uint8Array;
	scope: number;
	priority: number;
	rules: PivotRule[];
}

const bad = (): never => refuse('pivot-version-not-supported');
const isPart = (record: XlsRec | undefined, part: number, kind: number): record is XlsRec =>
	record?.op === ADDL && record.data.length >= 12 && record.data[4] === part && record.data[5] === kind;

/** Reads one rule and gives the position after it. */
function readRule(view: PivotView, at: number): { rule: PivotRule; next: number } {
	const { rest } = view;
	const head = rest[at + 1];
	if (!isPart(rest[at], RULE, 0) || !isPart(head, RULE, 0x13) || head.data.length < 34) return bad();
	const bits = viewOf(head.data);
	// A part of an area counts cells from the corner of the table, which nothing here can follow.
	if (bits.getUint32(12, true) & PART || bits.getInt32(30, true) !== -1) return bad();
	const filters: RuleFilter[] = [];
	let next = at + 2;
	while (isPart(rest[next], RULE_FILTER, 0)) {
		const record = rest[next + 1];
		if (!isPart(record, RULE_FILTER, 0x14) || record.data.length < 28) return bad();
		const bytes = viewOf(record.data);
		const [field, count] = [bytes.getInt32(20, true), bytes.getUint32(24, true)];
		const filter: RuleFilter = { data: record.data, field, items: [], values: [] };
		next += 2;
		if (count) {
			const list = rest[next++];
			if (!isPart(list, RULE_FILTER, 0x15) || list.data.length < 12 + count * 2) return bad();
			for (let i = 0; i < count; i++) {
				const item = viewOf(list.data).getUint16(12 + i * 2, true);
				if (field === VALUES) {
					if (item >= view.values.length) bad();
					filter.values.push(item);
				} else filter.items.push(view.fields[field]?.items?.[item] ?? bad());
			}
		}
		if (!isPart(rest[next++], RULE_FILTER, END)) return bad();
		filters.push(filter);
	}
	if (bits.getUint32(22, true) !== filters.length || !isPart(rest[next++], RULE, END)) return bad();
	return { rule: { data: head.data, filters }, next };
}

/** Reads the rule that sorts a field, from the record that starts it. */
export function readSort(view: PivotView, at: number, field: number): { sort: PivotSort; next: number } {
	const { rule, next } = readRule(view, at + 1);
	if (field < 0 || !isPart(view.rest[next], AUTO_SORT, END)) bad();
	return { sort: { field, up: (view.rest[at]!.data[6]! & 1) !== 0, rule }, next: next + 1 };
}

/** Reads the conditional formats, from the record that starts their list. */
export function readConditions(view: PivotView, at: number): { conditions: PivotCondition[]; next: number } {
	const { rest } = view;
	const conditions: PivotCondition[] = [];
	let next = at + 1;
	while (isPart(rest[next], CONDITION, 0x35)) {
		const { data } = rest[next++]!;
		if (data.length < 28) bad();
		const bytes = viewOf(data);
		const rules: PivotRule[] = [];
		while (isPart(rest[next], RULE, 0)) {
			const read = readRule(view, next);
			rules.push(read.rule);
			next = read.next;
		}
		if (bytes.getUint32(24, true) !== rules.length || !isPart(rest[next++], CONDITION, END)) bad();
		conditions.push({ data, scope: bytes.getUint32(12, true), priority: bytes.getUint32(20, true), rules });
	}
	if (!isPart(rest[next], CONDITIONS, END)) bad();
	return { conditions, next: next + 1 };
}

const part = (kind: number, sub: number, value = 0): XlsRec => {
	const data = new Uint8Array(12);
	const bytes = viewOf(data);
	bytes.setUint16(0, ADDL, true);
	data[4] = kind;
	data[5] = sub;
	bytes.setUint32(6, value, true);
	return rec(ADDL, data);
};

/** Fields that the filters of a rule name, without the list of values. */
const named = ({ filters }: PivotRule): RuleFilter[] => filters.filter(({ field }) => field >= 0);

function ruleRecords(view: PivotView, { data, filters }: PivotRule): XlsRec[] {
	// The place of a field on its axis counts properties of members too.
	const axes = [axisFields(view, view.rows), axisFields(view, view.columns)] as const;
	return [
		part(RULE, 0),
		rec(ADDL, data),
		...[...filters].sort((a, b) => a.field - b.field).flatMap((filter) => {
			const head = new Uint8Array(filter.data);
			const bytes = viewOf(head);
			const { field } = filter;
			const [row, column] = [axes[0].indexOf(field), axes[1].indexOf(field)];
			bytes.setUint16(12, (bytes.getUint16(12, true) & ~(ON_ROWS | ON_COLUMNS | ON_DATA)) | (row >= 0 ? ON_ROWS : column >= 0 ? ON_COLUMNS : ON_DATA), true);
			bytes.setInt32(16, Math.max(row, column, 0), true);
			bytes.setInt32(20, field, true);
			const items = field === VALUES ? filter.values : filter.items.map((item) => view.fields[field]!.items!.indexOf(item)).sort((a, b) => a - b);
			const list = new Uint8Array(12 + items.length * 2);
			list.set(part(RULE_FILTER, 0x15).data);
			items.forEach((item, i) => viewOf(list).setUint16(12 + i * 2, item, true));
			return [part(RULE_FILTER, 0), rec(ADDL, head), ...(items.length ? [rec(ADDL, list)] : []), part(RULE_FILTER, END)];
		}),
		part(RULE, END),
	];
}

export const sortRecords = (view: PivotView, { up, rule }: PivotSort): XlsRec[] => [part(AUTO_SORT, 0, up ? 1 : 0), ...ruleRecords(view, rule), part(AUTO_SORT, END)];

export const conditionRecords = (view: PivotView, conditions: readonly PivotCondition[]): XlsRec[] =>
	conditions.length
		? [
				part(CONDITIONS, 0, conditions.length),
				...conditions.flatMap(({ data, rules }) => [rec(ADDL, data), ...rules.flatMap((rule) => ruleRecords(view, rule)), part(CONDITION, END)]),
				part(CONDITIONS, END),
			]
		: [];

/** The rule that sorts a field by the results where fields of the other axis have certain items. */
function sortRule(field: number, up: boolean, value: number, places: readonly { field: number; item: ViewItem }[]): PivotSort {
	const filter = (at: number, items: ViewItem[], values: number[]): RuleFilter => {
		const data = new Uint8Array(28);
		data.set(part(RULE_FILTER, 0x14).data);
		const bytes = viewOf(data);
		bytes.setUint16(14, 1, true);
		bytes.setUint32(24, 1, true);
		return { data, field: at, items, values };
	};
	const data = new Uint8Array(34);
	data.set(part(RULE, 0x13).data);
	const bytes = viewOf(data);
	bytes.setUint32(12, 0x10, true);
	bytes.setUint32(22, places.length + 1, true);
	bytes.setInt32(30, -1, true);
	const filters = [filter(VALUES, [], [value]), ...places.map(({ field: at, item }) => filter(at, [item], []))];
	return { field, up, rule: { data, filters } };
}

/** Turns the sorts by one row or column that a caller asked for into rules. */
export function placeSorts(view: PivotView, newer: { sorts: PivotSort[] }): void {
	view.fields.forEach((field, index) => {
		if (!field.sortAt?.length) return;
		const other = view.rows.includes(index) ? view.columns : view.rows;
		const places = field.sortAt;
		if (places.some((place) => !other.includes(place.field)) || new Set(places.map((place) => place.field)).size !== places.length) refuse('invalid-pivot-sort');
		newer.sorts.push(sortRule(index, (field.flags & FIELD_BITS.ascending) !== 0, Math.max(field.sortBy, 0), places));
		// Versions before 2007 find the items in order, but do not sort them.
		field.sortBy = -1;
		field.flags &= ~FIELD_BITS.autoSort;
	});
}

/** Index of the value that a rule sorts by. */
export const sortValue = ({ rule }: PivotSort): number => rule.filters.find(({ field }) => field === VALUES)?.values[0] ?? 0;

/** The function of the results that a rule sorts by, when it names a subtotal with a function of its own. */
export function sortFunction({ rule }: PivotSort): number | undefined {
	const own = named(rule).map(({ data }) => viewOf(data).getUint16(14, true) >>> 2).filter((bits) => bits > 0 && Number.isInteger(Math.log2(bits)));
	return own.length ? Math.log2(own[0]!) : undefined;
}

/**
 * Follows a rule to the fields, items and values of a changed table. Undefined where one of them has
 * gone or its field stands on another axis, unless that does not matter: Excel then forgets the rule.
 */
export function moveRule(rule: PivotRule, view: PivotView, field: (old: number) => number, value: (old: number) => number, across = false, place?: (field: number, item: ViewItem) => number): PivotRule | undefined {
	const filters: RuleFilter[] = [];
	for (const filter of rule.filters) {
		if (filter.field === VALUES) {
			const values = filter.values.map(value);
			if (values.includes(-1)) return undefined;
			filters.push({ ...filter, values });
			continue;
		}
		if (filter.field < 0) {
			filters.push(filter);
			continue;
		}
		const next = field(filter.field);
		const axis = viewOf(filter.data).getUint16(12, true) & ON_ROWS ? view.rows : view.columns;
		if (next < 0 || !(axis.includes(next) || (across && (view.rows.includes(next) || view.columns.includes(next))))) return undefined;
		const list = view.fields[next]!.items;
		const items = filter.items.map((old) => (place ? list?.[place(filter.field, old)] : list?.find(({ id }) => id !== undefined && id === old.id)));
		if (!items.every((item) => item && !item.hidden)) return undefined;
		filters.push({ ...filter, field: next, items: items as ViewItem[] });
	}
	return { data: rule.data, filters };
}

/** Whether a sort by one row or column still has a field to sort by it. */
export function sorts({ field, rule }: PivotSort, view: PivotView): boolean {
	const other = view.rows.includes(field) ? view.columns : view.columns.includes(field) ? view.rows : [];
	return named(rule).length > 0 && named(rule).every((filter) => other.includes(filter.field));
}

/** The lines of an axis that a rule means. */
function linesOf(view: PivotView, axis: readonly number[], lines: readonly PivotLine[], rule: PivotRule, scope: number): number[] {
	const rows = axis === view.rows;
	const real = axis.filter((field) => field !== VALUES);
	const list = axis.includes(VALUES) ? rule.filters.find(({ field }) => field === VALUES)?.values : undefined;
	const filters = named(rule).filter(({ field }) => axis.includes(field));
	const last = filters.reduce<RuleFilter | undefined>((far, one) => (far && axis.indexOf(far.field) > axis.indexOf(one.field) ? far : one), undefined);
	const grand = (viewOf(rule.data).getUint32(12, true) & (rows ? GRAND_ROWS : GRAND_COLUMNS)) !== 0;
	const total = last ? viewOf(last.data).getUint16(14, true) : 0;
	const [level, listed] = [last ? axis.indexOf(last.field) : -1, axis.indexOf(VALUES)];
	const own = lines.some(({ type, path }) => type === 0 && path.length - 1 === level);
	// The innermost field has no totals, so a rule for those means its items.
	const single = own && last?.field === real.at(-1) && total & 2;
	const means = (line: PivotLine): boolean => {
		const { type, path, value } = line;
		if (type === BLANK_LINE) return false;
		// Where the values are listed, the lines above them have none, unless the rule names no value.
		if (list && ((type === 0 && path.length <= listed) || (list.length > 0 && !list.includes(value)))) return false;
		if (scope === VALUE || !real.length) return true;
		// A cell of a cube that no field of an axis names stands for all lines, the total among them.
		if (type === 13 || !last) return type === 13 ? grand || (!last && isCube(view)) : !grand;
		// A closed member of a cube leaves the place of its inner level open.
		if (path[level]! < 0) return false;
		if (type === 0) {
			if (path.length - 1 !== Math.max(level, list ? listed : -1) || !(total & 1 || single || (list && listed > level))) return false;
		} else {
			const depth = axis[path.length - 1] === VALUES ? path.length - 2 : path.length - 1;
			// Where an outer item has no line of its own, its total stands for it.
			if (depth !== level || !(total & (1 << type) || (total & 1 && type === 1 && !own))) return false;
		}
		return filters.every(({ field, items }) => !items.length || items.includes(view.fields[field]!.items![path[axis.indexOf(field)]!]!));
	};
	return lines.flatMap((line, i) => (means(line) ? [i] : []));
}

/** Neighbours as one run each. */
function runs(list: readonly number[]): [number, number][] {
	const out: [number, number][] = [];
	for (const at of list) {
		const last = out.at(-1);
		if (last && last[1] === at - 1) last[1] = at;
		else out.push([at, at]);
	}
	return out;
}

/** The cells of a table that a conditional format covers. */
export function conditionRanges(view: PivotView, { scope, rules }: PivotCondition): XlsRange[] {
	const out: XlsRange[] = [];
	for (const rule of rules) {
		const rows = runs(linesOf(view, view.rows, view.rowLines, rule, scope));
		const columns = runs(linesOf(view, view.columns, view.columnLines, rule, scope));
		for (const [firstRow, lastRow] of rows)
			for (const [firstCol, lastCol] of columns)
				out.push({
					firstRow: view.firstData + firstRow,
					lastRow: view.firstData + lastRow,
					firstCol: view.firstDataCol + firstCol,
					lastCol: view.firstDataCol + lastCol,
				});
	}
	if (out.length > MAX_RANGES) refuse('pivot-table-too-large');
	return out;
}

/** Whether a format is for chosen cells. */
export const isChosen = ({ scope }: PivotCondition): boolean => scope === CHOSEN;

/** Whether a format is for all cells of a value. */
export const isForValue = ({ scope }: PivotCondition): boolean => scope === VALUE;
