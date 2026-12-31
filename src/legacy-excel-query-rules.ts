/**
 * Conditional formats in the rows of a query whose number of rows changes. Excel treats the last
 * row as one that stays and is only filled again, and gives new rows what is usual in the first
 * five. Measured with Excel 16.
 *
 * @module legacy-excel-query-rules
 */
import { rangesOf, ruleContent, writeRanges } from './legacy-excel-shift-rules.js';
import { joinRanges } from './legacy-excel-shift.js';
import type { XlsRec } from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

type Rules = ReadonlySet<XlsRec>;
type Covers = ReturnType<typeof rangesOf>;

const holds = ({ firstRow, lastRow, firstCol, lastCol }: XlsRange, row: number, col: number): boolean =>
	row >= firstRow && row <= lastRow && col >= firstCol && col <= lastCol;
const rulesAt = (covers: Covers, row: number, col: number): Rules =>
	new Set(covers.filter(({ ranges }) => ranges.some((range) => holds(range, row, col))).map(({ record }) => record));
const within = (a: Rules, b: Rules): boolean => [...a].every((rule) => b.has(rule));
const same = (a: Rules, b: Rules): boolean => a.size === b.size && within(a, b);

/** What is left of a range without the cells of another one. */
function without(range: XlsRange, cut: XlsRange): XlsRange[] {
	const { firstRow, lastRow, firstCol, lastCol } = range;
	const [top, bottom] = [Math.max(firstRow, cut.firstRow), Math.min(lastRow, cut.lastRow)];
	const [left, right] = [Math.max(firstCol, cut.firstCol), Math.min(lastCol, cut.lastCol)];
	if (top > bottom || left > right) return [range];
	return [
		...(firstRow < top ? [{ ...range, lastRow: top - 1 }] : []),
		...(firstCol < left ? [{ firstRow: top, lastRow: bottom, firstCol, lastCol: left - 1 }] : []),
		...(lastCol > right ? [{ firstRow: top, lastRow: bottom, firstCol: right + 1, lastCol }] : []),
		...(lastRow > bottom ? [{ ...range, firstRow: bottom + 1 }] : []),
	];
}

/** Adds a cell to the ones collected so far. Cells that follow each other down a column are one range. */
function collect(ranges: XlsRange[], row: number, col: number): void {
	const last = ranges.at(-1);
	if (last && last.firstCol === col && last.lastRow === row - 1) last.lastRow = row;
	else ranges.push({ firstRow: row, lastRow: row, firstCol: col, lastCol: col });
}

/**
 * Give cells other rules. Formulas count from the cell, so only the ranges change. Of rules that
 * say the same a cell gets one. A rule that loses its last cell goes.
 */
function assign(records: XlsRec[], covers: Covers, cells: readonly { row: number; col: number; rules: Rules }[]): void {
	const changes = new Map(covers.map(({ record }) => [record, { lost: [] as XlsRange[], gained: [] as XlsRange[] }]));
	const content = new Map(covers.map(({ record }) => [record, ruleContent(records, record)]));
	for (const { row, col, rules } of cells) {
		const said = new Set<string>();
		const wanted = new Set([...rules].filter((rule) => !said.has(content.get(rule)!) && said.add(content.get(rule)!)));
		const own = rulesAt(covers, row, col);
		for (const record of own) if (!wanted.has(record)) collect(changes.get(record)!.lost, row, col);
		for (const record of wanted) if (!own.has(record)) collect(changes.get(record)!.gained, row, col);
	}
	for (const { record, ranges } of covers) {
		const { lost, gained } = changes.get(record)!;
		if (!lost.length && !gained.length) continue;
		const kept = lost.reduce<XlsRange[]>((left, cut) => left.flatMap((range) => without(range, cut)), ranges);
		writeRanges(records, record, joinRanges([...kept, ...gained]));
	}
}

/**
 * Give the last row the conditional formats of another one. It keeps its own as well when the two
 * rows share one that covers all the columns.
 */
export function refillRules(records: XlsRec[], from: number, to: number, [left, right]: readonly [number, number]): void {
	const covers = rangesOf(records);
	const columns = Array.from({ length: right - left + 1 }, (_, i) => left + i);
	const keep = covers.some(({ ranges }) => [from, to].every((row) => columns.every((col) => ranges.some((range) => holds(range, row, col)))));
	assign(records, covers, columns.map((col) => ({ row: to, col, rules: new Set([...(keep ? rulesAt(covers, to, col) : []), ...rulesAt(covers, from, col)]) })));
}

/** Whether the rows have two looks in turns; new ones then get that of the last row but one. */
export const inTurns = <T>(rows: readonly T[], equal: (a: T, b: T) => boolean): boolean =>
	rows.length > 2 && !equal(rows[0]!, rows[1]!) && rows.every((row, i) => i < 2 || equal(row, rows[i - 2]!));

/**
 * The rules that most of the rows have, and of several those that start last. Rows without rules
 * count together with the ones that have the rules of the last row.
 */
function usualRules(rows: readonly Rules[]): Rules | undefined {
	if (rows.every(({ size }) => size) && inTurns(rows, same)) return rows.at(-2);
	const times = (rules: Rules): number => rows.filter((other) => same(rules, other)).length;
	const last = rows.at(-1)!;
	let best: { rules: Rules; count: number } | undefined;
	rows.forEach((rules, i) => {
		if (rows.findIndex((other) => same(rules, other)) < i) return;
		const count = times(rules) + (!rules.size && last.size ? times(last) : 0);
		if (count >= (best?.count ?? 0)) best = { rules, count };
	});
	return best && (best.count > 1 || rows.length === 1) ? best.rules : undefined;
}

export interface NewRows {
	first: number;
	last: number;
	/** Whether rows were inserted, or the query is in a list. */
	inserted: boolean;
	/** The last row before, if it was filled again. */
	refilled?: number;
	/** The columns of the query, each with those of the first rows that have its usual format. */
	columns: readonly { col: number; rows: readonly number[] }[];
}

/**
 * Give new rows the conditional formats that are usual in the first rows, as the last row with
 * them has them. More rules of that row stay behind if the new rows, having been inserted, have
 * some of the usual ones but not all of these; not those of the row that was filled again.
 */
export function extendRules(records: XlsRec[], { first, last, inserted, refilled, columns }: NewRows): void {
	const covers = rangesOf(records);
	const added = Array.from({ length: last - first + 1 }, (_, i) => first + i);
	assign(records, covers, columns.flatMap(({ col, rows }) => {
		const looks = rows.map((row) => rulesAt(covers, row, col));
		const usual = looks.length ? usualRules(looks) : undefined;
		const at = usual ? looks.map((rules) => within(usual, rules)).lastIndexOf(true) : -1;
		const model = looks[at];
		if (!model?.size) return [];
		const own = added.map((row) => rulesAt(covers, row, col));
		const some = inserted && rows[at] !== refilled && own.some((rules) => [...usual!].some((rule) => rules.has(rule)));
		const rules = some ? new Set([...model].filter((rule) => usual!.has(rule) || own.every((item) => item.has(rule)))) : model;
		return added.map((row) => ({ row, col, rules }));
	}));
}

/** The conditional formats of a cell, as a key. */
export function ruleKey(records: readonly XlsRec[], row: number, col: number): string {
	return rangesOf(records).flatMap(({ ranges }, i) => (ranges.some((range) => holds(range, row, col)) ? [i] : [])).join();
}
