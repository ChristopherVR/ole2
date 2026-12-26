/**
 * Which icon of a conditional format a cell shows, as filters by icon need it. Compared with
 * Excel 16 for thresholds of every type, also those that are given as formulas.
 *
 * @module legacy-excel-condition-icons
 */
import type { Scalar } from './legacy-excel-calc-values.js';
import type { RuleCalculator } from './legacy-excel-calculate.js';
import { parseFormula } from './legacy-excel-formula-parse.js';
import { refuse } from './legacy-excel-stream-model.js';
import type { XlsConditionValue, XlsConditionalFormat, XlsConditionalRule, XlsIconSet, XlsRange, XlsSheet } from './legacy-excel-workbook-types.js';

export interface ShownIcon {
	icons: XlsIconSet;
	/** From 0 for the first icon of the set. */
	icon: number;
}

export const inside = ({ firstRow, lastRow, firstCol, lastCol }: XlsRange, row: number, col: number): boolean =>
	row >= firstRow && row <= lastRow && col >= firstCol && col <= lastCol;

/** Values of the cells that the rule covers, smallest first. */
export function valuesOf(sheet: XlsSheet, { ranges }: XlsConditionalFormat): number[] {
	return sheet.cells
		.flatMap(({ row, col, value }) => (typeof value === 'number' && ranges.some((range) => inside(range, row, col)) ? [value] : []))
		.sort((a, b) => a - b);
}

/** Where a step starts. Undefined when Excel shows no icons for its result. */
export function limit({ type, value, formula }: XlsConditionValue, values: readonly number[], calculator: RuleCalculator, base: { row: number; col: number }): number | undefined {
	if (type === 'min') return values[0];
	if (type === 'max') return values.at(-1);
	if (type === 'percentile' && formula !== undefined) {
		const { type: kind } = parseFormula(formula);
		// Measured: Excel takes a percentile from a cell or a name for a value. A name for a cell
		// leaves no icons, and any other formula stands for the value 0.
		if (calculator.isNameOfCells(formula, base)) return undefined;
		if (kind !== 'name' && (kind !== 'ref' || formula.includes(':'))) return 0;
	}
	const given = formula === undefined ? value : (calculator.value(formula, base, base) ?? refuse('filter-not-supported'));
	if (typeof given !== 'number') return undefined;
	const low = values[0]!;
	if (type === 'percent') return low + ((values.at(-1)! - low) * given) / 100;
	if (type !== 'percentile') return given;
	const at = ((values.length - 1) * Math.min(Math.max(given, 0), 100)) / 100;
	const under = values[Math.floor(at)]!;
	return under + (values[Math.ceil(at)]! - under) * (at - Math.floor(at));
}

/** A test whether a rule holds for a cell with a number. */
function stopTest(sheet: XlsSheet, { ranges }: XlsConditionalFormat, rule: XlsConditionalRule, calculator: RuleCalculator): (row: number, col: number, value: number) => boolean {
	const base = { row: ranges[0]!.firstRow, col: ranges[0]!.firstCol };
	const { type, operator, formula1, formula2, top10 } = rule;
	const result = (formula: string | undefined, row: number, col: number): Scalar => {
		const value = formula === undefined ? undefined : calculator.value(formula, base, { row, col });
		return value === undefined ? refuse('filter-not-supported') : value;
	};
	if (type === 'expression')
		return (row, col) => {
			const value = result(formula1, row, col);
			return typeof value === 'number' ? value !== 0 : value === true;
		};
	if (type === 'cellIs') {
		const op = { greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=', equal: '=', notEqual: '<>', between: '', notBetween: '' }[operator ?? 'equal'];
		return (row, col, value) => {
			const first = result(formula1, row, col);
			if (op) return calculator.compare(value, op, first);
			const second = result(formula2, row, col);
			const [low, high] = calculator.compare(first, '<=', second) ? [first, second] : [second, first];
			const inside = calculator.compare(value, '>=', low) && calculator.compare(value, '<=', high);
			return (operator === 'between') === inside;
		};
	}
	if (type !== 'top10' || !top10) return refuse('filter-not-supported');
	const values = valuesOf(sheet, { ranges, rules: [] });
	if (!top10.bottom) values.reverse();
	const count = top10.percent ? Math.max(1, Math.floor((values.length * top10.rank) / 100)) : top10.rank;
	const last = values[Math.min(count, values.length) - 1] ?? 0;
	return (_, __, value) => (top10.bottom ? value <= last : value >= last);
}

/** Where the second and later icons of a set start. */
export const iconSteps = ({ icons, thresholds }: NonNullable<XlsConditionalRule['iconSet']>): NonNullable<NonNullable<XlsConditionalRule['iconSet']>['thresholds']> =>
	thresholds ?? Array.from({ length: Number(icons[0]) - 1 }, (_, i) => ({ at: { type: 'percent' as const, value: Math.round((100 * (i + 1)) / Number(icons[0])) }, orEqual: true }));

/** A function that gives the icon of the cells of a column, for the rows from `firstRow` to `lastRow`. */
export function iconFinder(sheet: XlsSheet, area: XlsRange, calculator: RuleCalculator): (row: number, col: number, value: unknown) => ShownIcon | undefined {
	const rules = sheet.conditionalFormats
		.flatMap((format) => format.rules.map((rule): { format: XlsConditionalFormat; rule: XlsConditionalRule } => ({ format, rule })))
		.filter(({ format }) => format.ranges.some((r) => r.firstRow <= area.lastRow && r.lastRow >= area.firstRow && r.firstCol <= area.lastCol && r.lastCol >= area.firstCol))
		.sort((a, b) => (a.rule.priority ?? 0) - (b.rule.priority ?? 0));
	const last = rules.map(({ rule }) => rule.iconSet !== undefined).lastIndexOf(true);
	const steps = rules.slice(0, last + 1).flatMap(({ format, rule }): Step[] => {
		const { iconSet } = rule;
		if (!iconSet) return rule.stopIfTrue ? [{ ranges: format.ranges, stops: stopTest(sheet, format, rule, calculator) }] : [];
		const values = valuesOf(sheet, format);
		const count = Number(iconSet.icons[0]);
		const thresholds = iconSteps(iconSet);
		const base = { row: format.ranges[0]!.firstRow, col: format.ranges[0]!.firstCol };
		const limits = values.length ? thresholds.map(({ at, orEqual = true }) => ({ at: limit(at, values, calculator, base), orEqual })) : [];
		return [{ ranges: format.ranges, set: { icons: iconSet.icons, reverse: iconSet.reverse === true, limits, count } }];
	});
	return (row, col, value) => {
		if (typeof value !== 'number') return undefined;
		for (const { ranges, stops, set } of steps) {
			if (!ranges.some((range) => inside(range, row, col))) continue;
			// Such a rule takes the icons of the cells for which it holds.
			if (stops?.(row, col, value)) return undefined;
			if (!set) continue;
			if (set.limits.some(({ at }) => at === undefined)) return undefined;
			const step = set.limits.map(({ at, orEqual }) => (orEqual ? value >= at! : value > at!)).lastIndexOf(true) + 1;
			return { icons: set.icons, icon: set.reverse ? set.count - 1 - step : step };
		}
		return undefined;
	};
}

interface Step {
	ranges: readonly XlsRange[];
	stops?: (row: number, col: number, value: number) => boolean;
	set?: { icons: XlsIconSet; reverse: boolean; count: number; limits: { at: number | undefined; orEqual: boolean }[] };
}
