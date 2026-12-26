/**
 * Which icon of a conditional format a cell shows, as filters by icon need it. Compared with
 * Excel 16 for thresholds of every type but formulas other than constants and single cells.
 *
 * @module legacy-excel-condition-icons
 */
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

/** Position of a threshold among sorted values. `calculate` gives the result of formulas other than constants and single cells. */
export function limit(sheet: XlsSheet, { type, value, formula }: XlsConditionValue, values: readonly number[], calculate?: (formula: string) => number | undefined): number {
	if (type === 'min') return values[0]!;
	if (type === 'max') return values.at(-1)!;
	let given = value;
	if (formula !== undefined && calculate && type !== 'percentile') given = calculate(formula);
	else if (formula !== undefined) {
		// Excel does not follow its own rule for percentiles that are given as a formula.
		if (type === 'percentile') refuse('filter-not-supported');
		const node = parseFormula(formula);
		if (node.type === 'number') given = node.value;
		else if (node.type === 'ref' && !node.last && (!node.sheets || (node.sheets.first === node.sheets.last && node.sheets.first === sheet.name))) {
			const cell = sheet.cells.find(({ row, col }) => row === node.first.row && col === node.first.col);
			given = typeof cell?.value === 'number' ? cell.value : undefined;
		} else given = undefined;
	}
	if (given === undefined) refuse('filter-not-supported');
	const low = values[0]!;
	if (type === 'percent') return low + ((values.at(-1)! - low) * given) / 100;
	if (type !== 'percentile') return given;
	const at = ((values.length - 1) * Math.min(Math.max(given, 0), 100)) / 100;
	const base = values[Math.floor(at)]!;
	return base + (values[Math.ceil(at)]! - base) * (at - Math.floor(at));
}

/** Where the second and later icons of a set start. */
export const iconSteps = ({ icons, thresholds }: NonNullable<XlsConditionalRule['iconSet']>): NonNullable<NonNullable<XlsConditionalRule['iconSet']>['thresholds']> =>
	thresholds ?? Array.from({ length: Number(icons[0]) - 1 }, (_, i) => ({ at: { type: 'percent' as const, value: Math.round((100 * (i + 1)) / Number(icons[0])) }, orEqual: true }));

/** A function that gives the icon of the cells of a column, for the rows from `firstRow` to `lastRow`. */
export function iconFinder(sheet: XlsSheet, area: XlsRange): (row: number, col: number, value: unknown) => ShownIcon | undefined {
	const rules = sheet.conditionalFormats
		.flatMap((format) => format.rules.map((rule): { format: XlsConditionalFormat; rule: XlsConditionalRule } => ({ format, rule })))
		.filter(({ format }) => format.ranges.some((r) => r.firstRow <= area.lastRow && r.lastRow >= area.firstRow && r.firstCol <= area.lastCol && r.lastCol >= area.firstCol))
		.sort((a, b) => (a.rule.priority ?? 0) - (b.rule.priority ?? 0));
	const last = rules.map(({ rule }) => rule.iconSet !== undefined).lastIndexOf(true);
	// Such a rule takes the icons of the cells for which it holds.
	if (rules.slice(0, last + 1).some(({ rule }) => rule.stopIfTrue && !rule.iconSet)) refuse('filter-not-supported');
	const sets = rules.flatMap(({ format, rule: { iconSet } }) => {
		if (!iconSet) return [];
		const values = valuesOf(sheet, format);
		const count = Number(iconSet.icons[0]);
		const steps = iconSteps(iconSet);
		const limits = values.length ? steps.map(({ at, orEqual = true }) => ({ at: limit(sheet, at, values), orEqual })) : [];
		return [{ format, icons: iconSet.icons, reverse: iconSet.reverse === true, limits, count }];
	});
	return (row, col, value) => {
		const set = sets.find(({ format }) => format.ranges.some((range) => inside(range, row, col)));
		if (!set || typeof value !== 'number') return undefined;
		const step = set.limits.map(({ at, orEqual }) => (orEqual ? value >= at : value > at)).lastIndexOf(true) + 1;
		return { icons: set.icons, icon: set.reverse ? set.count - 1 - step : step };
	};
}
