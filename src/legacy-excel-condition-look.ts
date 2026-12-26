/**
 * How the conditional formats of a sheet make its cells look: which rules hold for a cell, and the
 * fonts, fills, borders, bars and icons that follow. Compared with the pictures Excel 16 makes.
 *
 * @module legacy-excel-condition-look
 */
import { formulaResults } from './legacy-excel-calculate.js';
import { iconSteps, inside, limit, valuesOf, type ShownIcon } from './legacy-excel-condition-icons.js';
import { errorOf, isError } from './legacy-excel-calc-values.js';
import { XlsFormulaError } from './legacy-excel-formula-parse.js';
import { XlsRefusal } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import type { XlsBorderEdge, XlsCell, XlsColor, XlsConditionalFormat, XlsConditionalRule, XlsConditionPreset, XlsDifferentialStyle, XlsWorkbook } from './legacy-excel-workbook-types.js';

/** What conditional formats change in one cell. */
export interface ConditionLook {
	font: NonNullable<XlsDifferentialStyle['font']>;
	/** The colour of a scale is a solid fill. */
	fill?: NonNullable<XlsDifferentialStyle['fill']>;
	/** `null` for an edge that a rule removes. */
	border: Partial<Record<'left' | 'right' | 'top' | 'bottom', XlsBorderEdge | null>>;
	numFmt?: string;
	/** Length from 0 to 1. */
	bar?: { color: XlsColor; length: number };
	icon?: ShownIcon;
	/** The number is left out beside a bar or an icon. */
	hidden?: boolean;
}

type Value = XlsCell['value'];
/** Applies a rule to a cell; false when the rule does not hold there. */
type Test = (row: number, col: number, value: Value, look: ConditionLook) => boolean;
type Mix = (from: XlsColor, to: XlsColor, share: number) => XlsColor;

const OPERATORS: Partial<Record<NonNullable<XlsConditionalRule['operator']>, string>> = { equal: '=', notEqual: '<>', greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=' };

/** Text that is neither a number, date or logical value nor a pattern. */
const PLAIN = /^(?!(?:true|false)$)[a-z][a-z ]*$/i;

const cellName = (row: number, col: number): string => `${col > 25 ? String.fromCharCode(64 + Math.floor(col / 26)) : ''}${String.fromCharCode(65 + (col % 26))}${row + 1}`;

/** The formula that tests a cell, written for the first cell of the ranges. */
function formulaOf({ type, operator, formula1, formula2 }: XlsConditionalRule, cell: string): string | undefined {
	if (type !== 'cellIs') return formula1;
	if (formula1 === undefined || !operator) return undefined;
	const sign = OPERATORS[operator];
	if (sign) return `${cell}${sign}(${formula1})`;
	if (formula2 === undefined) return undefined;
	// Excel takes the limits in either order.
	const between = `OR(AND(${cell}>=(${formula1}),${cell}<=(${formula2})),AND(${cell}>=(${formula2}),${cell}<=(${formula1})))`;
	return operator === 'between' ? between : `NOT(${between})`;
}

class Conditions {
	readonly #results: ReturnType<typeof formulaResults>;

	constructor(
		editor: XlsWorkbookEditor,
		readonly workbook: XlsWorkbook,
		readonly tab: number,
		clock: Date,
		readonly mix: Mix,
	) {
		this.#results = formulaResults(editor, workbook, tab, clock);
	}

	/** Position of a threshold, or undefined where its formula has no number as its result. */
	#limit(at: Parameters<typeof limit>[1], values: readonly number[]): number | undefined {
		const calculate = (formula: string): number => {
			const value = this.#results(formula, { row: 0, col: 0 })(0, 0);
			return typeof value === 'number' ? value : Number.NaN;
		};
		const found = limit(this.workbook.sheets[this.tab]!, at, values, calculate);
		return Number.isFinite(found) ? found : undefined;
	}
	#limits(list: readonly Parameters<typeof limit>[1][], values: readonly number[]): number[] | undefined {
		const found = list.map((at) => this.#limit(at, values));
		return found.every((value) => value !== undefined) ? (found as number[]) : undefined;
	}

	/** A rule as a test that also applies it; undefined for one that has no effect. */
	test(format: XlsConditionalFormat, rule: XlsConditionalRule): Test | undefined {
		const sheet = this.workbook.sheets[this.tab]!;
		const values = (): number[] => valuesOf(sheet, format);
		if (rule.colorScale) return this.#scale(rule.colorScale, values());
		if (rule.dataBar) return this.#bar(rule.dataBar, values());
		if (rule.iconSet) return this.#icons(rule.iconSet, values());
		const { style = {} } = rule;
		const holds = this.#holds(format, rule, values);
		return (
			holds &&
			((row, col, value, look) => {
				if (!holds(row, col, value)) return false;
				look.font = { ...style.font, ...look.font };
				look.border = { ...style.border, ...look.border };
				if (style.fill) look.fill ??= style.fill;
				if (style.numFmt !== undefined) look.numFmt ??= style.numFmt;
				return true;
			})
		);
	}

	#scale(points: NonNullable<XlsConditionalRule['colorScale']>, values: readonly number[]): Test | undefined {
		if (!values.length || points.length < 2) return undefined;
		// Excel sorts the limits, but leaves the colours where they are.
		const limits = this.#limits(points.map(({ at }) => at), values)?.sort((a, b) => a - b);
		if (!limits) return undefined;
		return (_row, _col, value, look) => {
			if (typeof value !== 'number') return false;
			const next = limits.findIndex((at) => value < at);
			const color = (i: number): XlsColor => points[i]!.color;
			const fg = next === 0 ? color(0) : next < 0 ? color(points.length - 1) : this.mix(color(next - 1), color(next), (value - limits[next - 1]!) / (limits[next]! - limits[next - 1]!));
			look.fill ??= { pattern: 'solid', fg };
			return true;
		};
	}

	#bar({ color, min = { type: 'min' }, max = { type: 'max' }, minLength = 0, maxLength = 100, showValue = true }: NonNullable<XlsConditionalRule['dataBar']>, values: readonly number[]): Test | undefined {
		const limits = values.length ? this.#limits([min, max], values) : undefined;
		if (!limits) return undefined;
		const [low, high] = limits as [number, number];
		return (_row, _col, value, look) => {
			if (typeof value !== 'number') return false;
			const share = low === high ? 0.5 : Math.max(0, Math.min(1, (value - low) / (high - low)));
			if (look.bar) return true;
			look.bar = { color, length: Math.max(0, Math.min(1, (minLength + (maxLength - minLength) * share) / 100)) };
			if (!showValue) look.hidden = true;
			return true;
		};
	}

	#icons(set: NonNullable<XlsConditionalRule['iconSet']>, values: readonly number[]): Test | undefined {
		const steps = iconSteps(set);
		const limits = values.length ? this.#limits(steps.map(({ at }) => at), values) : undefined;
		if (!limits) return undefined;
		return (_row, _col, value, look) => {
			if (typeof value !== 'number') return false;
			const icon = steps.map(({ orEqual = true }, i) => (orEqual ? value >= limits[i]! : value > limits[i]!)).lastIndexOf(true) + 1;
			if (look.icon) return true;
			look.icon = { icons: set.icons, icon: set.reverse ? steps.length - icon : icon };
			if (set.showValue === false) look.hidden = true;
			return true;
		};
	}

	#holds(format: XlsConditionalFormat, rule: XlsConditionalRule, values: () => number[]): ((row: number, col: number, value: Value) => boolean) | undefined {
		const { preset, top10 } = rule;
		if (top10) {
			const list = values();
			const count = Math.min(list.length, top10.percent ? Math.max(1, Math.floor((list.length * top10.rank) / 100)) : top10.rank);
			const last = top10.bottom ? list[count - 1] : list[list.length - count];
			return last === undefined || count < 1 ? undefined : (_row, _col, value) => typeof value === 'number' && (top10.bottom ? value <= last : value >= last);
		}
		if (preset === 'uniqueValues' || preset === 'duplicateValues') {
			const counted = this.#counted(format, preset);
			if (counted) return counted;
		}
		if (preset && /Average$/.test(preset)) return this.#average(format, preset, rule.standardDeviations, values());
		const { firstRow: row, firstCol: col } = format.ranges[0]!;
		const formula = formulaOf(rule, cellName(row, col));
		if (formula === undefined) return undefined;
		const result = this.#results(formula, { row, col });
		return (at, column) => {
			const value = result(at, column);
			return typeof value === 'number' ? value !== 0 : value === true;
		};
	}
	/** Counts numbers and plain words at once. The formula of the rule knows what else counts as equal, such as `1` and `"1"`. */
	#counted({ ranges }: XlsConditionalFormat, preset: XlsConditionPreset): ((row: number, col: number, value: Value) => boolean) | undefined {
		const key = (value: Value): Value => (typeof value === 'string' ? value.toLowerCase() : value);
		const counts = new Map<Value, number>();
		for (const { row, col, value } of this.workbook.sheets[this.tab]!.cells) {
			if (value === null || !ranges.some((range) => inside(range, row, col))) continue;
			if (typeof value !== 'number' && !(typeof value === 'string' && PLAIN.test(value))) return undefined;
			counts.set(key(value), (counts.get(key(value)) ?? 0) + 1);
		}
		return (_row, _col, value) => value !== null && (preset === 'uniqueValues') === (counts.get(key(value)) === 1);
	}
	#average({ ranges }: XlsConditionalFormat, preset: XlsConditionPreset, deviations: number | undefined, values: readonly number[]): ((row: number, col: number, value: Value) => boolean) | undefined {
		if (!values.length) return undefined;
		const mean = values.reduce((sum, value) => sum + value, 0) / values.length;
		const above = preset.startsWith('above');
		if (deviations === undefined) {
			const orEqual = preset.includes('OrEqual');
			return (_row, _col, value) => typeof value === 'number' && ((orEqual && value === mean) || (above ? value > mean : value < mean));
		}
		// The deviation of a range with an error is an error.
		if (this.workbook.sheets[this.tab]!.cells.some(({ row, col, value }) => typeof value === 'object' && value !== null && isError(errorOf(value.error)) && ranges.some((range) => inside(range, row, col)))) return undefined;
		const away = Math.sqrt(values.reduce((sum, value) => sum + (value - mean) ** 2, 0) / values.length) * deviations;
		return (_row, _col, value) => typeof value === 'number' && (above ? value - mean >= away : value - mean <= -away);
	}
}

/**
 * Looks of the cells of a sheet with conditional formats. A rule whose formula cannot be calculated is left out.
 * `editor` is a copy of the workbook made for this: it is changed. `mix` gives a colour between two others.
 */
export function conditionLooks(editor: XlsWorkbookEditor, workbook: XlsWorkbook, tab: number, mix: Mix, clock = new Date()): (row: number, col: number, value: Value) => ConditionLook | undefined {
	const conditions = new Conditions(editor, workbook, tab, clock, mix);
	const rules = workbook.sheets[tab]!.conditionalFormats
		.flatMap((format) => format.rules.map((rule) => ({ format, rule })))
		.sort((a, b) => (a.rule.priority ?? 0) - (b.rule.priority ?? 0))
		.flatMap(({ format, rule }) => {
			try {
				const test = conditions.test(format, rule);
				return test ? [{ ranges: format.ranges, stop: rule.stopIfTrue, test }] : [];
			} catch (error) {
				if (error instanceof XlsRefusal || error instanceof XlsFormulaError) return [];
				throw error;
			}
		});
	return (row, col, value) => {
		const look: ConditionLook = { font: {}, border: {} };
		let any = false;
		for (const { ranges, stop, test } of rules) {
			if (!ranges.some((range) => inside(range, row, col)) || !test(row, col, value, look)) continue;
			any = true;
			if (stop) break;
		}
		return any ? look : undefined;
	};
}
