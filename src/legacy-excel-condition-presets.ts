/**
 * Conditional format rules that Excel 2007 and later show under a name, such as
 * "above average". The file stores a formula for older versions, the number of
 * the name and up to two settings.
 *
 * @module legacy-excel-condition-presets
 */
import { refuse } from './legacy-excel-stream-model.js';
import type {
	XlsConditionalRule,
	XlsConditionPreset,
	XlsRange,
	XlsTextMatch,
} from './legacy-excel-workbook-types.js';

/** `icfTemplate` of each preset. */
export const PRESET_TEMPLATES: Readonly<Record<XlsConditionPreset, number>> = {
	uniqueValues: 0x07,
	containsText: 0x08,
	containsBlanks: 0x09,
	notContainsBlanks: 0x0a,
	containsErrors: 0x0b,
	notContainsErrors: 0x0c,
	today: 0x0f,
	tomorrow: 0x10,
	yesterday: 0x11,
	last7Days: 0x12,
	lastMonth: 0x13,
	nextMonth: 0x14,
	thisWeek: 0x15,
	nextWeek: 0x16,
	lastWeek: 0x17,
	thisMonth: 0x18,
	aboveAverage: 0x19,
	belowAverage: 0x1a,
	duplicateValues: 0x1b,
	aboveOrEqualAverage: 0x1d,
	belowOrEqualAverage: 0x1e,
};
const NAMES = new Map(
	Object.entries(PRESET_TEMPLATES).map(([name, template]) => [template, name as XlsConditionPreset]),
);
export const presetOfTemplate = (template: number): XlsConditionPreset | undefined =>
	NAMES.get(template);

/** Setting of a period, which Excel numbers differently from the templates. */
const PERIODS: Partial<Record<XlsConditionPreset, number>> = {
	today: 0,
	yesterday: 1,
	last7Days: 2,
	thisWeek: 3,
	lastWeek: 4,
	lastMonth: 5,
	tomorrow: 6,
	nextWeek: 7,
	nextMonth: 8,
	thisMonth: 9,
};
const TEXT_MATCHES: readonly XlsTextMatch[] = ['contains', 'notContains', 'beginsWith', 'endsWith'];
const COMPARE: Partial<Record<XlsConditionPreset, string>> = {
	aboveAverage: '>',
	belowAverage: '<',
	aboveOrEqualAverage: '>=',
	belowOrEqualAverage: '<=',
};
/** Most ranges whose formula stays within the 30 arguments of a function. */
const MAX_RANGES = 29;

export interface PresetRule {
	formula: string;
	template: number;
	/** The 16 bytes of `CFExTemplateParams`. */
	parameters: Uint8Array;
}

export type XlsPresetInput = Pick<
	XlsConditionalRule,
	'preset' | 'standardDeviations' | 'text' | 'textMatch'
>;

function columnName(col: number): string {
	return (col > 25 ? String.fromCharCode(64 + Math.floor(col / 26)) : '') + String.fromCharCode(65 + (col % 26));
}

/** Formula and settings of a preset for a list of ranges. */
export function buildPreset(rule: XlsPresetInput, ranges: readonly XlsRange[]): PresetRule {
	const { preset, standardDeviations: deviations, text, textMatch } = rule;
	const template =
		typeof preset === 'string' && Object.hasOwn(PRESET_TEMPLATES, preset)
			? PRESET_TEMPLATES[preset]
			: refuse('invalid-rule');
	const name = preset!;
	const first = ranges[0]!;
	const cell = `${columnName(first.firstCol)}${first.firstRow + 1}`;
	const areas = ranges.map(
		({ firstRow, lastRow, firstCol, lastCol }) =>
			`$${columnName(firstCol)}$${firstRow + 1}:$${columnName(lastCol)}$${lastRow + 1}`,
	);
	const parameters = new Uint8Array(16);
	const result = (formula: string): PresetRule => ({ formula, template, parameters });
	const compare = COMPARE[name];
	if (name !== 'containsText' && (text !== undefined || textMatch !== undefined)) refuse('invalid-rule');
	if (deviations !== undefined && !(compare?.length === 1)) refuse('invalid-rule');
	if ((compare || name === 'uniqueValues' || name === 'duplicateValues') && ranges.length > MAX_RANGES)
		refuse('rule-range-limit');
	if (compare) {
		if (deviations !== undefined) {
			if (!Number.isInteger(deviations) || deviations < 1 || deviations > 3) refuse('invalid-rule');
			parameters[0] = deviations;
			const list = areas.join(',');
			const sign = compare === '>' ? '' : '-';
			return result(`(${cell}-AVERAGE(${list}))${compare}=STDEVP(${list})*(${sign}${deviations})`);
		}
		const cells = areas.map((area) => `IF(ISERROR(${area}),"",IF(ISBLANK(${area}),"",${area}))`);
		return result(`${cell}${compare}AVERAGE(${cells.join(',')})`);
	}
	if (name === 'containsText') {
		const kind = TEXT_MATCHES.indexOf(textMatch ?? 'contains');
		if (typeof text !== 'string' || !text || text.length > 255 || text.includes('\u0000') || kind < 0)
			refuse('invalid-rule');
		parameters[0] = kind;
		const quoted = `"${text!.replace(/"/g, '""')}"`;
		return result(
			[
				`NOT(ISERROR(SEARCH(${quoted},${cell})))`,
				`ISERROR(SEARCH(${quoted},${cell}))`,
				`LEFT(${cell},LEN(${quoted}))=${quoted}`,
				`RIGHT(${cell},LEN(${quoted}))=${quoted}`,
			][kind]!,
		);
	}
	const period = PERIODS[name];
	if (period !== undefined) parameters[0] = period;
	const count = areas.map((area) => `COUNTIF(${area},${cell})`).join('+');
	const day = `FLOOR(${cell},1)`;
	const date = `ROUNDDOWN(${cell},0)`;
	const week = 'WEEKDAY(TODAY())';
	const month = (other: string): string =>
		`AND(MONTH(${cell})=MONTH(${other}),YEAR(${cell})=YEAR(${other}))`;
	const formulas: Partial<Record<XlsConditionPreset, string>> = {
		uniqueValues: `AND(${count}=1,NOT(ISBLANK(${cell})))`,
		duplicateValues: `AND(${count}>1,NOT(ISBLANK(${cell})))`,
		containsBlanks: `LEN(TRIM(${cell}))=0`,
		notContainsBlanks: `LEN(TRIM(${cell}))>0`,
		containsErrors: `ISERROR(${cell})`,
		notContainsErrors: `NOT(ISERROR(${cell}))`,
		today: `${day}=TODAY()`,
		yesterday: `${day}=TODAY()-1`,
		tomorrow: `${day}=TODAY()+1`,
		last7Days: `AND(TODAY()-${day}<=6,${day}<=TODAY())`,
		thisWeek: `AND(TODAY()-${date}<=${week}-1,${date}-TODAY()<=7-${week})`,
		lastWeek: `AND(TODAY()-${date}>=(${week}),TODAY()-${date}<(${week}+7))`,
		nextWeek: `AND(${date}-TODAY()>(7-${week}),${date}-TODAY()<(15-${week}))`,
		thisMonth: month('TODAY()'),
		// Excel itself stores `#VALUE!` for these two in a `.xls` file.
		lastMonth: month('(TODAY()-DAY(TODAY()))'),
		nextMonth: month('DATE(YEAR(TODAY()),MONTH(TODAY())+1,1)'),
	};
	return result(formulas[name]!);
}

/** Settings of a preset as the model shows them. */
export function readPreset(
	preset: XlsConditionPreset,
	parameters: Uint8Array,
	formula: string | undefined,
): Partial<XlsConditionalRule> {
	const value = (parameters[0] ?? 0) | ((parameters[1] ?? 0) << 8);
	if (COMPARE[preset]?.length === 1 && value > 0) return { preset, standardDeviations: value };
	if (preset !== 'containsText') return { preset };
	const textMatch = TEXT_MATCHES[value];
	const text = /"((?:[^"]|"")*)"/.exec(formula ?? '')?.[1]?.replace(/""/g, '"');
	return { preset, ...(textMatch ? { textMatch } : {}), ...(text ? { text } : {}) };
}
