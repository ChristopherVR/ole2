import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsRange } from '../src/legacy-excel-workbook-types.js';
import type { XlsConditionalRuleInput, XlsDocument, XlsSheetNode } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (name = 'workbook-editing.xls'): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/xls/${name}`, import.meta.url))));
const area = (firstRow: number, firstCol: number, lastRow = firstRow, lastCol = firstCol): XlsRange => ({
	firstRow,
	lastRow,
	firstCol,
	lastCol,
});
const EXTRAS = 3;

function reopen(document: XlsDocument): XlsSheetNode {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next.sheets[EXTRAS]!;
}

function refuses(document: XlsDocument, action: () => unknown, reason: string): void {
	const before = document.serialize();
	expect(action).toThrow(reason);
	expect(document.serialize()).toEqual(before);
	expect(document.dirty).toBe(false);
}

describe('XLS hyperlinks', () => {
	it.each([
		{ target: 'https://example.org/a b?x=1', location: 'top', tooltip: 'Tip 日本', display: 'Shown' },
		{ target: 'mailto:someone@example.com' },
		{ location: "'Lists'!A1" },
		{ target: '../../folder/file 日本.xls', location: 'Sheet1!B2' },
		{ target: 'C:\\data\\book.xls' },
		{ target: '\\\\server\\share\\book.xls' },
	])('writes %j', (link) => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const before = sheet.hyperlinks;
		sheet.setHyperlink(area(9, 1, 10, 2), link);
		const saved = reopen(document).hyperlinks;
		const target = link.target?.startsWith('../') ? '../../folder\\file 日本.xls' : link.target;
		expect(saved).toEqual([
			...before,
			{ range: area(9, 1, 10, 2), ...link, ...(target ? { target } : {}) },
		]);
	});

	it('replaces and removes links', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const before = sheet.hyperlinks;
		sheet.setHyperlink(area(0, 0), { target: 'https://example.net/' });
		expect(sheet.hyperlinks).toHaveLength(before.length);
		expect(sheet.hyperlinks.at(-1)).toEqual({ range: area(0, 0), target: 'https://example.net/' });
		sheet.removeHyperlink(2, 1);
		expect(reopen(document).hyperlinks.map((link) => link.range.firstRow)).toEqual([3, 4, 0]);
		for (const row of [0, 3, 4]) sheet.removeHyperlink(row, 0);
		expect(reopen(document).hyperlinks).toEqual([]);
		const clean = load();
		refuses(clean, () => clean.sheets[EXTRAS]!.removeHyperlink(50, 50), 'hyperlink-not-found');
		refuses(clean, () => clean.sheets[EXTRAS]!.setHyperlink(area(0, 0), {}), 'invalid-hyperlink');
	});
});

describe('XLS data validation', () => {
	it('reads the rules Excel saved', () => {
		const rules = load().sheets[EXTRAS]!.dataValidations;
		expect(rules).toHaveLength(4);
		expect(rules[0]).toMatchObject({
			ranges: [area(0, 3, 4, 3)],
			type: 'list',
			formula1: 'Colours',
			showDropDown: true,
			errorTitle: 'Bad',
			error: 'Pick a colour',
			promptTitle: 'Colour',
			prompt: 'Choose',
		});
		expect(rules[1]).toMatchObject({ formula1: '"a,b,c"', errorStyle: 'warning' });
		expect(rules[2]).toMatchObject({
			ranges: [area(0, 4, 4, 4), area(7, 4)],
			type: 'whole',
			operator: 'between',
			formula1: '1',
			formula2: 'A9+10',
			allowBlank: false,
			errorStyle: 'information',
		});
		expect(rules[3]).toMatchObject({ type: 'custom', formula1: 'LEN(F1)<5' });
	});

	it('writes every rule it read again without a difference', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const rules = structuredClone(sheet.dataValidations) as never[];
		rules.forEach((rule: { ranges: XlsRange[] }, index) =>
			sheet.replaceDataValidation(index, rule.ranges, rule as never),
		);
		expect(reopen(document).dataValidations).toEqual(rules);
		// Only the unused fields, which Excel leaves uninitialised, may differ.
		expect(document.serialize()).toHaveLength(load().serialize().length);
	});

	it('adds and removes rules, also on a sheet without any', () => {
		const document = load();
		for (const index of [0, EXTRAS]) {
			const sheet = document.sheets[index]!;
			const count = sheet.dataValidations.length;
			sheet.addDataValidation([area(20, 1, 25, 1), area(18, 3)], {
				type: 'decimal',
				operator: 'greaterThan',
				formula1: '$A$1+A21',
				prompt: 'Größer 日本',
			});
			sheet.addDataValidation([area(30, 1)], { type: 'list', formula1: '"ja,nein"' });
			sheet.addDataValidation([area(31, 1)], { type: 'list', formula1: '$A$1:$A$4', showDropDown: false });
			expect(sheet.dataValidations.slice(count)).toMatchObject([
				{ formula1: '$A$1+A21', operator: 'greaterThan', prompt: 'Größer 日本' },
				{ formula1: '"ja,nein"', showDropDown: true },
				{ formula1: '$A$1:$A$4', showDropDown: false },
			]);
			reopen(document);
			while (sheet.dataValidations.length) sheet.removeDataValidation(0);
			reopen(document);
		}
	});

	it('refuses invalid rules', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const at = [area(40, 1)];
		refuses(document, () => sheet.addDataValidation(at, { type: 'whole' }), 'invalid-rule');
		refuses(
			document,
			() => sheet.addDataValidation(at, { type: 'whole', formula1: '1' }),
			'invalid-rule',
		);
		refuses(
			document,
			() => sheet.addDataValidation(at, { type: 'custom', formula1: 'Lists!A1>1' }),
			'formula',
		);
		refuses(
			document,
			() => sheet.addDataValidation(at, { type: 'any', prompt: 'x'.repeat(256) }),
			'invalid-rule-text',
		);
		refuses(document, () => sheet.addDataValidation([], { type: 'any' }), 'invalid-range');
		refuses(
			document,
			() => sheet.addDataValidation([area(2, 3, 9, 9)], { type: 'any' }),
			'validation-overlap',
		);
		refuses(document, () => sheet.removeDataValidation(9), 'rule-not-found');
	});
});

describe('XLS conditional formats', () => {
	it('reads the rules Excel saved', () => {
		const [cells, formula] = load().sheets[EXTRAS]!.conditionalFormats;
		expect(cells).toMatchObject({
			ranges: [area(0, 7, 4, 7)],
			rules: [
				{
					type: 'cellIs',
					operator: 'greaterThan',
					formula1: '3',
					priority: 1,
					style: {
						font: { bold: true, color: { rgb: 'FF0000' } },
						fill: { pattern: 'solid', fg: { rgb: 'FFFF00' } },
					},
				},
				{ operator: 'between', formula1: '1', formula2: '2', style: { font: { italic: true } } },
			],
		});
		expect(formula).toMatchObject({
			rules: [{ type: 'expression', formula1: 'H1=$H$2', style: { fill: { fg: { rgb: '00B050' } } } }],
		});
	});

	it('adds and removes groups', () => {
		const document = load();
		for (const index of [0, EXTRAS]) {
			const sheet = document.sheets[index]!;
			const before = sheet.conditionalFormats;
			sheet.addConditionalFormat(
				[area(5, 2, 8, 3), area(1, 9)],
				[
					{
						type: 'cellIs',
						operator: 'notBetween',
						formula1: '$A$1',
						formula2: 'A6',
						style: {
							font: { bold: true, underline: 'single', strike: true, color: { rgb: '123456' } },
							fill: { pattern: 'solid', fg: { rgb: 'ABCDEF' } },
							border: { left: { style: 'thin', color: { rgb: 'FF0000' } }, top: null },
						},
						stopIfTrue: false,
					},
					{
						type: 'expression',
						formula1: 'AND(C6>1,LEN(C6)<4)',
						style: { fill: { pattern: 'gray125', fg: { rgb: 'FF0000' }, bg: { rgb: 'FFFFFF' } } },
					},
				],
			);
			const added = sheet.conditionalFormats.at(-1)!;
			expect(sheet.conditionalFormats.slice(0, -1)).toEqual(before);
			expect(added.ranges).toEqual([area(5, 2, 8, 3), area(1, 9)]);
			expect(added.rules).toMatchObject([
				{
					operator: 'notBetween',
					formula1: '$A$1',
					formula2: 'A6',
					stopIfTrue: false,
					priority: index ? 4 : 1,
					style: {
						font: { bold: true, underline: 'single', strike: true, color: { rgb: '123456' } },
						fill: { pattern: 'solid', fg: { rgb: 'ABCDEF' } },
						border: { left: { style: 'thin', color: { rgb: 'FF0000' } }, top: null },
					},
				},
				{
					formula1: 'AND(C6>1,LEN(C6)<4)',
					stopIfTrue: true,
					style: { fill: { pattern: 'gray125', fg: { rgb: 'FF0000' }, bg: { rgb: 'FFFFFF' } } },
				},
			]);
			reopen(document);
			while (sheet.conditionalFormats.length) sheet.removeConditionalFormat(0);
			reopen(document);
		}
	});

	it('reads colour scales, data bars, icon sets, top rules and number formats', () => {
		const rules = load('workbook-conditions.xls').sheets[0]!.conditionalFormats.map(({ rules }) => rules);
		expect(rules.map((list) => list.length)).toEqual([...new Array<number>(12).fill(1), 2]);
		expect(rules.map((list) => list.at(-1))).toMatchObject([
			{
				type: 'colorScale',
				colorScale: [
					{ at: { type: 'min' }, color: { rgb: 'FF7128' } },
					{ at: { type: 'max' }, color: { rgb: 'FFEF9C' } },
				],
			},
			{
				colorScale: [
					{ at: { type: 'number', value: 2 }, color: { rgb: 'FF0000' } },
					{ at: { type: 'percentile', value: 40 }, color: { theme: 4 } },
					{ at: { type: 'formula', formula: 'Rules!$A$1*2' } },
				],
			},
			{
				type: 'dataBar',
				dataBar: {
					color: { rgb: '996633' },
					min: { type: 'min' },
					max: { type: 'max' },
					showValue: true,
					minLength: 0,
					maxLength: 100,
				},
			},
			{
				dataBar: {
					min: { type: 'number', value: 3 },
					max: { type: 'percent', value: 90 },
					showValue: false,
					minLength: 5,
					maxLength: 80,
				},
			},
			{
				type: 'iconSet',
				iconSet: {
					icons: '3TrafficLights1',
					showValue: true,
					reverse: false,
					thresholds: [
						{ at: { type: 'percent', value: 33 }, orEqual: true },
						{ at: { type: 'percent', value: 67 }, orEqual: true },
					],
				},
			},
			{
				iconSet: {
					icons: '5Quarters',
					showValue: false,
					reverse: true,
					thresholds: [{ at: { type: 'number', value: 3 }, orEqual: false }, {}, {}, {}],
				},
			},
			{ type: 'top10', top10: { rank: 3, percent: false, bottom: false }, style: { fill: {} } },
			{ type: 'top10', top10: { rank: 20, percent: true, bottom: true } },
			{ type: 'expression', preset: 'aboveAverage' },
			{ type: 'expression', preset: 'duplicateValues' },
			{ type: 'cellIs', style: { numFmt: expect.stringMatching(/^"x".*0\.000$/), font: { bold: true } } },
			{ type: 'cellIs', style: { numFmt: '0.00%' } },
			{ type: 'colorScale' },
		]);
	});

	it('writes rules under the names Excel shows', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const at = [area(40, 1, 49), area(52, 1, 53)];
		const presets = [
			'uniqueValues',
			'duplicateValues',
			'containsBlanks',
			'notContainsBlanks',
			'containsErrors',
			'notContainsErrors',
			'today',
			'tomorrow',
			'yesterday',
			'last7Days',
			'lastMonth',
			'nextMonth',
			'thisWeek',
			'nextWeek',
			'lastWeek',
			'thisMonth',
			'aboveAverage',
			'belowAverage',
			'aboveOrEqualAverage',
			'belowOrEqualAverage',
		] as const;
		const rules = [
			...presets.map((preset) => ({ preset })),
			{ preset: 'aboveAverage' as const, standardDeviations: 1 },
			{ preset: 'belowAverage' as const, standardDeviations: 3 },
			...(['contains', 'notContains', 'beginsWith', 'endsWith'] as const).map((textMatch) => ({
				preset: 'containsText' as const,
				text: 'a"b',
				textMatch,
			})),
		];
		const before = sheet.conditionalFormats.length;
		for (const rule of rules) {
			sheet.addConditionalFormat(at, [{ type: 'expression', ...rule, style: { font: { bold: true } } }]);
			// A number format needs the record of Excel 2007.
			sheet.addConditionalFormat(at, [{ type: 'expression', ...rule, style: { numFmt: '0.0' } }]);
		}
		const saved = reopen(document).conditionalFormats.slice(before);
		expect(saved.map((format) => format.rules[0])).toMatchObject(rules.flatMap((rule) => [rule, rule]));
		expect(saved[2]!.rules[0]!.formula1).toBe(
			'AND(COUNTIF($B$41:$B$50,B41)+COUNTIF($B$53:$B$54,B41)>1,NOT(ISBLANK(B41)))',
		);
		const rule = { type: 'expression', style: {} } as const;
		const fresh = load();
		for (const input of [
			{ ...rule, preset: 'nope' as never },
			{ ...rule, preset: 'aboveAverage', standardDeviations: 4 },
			{ ...rule, preset: 'aboveOrEqualAverage', standardDeviations: 1 },
			{ ...rule, preset: 'containsText' },
			{ ...rule, preset: 'today', text: 'x' },
			{ ...rule, formula1: 'TRUE', textMatch: 'contains' },
			{ type: 'cellIs', preset: 'today', formula1: '1' },
		] as const)
			refuses(fresh, () => fresh.sheets[EXTRAS]!.addConditionalFormat(at, [input]), 'invalid-rule');
	});

	it('takes newer functions and the name of its own sheet in rules', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const other = document.sheets[0]!.name;
		const own = `'${sheet.name.replace(/'/g, "''")}'!`;
		sheet.addConditionalFormat([area(40, 1, 49)], [
			{ type: 'expression', formula1: `IFERROR(${own}B41,0)>3`, style: {} },
		]);
		expect(reopen(document).conditionalFormats.at(-1)!.rules[0]!.formula1).toBe('IFERROR(B41,0)>3');
		// Functions of the Analysis ToolPak, with the tokens Excel writes for them.
		sheet.addConditionalFormat([area(60, 1, 61)], [{ type: 'expression', formula1: 'EDATE($A$1,1)>1', style: {} }]);
		sheet.addDataValidation([area(60, 1, 61)], { type: 'custom', formula1: 'NETWORKDAYS($A$1,$B$1)>1' });
		const next = reopen(document);
		expect(next.conditionalFormats.at(-1)!.rules[0]!.formula1).toBe('EDATE($A$1,1)>1');
		expect(next.dataValidations.at(-1)!.formula1).toBe('NETWORKDAYS($A$1,$B$1)>1');
		const fresh = load();
		// Excel refuses the operators and drops a rule with a reference to another sheet when it saves.
		for (const formula1 of [`'${other}'!A1>0`, 'SUM((A1,B1))>1', 'SUM(A1:B2 B1:C2)>1', 'SUM(A1:INDEX(A1:A9,3))>1'])
			refuses(
				fresh,
				() => fresh.sheets[EXTRAS]!.addConditionalFormat([area(40, 1)], [{ type: 'expression', formula1, style: {} }]),
				'formula-not-supported-here',
			);
	});

	it('writes what it reads of them', () => {
		const document = load('workbook-conditions.xls');
		const sheet = document.sheets[0]!;
		const groups = sheet.conditionalFormats;
		const plain = (list: typeof groups) =>
			list.map(({ rules }) =>
				rules.map(({ priority, preset, formula1, ...rule }) => ({
					...rule,
					...(rule.type === 'top10' ? {} : { formula1 }),
				})),
			);
		for (const { ranges, rules } of groups)
			sheet.addConditionalFormat(
				ranges,
				rules.map(({ priority, preset, ...rule }) => {
					const { formula1, ...rest } = rule;
					const text = JSON.stringify(rule.type === 'top10' ? rest : rule);
					return JSON.parse(text.replaceAll('Rules!', '')) as XlsConditionalRuleInput;
				}),
			);
		const added = sheet.conditionalFormats.slice(groups.length);
		const own = JSON.stringify(plain(groups)).replaceAll('Rules!', '');
		// A colour that the palette holds is read with its index.
		const text = JSON.stringify(plain(added)).replace(/"index":\d+,"rgb"/g, '"rgb"');
		expect(text).toBe(own.replace(/"index":\d+,"rgb"/g, '"rgb"'));
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(parseXls(bytes).workbook).toEqual(document.workbook);
		while (sheet.conditionalFormats.length) sheet.removeConditionalFormat(0);
		document.serialize();
	});

	it('runs the example of the Excel guide', () => {
		const document = load();
		const sheet = document.sheets[0]!;
		sheet.addConditionalFormat(
			[{ firstRow: 0, lastRow: 9, firstCol: 2, lastCol: 2 }],
			[
				{
					type: 'colorScale',
					colorScale: [
						{ at: { type: 'min' }, color: { rgb: 'F8696B' } },
						{ at: { type: 'percentile', value: 50 }, color: { rgb: 'FFEB84' } },
						{ at: { type: 'max' }, color: { rgb: '63BE7B' } },
					],
				},
				{ type: 'dataBar', dataBar: { color: { rgb: '638EC6' }, max: { type: 'number', value: 100 } } },
				{ type: 'iconSet', iconSet: { icons: '3TrafficLights1', reverse: true } },
			],
		);
		expect(sheet.conditionalFormats.at(-1)!.rules[2]!.iconSet!.thresholds).toHaveLength(2);
		sheet.addConditionalFormat([{ firstRow: 0, lastRow: 9, firstCol: 3, lastCol: 3 }], [
			{ type: 'expression', preset: 'aboveAverage', standardDeviations: 1, style: { font: { bold: true } } },
			{ type: 'expression', preset: 'containsText', text: 'late', textMatch: 'beginsWith', style: { font: { strike: true } } },
			{ type: 'expression', preset: 'lastMonth', style: { font: { italic: true } } },
		]);
		expect(sheet.conditionalFormats.at(-1)!.rules).toHaveLength(3);
		reopen(document);
	});

	it('refuses invalid rules', () => {
		const document = load();
		const sheet = document.sheets[EXTRAS]!;
		const at = [area(40, 1)];
		const rule = { type: 'expression', formula1: 'TRUE', style: {} } as const;
		refuses(document, () => sheet.addConditionalFormat(at, []), 'rule-count');
		refuses(document, () => sheet.addConditionalFormat(at, [rule, rule, rule, rule]), 'rule-count');
		refuses(
			document,
			() => sheet.addConditionalFormat(at, [{ ...rule, formula1: 'NOPE(' }]),
			'formula',
		);
		const between = { type: 'cellIs', operator: 'between', formula1: '1', style: { numFmt: '0.0' } } as const;
		refuses(
			document,
			() => sheet.addConditionalFormat(at, [{ ...between, formula2: 'B42' }]),
			'relative-second-formula-with-number-format',
		);
		const low = { at: { type: 'min' }, color: { rgb: 'FFFFFF' } } as const;
		for (const [invalid, reason] of [
			[{ type: 'colorScale', colorScale: [low] }, 'invalid-rule'],
			[{ type: 'colorScale', colorScale: [low, low] }, 'invalid-rule'],
			[{ type: 'colorScale' }, 'invalid-rule'],
			[
				{
					type: 'colorScale',
					colorScale: [low, { at: { type: 'formula', formula: 'A1' }, color: { index: 10 } }],
				},
				'relative-reference-in-rule-value',
			],
			[{ type: 'dataBar', dataBar: { color: { index: 10 }, minLength: 50, maxLength: 40 } }, 'invalid-rule'],
			[{ type: 'dataBar', dataBar: { color: { index: 10 } }, style: {} }, 'rule-type-without-style'],
			[{ type: 'iconSet', iconSet: { icons: '4Rating', thresholds: [] } }, 'invalid-rule'],
			[{ type: 'top10', top10: { rank: 101, percent: true } }, 'invalid-rule'],
			[{ type: 'top10', top10: { rank: 1 }, formula1: '1' }, 'invalid-rule'],
		] as const)
			refuses(document, () => sheet.addConditionalFormat(at, [invalid as XlsConditionalRuleInput]), reason);
		refuses(document, () => sheet.removeConditionalFormat(5), 'rule-not-found');
	});
});
