import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseXls } from '../src/ole2-document.js';
import type { XlsRange } from '../src/legacy-excel-workbook-types.js';
import type { XlsDocument, XlsSheetNode } from '../src/xls-document.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (): XlsDocument =>
	parseXls(
		new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-editing.xls', import.meta.url))),
	);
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
		refuses(
			document,
			() => sheet.addConditionalFormat(at, [{ ...rule, style: { numFmt: '0' } }]),
			'number-format',
		);
		refuses(document, () => sheet.removeConditionalFormat(5), 'rule-not-found');
	});
});
