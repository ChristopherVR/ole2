import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument, type XlsProtectedAction, type XlsSheetNode } from '../src/index.js';
import { bmpImage } from './helpers/images.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

/** Changes that Excel 16 was asked to make on a protected sheet, one permission at a time. */
const CHANGES: Record<string, (sheet: XlsSheetNode, document: XlsDocument) => void> = {
	lockedValue: (sheet) => { sheet.cell(1, 0).value = 'z'; },
	newLockedValue: (sheet) => sheet.setCells([{ row: 9, col: 9, value: 1 }]),
	freeValue: (sheet) => { sheet.cell(4, 2).value = 'z'; },
	freeFormula: (sheet) => sheet.setFormula(4, 2, '1+1'),
	clearFree: (sheet) => { sheet.cell(4, 2).value = null; },
	lockedFormat: (sheet) => sheet.cell(1, 0).setStyle({ font: { bold: true } }),
	freeFormat: (sheet) => sheet.cell(4, 2).setStyle({ font: { bold: true } }),
	unlock: (sheet) => sheet.cell(1, 0).setStyle({ locked: false }),
	columnWidth: (sheet) => sheet.setColumns(2, 2, { width: 20 }),
	rowHeight: (sheet) => sheet.setRow(4, { height: 30 }),
	merge: (sheet) => sheet.mergeCells({ firstRow: 4, lastRow: 5, firstCol: 3, lastCol: 3 }),
	linkFree: (sheet) => sheet.setHyperlink({ firstRow: 4, lastRow: 4, firstCol: 2, lastCol: 2 }, { target: 'http://a.example/' }),
	linkLocked: (sheet) => sheet.setHyperlink({ firstRow: 2, lastRow: 2, firstCol: 0, lastCol: 0 }, { target: 'http://a.example/' }),
	comment: (sheet) => sheet.setComment(4, 2, { text: 'n' }),
	picture: (sheet) => { sheet.insertPicture(bmpImage(2, 2), { row: 1, col: 5 }); },
	moveLocked: (sheet) => sheet.shapes[0]!.place({ offsetX: 5 }),
	addList: (sheet) => { sheet.addList({ range: { firstRow: 0, lastRow: 2, firstCol: 6, lastCol: 7 } }); },
	rename: (sheet) => { sheet.name = 'Renamed'; },
	copy: (sheet) => { sheet.copy(); },
	remove: (sheet) => sheet.remove(),
	name: (_, document) => document.defineName('Total', 'Data!$A$1'),
	calculate: (_, document) => { document.recalculate(); },
};
const ALWAYS = ['freeValue', 'freeFormula', 'clearFree', 'rename', 'copy', 'remove', 'name', 'calculate'];

function sample(allow?: readonly XlsProtectedAction[]): XlsDocument {
	const document = createXls({ sheets: ['Data', 'Other'] });
	const sheet = document.sheets[0]!;
	sheet.setCells([{ row: 0, col: 0, value: 'Head' }, { row: 1, col: 0, value: 'x' }, { row: 2, col: 0, value: 'y' }, { row: 4, col: 2, value: 'free' }, { row: 4, col: 3, value: 1 }, { row: 5, col: 3, value: 1 }]);
	for (const [row, col] of [[4, 2], [4, 3], [5, 3]] as const) sheet.cell(row, col).setStyle({ locked: false });
	sheet.cell(5, 3).value = null;
	sheet.insertShape('textBox', { row: 8, col: 1, width: 40, height: 40 });
	if (allow) sheet.protect({ allow });
	document.enforceProtection = true;
	return document;
}
function possible(allow?: readonly XlsProtectedAction[]): string[] {
	const before = sample(allow).serialize();
	return Object.entries(CHANGES).flatMap(([name, change]) => {
		const document = parseXls(before);
		document.enforceProtection = true;
		try {
			change(document.sheets[0]!, document);
			return [name];
		} catch (error) {
			expect((error as Error).message, name).toContain('sheet-is-protected');
			expect(document.serialize()).toEqual(before);
			return [];
		}
	});
}

describe('XLS protection', () => {
	it('reads what Excel stores', () => {
		const document = parseXls(new Uint8Array(readFileSync(new URL('./fixtures/xls/workbook-protection.xls', import.meta.url))));
		expect(document.workbook.structureLocked).toBe(true);
		const cell = { firstRow: 1, lastRow: 1, firstCol: 0, lastCol: 1 };
		expect(document.sheets.map((sheet) => sheet.protection)).toEqual([
			{ passwordHash: 'CC1A', allowed: ['formatCells', 'formatRows', 'insertHyperlinks', 'selectLockedCells', 'sort', 'filter', 'selectUnlockedCells'] },
			{
				allowed: ['selectUnlockedCells'],
				ranges: [{ name: 'Open', ranges: [cell] }, { name: 'With password', ranges: [{ firstRow: 2, lastRow: 2, firstCol: 0, lastCol: 0 }], passwordHash: 'CF75' }],
			},
			{ allowed: ['editObjects', 'editScenarios', 'selectLockedCells', 'selectUnlockedCells'] },
		]);
	});

	it.each<[XlsProtectedAction, string[]]>([
		['selectLockedCells', []],
		['editObjects', ['comment', 'picture', 'moveLocked']],
		['formatCells', ['lockedFormat', 'freeFormat']],
		['formatColumns', ['columnWidth']],
		['formatRows', ['rowHeight']],
		['insertHyperlinks', ['linkFree']],
		['pivotTables', []],
	])('with only %s allows what Excel allows', (action, more) => {
		expect(possible([action]).sort()).toEqual([...ALWAYS, ...more].sort());
	});

	it('changes nothing on sheets without protection, or without the option', () => {
		expect(possible()).toEqual(Object.keys(CHANGES));
		const document = sample([]);
		document.enforceProtection = false;
		document.sheets[0]!.cell(1, 0).value = 'z';
		expect(document.sheets[0]!.cell(1, 0).value).toBe('z');
	});

	it('lets a filter that is there be used', () => {
		for (const allow of [['filter'], []] as XlsProtectedAction[][]) {
			const document = sample();
			const sheet = document.sheets[0]!;
			const range = { firstRow: 0, lastRow: 2, firstCol: 0, lastCol: 0 };
			sheet.setAutoFilter(range, {});
			sheet.protect({ allow });
			const use = () => sheet.setAutoFilter(range, { filters: { 0: { type: 'values', values: ['x'] } } });
			if (allow.length) use();
			else expect(use).toThrow('sheet-is-protected');
			expect(document.workbook.sheets[0]!.rows.some((row) => row.hidden)).toBe(allow.length > 0);
		}
	});

	it('writes and removes protection', () => {
		const document = sample();
		const sheet = document.sheets[0]!;
		const area = { firstRow: 1, lastRow: 1, firstCol: 0, lastCol: 1 };
		sheet.protect({ password: 'abc', allow: ['formatCells', 'filter'], ranges: [{ name: 'Open', ranges: [area] }, { name: 'With password', ranges: [{ ...area, firstRow: 2, lastRow: 2 }], password: 'pw' }] });
		// The hashes that Excel stores for these passwords.
		expect(sheet.protection).toEqual({
			passwordHash: 'CC1A', allowed: ['formatCells', 'filter'],
			ranges: [{ name: 'Open', ranges: [area] }, { name: 'With password', ranges: [{ ...area, firstRow: 2, lastRow: 2 }], passwordHash: 'CF75' }],
		});
		sheet.cell(1, 0).value = 'open';
		expect(() => { sheet.cell(2, 0).value = 'closed'; }).toThrow('sheet-is-protected');
		expect(() => sheet.unlockRange('With password', 'no')).toThrow('wrong-password');
		sheet.unlockRange('With password', 'pw');
		sheet.cell(2, 0).value = 'opened';
		expect(() => sheet.unprotect()).toThrow('wrong-password');
		expect(() => sheet.protect({}, { password: 'x' })).toThrow('wrong-password');
		const bytes = document.serialize();
		checkXlsPointers(bytes);
		expect(parseXls(bytes).workbook).toEqual(document.workbook);
		sheet.unprotect('abc');
		expect(sheet.protection).toBeUndefined();
		sheet.cell(0, 0).value = 'free';
		expect(() => sheet.protect({ password: 'п' })).toThrow('invalid-password');
	});

	it('protects the order of the sheets', () => {
		const document = sample();
		document.protectStructure('st');
		expect(document.workbook.structureLocked).toBe(true);
		for (const name of ['rename', 'copy', 'remove'])
			expect(() => CHANGES[name]!(document.sheets[0]!, document), name).toThrow('structure-is-protected');
		expect(() => document.addSheet('New')).toThrow('structure-is-protected');
		document.sheets[0]!.cell(1, 0).value = 'z';
		expect(() => document.unprotectStructure('x')).toThrow('wrong-password');
		document.unprotectStructure('st');
		document.sheets[0]!.name = 'Renamed';
		expect(parseXls(document.serialize()).workbook.structureLocked).toBe(false);
	});
});
