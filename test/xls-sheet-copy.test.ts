import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, type XlsDocument } from '../src/index.js';
import { XlsDrawing } from '../src/legacy-excel-drawing.js';
import { parseXlsStream } from '../src/legacy-excel-stream-model.js';
import { shapeId } from '../src/legacy-excel-drawing.js';
import { checkXlsPointers } from './helpers/xls-pointers.js';

const load = (path: string): XlsDocument =>
	parseXls(new Uint8Array(readFileSync(new URL(`./fixtures/${path}`, import.meta.url))));
const names = (document: XlsDocument): string[] => document.sheets.map((sheet) => sheet.name);

function reopen(document: XlsDocument): XlsDocument {
	const bytes = document.serialize();
	checkXlsPointers(bytes);
	const next = parseXls(bytes);
	expect(next.workbook).toEqual(document.workbook);
	return next;
}

/** Shape ids of every sheet drawing; all must differ. */
function shapeIds(document: XlsDocument): number[] {
	const stream = parseXlsStream(document.getStream('Workbook')!);
	return stream.substreams.flatMap(({ records }) =>
		new XlsDrawing(records).shapes().map((shape) => shapeId(shape.node)),
	);
}

describe('XLS sheet copy', () => {
	it('points references and names of the copy at the copy', () => {
		const document = createXls({ sheets: ['Src', 'Other'] });
		const [source, other] = document.sheets;
		for (let row = 0; row < 3; row++) source!.setCell(row, 0, row + 1);
		document.defineName('Glob', 'Src!$A$1:$A$3');
		document.defineName('Nested', 'SUM(Glob)');
		document.defineName('Elsewhere', 'Other!$A$1');
		document.defineName('Local', 'Src!$A$2', { sheet: 0 });
		const formulas = ['Src!A1', 'Other!A1', 'A1+1', 'SUM(Glob)', 'Local', 'Nested', 'Elsewhere', 'SUM(Src:Other!A1)', 'Local+Src!A2'];
		formulas.forEach((formula, row) => source!.setFormula(row, 2, formula, row));
		other!.setFormula(0, 1, 'Src!A1+Glob', 7);
		const copy = source!.copy();
		expect([copy.name, copy.index]).toEqual(['Src (2)', 1]);
		expect(source!.index).toBe(0);
		const saved = reopen(document);
		expect(names(saved)).toEqual(['Src', 'Src (2)', 'Other']);
		expect(formulas.map((_, row) => saved.sheets[1]!.cell(row, 2).formula)).toEqual([
			"'Src (2)'!A1",
			'Other!A1',
			'A1+1',
			'SUM(Glob)',
			'Local',
			'Nested',
			'Elsewhere',
			'SUM(Src:Other!A1)',
			"Local+'Src (2)'!A2",
		]);
		expect(formulas.map((_, row) => saved.sheets[0]!.cell(row, 2).formula)).toEqual(formulas);
		expect(saved.sheets[2]!.cell(0, 1).formula).toBe('Src!A1+Glob');
		expect(saved.workbook.names.filter((name) => name.localSheet === 1)).toMatchObject([
			{ name: 'Local', formula: "'Src (2)'!$A$2" },
			{ name: 'Glob', formula: "'Src (2)'!$A$1:$A$3" },
			{ name: 'Nested', formula: 'SUM(Glob)' },
		]);
		copy.setCell(0, 0, 99);
		expect(source!.cell(0, 0).value).toBe(1);
		expect(source!.copy().name).toBe('Src (3)');
	});

	it('copies every kind of sheet content of an Excel file', () => {
		const document = load('xls/workbook-editing.xls');
		for (const sheet of [...document.sheets]) sheet.copy();
		const saved = reopen(document);
		expect(names(saved)).toEqual(
			['Formulas', 'Lists', 'Data', 'Extras', 'Pivot'].flatMap((name) => [name, `${name} (2)`]),
		);
		const [formulas, formulasCopy, , , , , extras, extrasCopy] = saved.workbook.sheets;
		expect(formulasCopy!.cells).toEqual(formulas!.cells);
		for (const key of ['merges', 'comments', 'hyperlinks', 'dataValidations', 'conditionalFormats', 'columns', 'rows'] as const)
			expect(extrasCopy![key]).toEqual(extras![key]);
		const ids = shapeIds(saved);
		expect(new Set(ids).size).toBe(ids.length);
		// The copies stay editable.
		document.sheets[7]!.setComment(0, 2, { text: 'changed' });
		document.sheets[7]!.removeComment(1, 2);
		expect(document.sheets[6]!.comments.map((item) => item.text)).toEqual(['First note', 'Second\nnote 日本']);
	});

	it('copies pictures, charts and chart sheets', () => {
		const document = load('xls/workbook-objects.xls');
		const sheet = (name: string) => document.sheets.find((item) => item.name === name)!;
		sheet('Chart sheet').copy('Second chart', 0);
		sheet('Charts').copy();
		const copy = sheet('Pictures').copy('Album', document.sheets.length);
		expect(copy.pictures.map((item) => item.snapshot)).toEqual(
			sheet('Pictures').pictures.map((item) => item.snapshot),
		);
		sheet('Pictures').pictures[0]!.remove();
		expect(copy.pictures[0]!.data).toHaveLength(266);
		expect(names(document)[0]).toBe('Second chart');
		expect(document.sheets[0]!.kind).toBe('chart');
		const ids = shapeIds(reopen(document));
		expect(new Set(ids).size).toBe(ids.length);
	});

	it('refuses invalid names and positions and sheets of a VBA project', () => {
		const document = load('xls/workbook-editing.xls');
		const before = document.serialize();
		expect(() => document.sheets[0]!.copy('Data')).toThrow('duplicate-sheet-name');
		expect(() => document.sheets[0]!.copy('a?')).toThrow('invalid-sheet-name');
		expect(() => document.sheets[0]!.copy('Ok', 9)).toThrow('invalid-sheet-position');
		expect(() => document.copySheet(9)).toThrow('sheet-not-found');
		expect(document.serialize()).toEqual(before);
		expect(document.sheets).toHaveLength(5);
		const macros = load('vba/excel-modules.xls');
		expect(() => macros.sheets[0]!.copy()).toThrow('vba-project');
	});
});
