import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createXls, parseXls, readVbaProject, type XlsDocument } from '../src/index.js';
import { XlsDrawing } from '../src/legacy-excel-drawing.js';
import { joinList, listLayout, renumberLists } from '../src/legacy-excel-list-record.js';
import { visitFormulas } from '../src/legacy-excel-ptg-rewrite.js';
import { ByteWriter, parseXlsStream, rec } from '../src/legacy-excel-stream-model.js';
import { shapeId } from '../src/legacy-excel-drawing.js';
import { parseOle2 } from '../src/index.js';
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

const ops = (bytes: Uint8Array): number[] => {
	const { globals, substreams } = parseXlsStream(parseOle2(bytes).getStream('Workbook')!);
	return [globals, ...substreams.map((sheet) => sheet.records)].flat().map((record) => record.op);
};

/** Text that the workbook connections end with. */
const connections = (document: XlsDocument): string[] =>
	parseXlsStream(document.getStream('Workbook')!)
		.globals.filter((record) => record.op === 0x0876)
		.map((record) => Buffer.from(record.data.subarray(-40)).toString('latin1').match(/[\w ]+![\w ]+$/)![0]);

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
			'SUM(#REF!A1)',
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

	it('treats ranges over several sheets as Excel does', () => {
		const document = createXls({ sheets: ['Jan', 'Feb', 'Mar', 'Sum'] });
		document.defineName('Tot', 'Jan:Mar!$A$1');
		const formulas = ['SUM(Jan:Mar!A1)', 'SUM(Jan:Feb!A1)', 'SUM(Feb:Mar!A1)', 'SUM(Mar:Sum!A1)', 'SUM(Tot)'];
		for (const sheet of document.sheets) formulas.forEach((formula, row) => sheet.setFormula(row, 2, formula, 0));
		const result = (name: string, at: number) => {
			const open = parseXls(document.serialize());
			const copy = open.sheets.find((item) => item.name === name)!.copy(undefined, at);
			for (const sheet of open.sheets.filter((item) => item.index !== copy.index))
				expect(formulas.map((_, row) => sheet.cell(row, 2).formula)).toEqual(formulas);
			return [
				...formulas.slice(0, 4).map((formula, row) => (copy.cell(row, 2).formula === formula ? 'kept' : copy.cell(row, 2).formula)),
				open.workbook.names.find((item) => item.localSheet === copy.index)?.formula,
			];
		};
		const none = 'SUM(#REF!A1)';
		// The results of Excel 16 for the same workbook.
		expect(result('Feb', 2)).toEqual(['kept', none, none, 'kept', 'Jan:Mar!$A$1']);
		expect(result('Jan', 0)).toEqual([none, none, 'kept', 'kept', '#REF!$A$1']);
		expect(result('Mar', 3)).toEqual([none, 'kept', none, none, '#REF!$A$1']);
		expect(result('Sum', 4)).toEqual(['kept', 'kept', 'kept', none, undefined]);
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

	it('refuses invalid names and positions', () => {
		const document = load('xls/workbook-editing.xls');
		const before = document.serialize();
		expect(() => document.sheets[0]!.copy('Data')).toThrow('duplicate-sheet-name');
		expect(() => document.sheets[0]!.copy('a?')).toThrow('invalid-sheet-name');
		expect(() => document.sheets[0]!.copy('Ok', 9)).toThrow('invalid-sheet-position');
		expect(() => document.copySheet(9)).toThrow('sheet-not-found');
		expect(document.serialize()).toEqual(before);
		expect(document.sheets).toHaveLength(5);
	});

	it('copies lists, query tables and XML mappings', () => {
		const document = load('xls/workbook-tables.xls');
		const lists = (index: number) => document.workbook.sheets[index]!.lists;
		const looks = { filterButtons: true, style: { name: 'TableStyleMedium2', firstColumn: false, lastColumn: false, rowStripes: true, columnStripes: false } };
		expect(lists(0)).toEqual([
			{ id: 1, name: 'Items', range: { firstRow: 0, lastRow: 4, firstCol: 0, lastCol: 3 }, headerRow: true, totalRow: true, source: 'range', columns: ['Name', 'Quantity', 'Price', 'Sum'], ...looks, fields: [
				{ name: 'Name', total: 'none', filterButton: true },
				{ name: 'Quantity', total: 'none', filterButton: true, filter: { type: 'custom', criteria: [{ operator: '>', value: 1 }] } },
				{ name: 'Price', total: 'custom', filterButton: true },
				{ name: 'Sum', total: 'count', filterButton: true },
			] },
			{ id: 2, name: 'Second', range: expect.anything(), headerRow: true, totalRow: false, source: 'range', columns: ['Column1', 'Column2'], ...looks, fields: ['Column1', 'Column2'].map((name) => ({ name, total: 'none', filterButton: true })) },
		]);
		const copy = document.sheets[0]!.copy('Copy', 1);
		expect(lists(1)!.map((item) => [item.id, item.name, item.columns])).toEqual([
			[4, 'Items4', ['Name', 'Quantity', 'Price', 'Sum']],
			[5, 'Second5', ['Column1', 'Column2']],
		]);
		expect(copy.cell(1, 3).formula).toBe('Copy!$B2*Copy!$C2+Copy!$H$1');
		const again = copy.copy();
		expect(lists(again.index)!.map((item) => item.id)).toEqual([6, 7]);
		const query = document.sheets.find((item) => item.name === 'Import')!;
		query.copy('Import 2');
		query.name = 'Source';
		expect(document.workbook.sheets.map((item) => item.queryTables?.join())).toEqual([undefined, undefined, undefined, 'Import', 'Import', undefined, undefined]);
		expect(connections(document)).toEqual(['Source!Import']);
		const mapped = document.sheets.find((item) => item.name === 'Mapped')!.copy();
		expect(lists(mapped.index)).toMatchObject([{ id: 8, name: 'Rows8', source: 'xml', columns: ['Column1', 'Column2'] }]);
		reopen(document);
		query.remove();
		expect(connections(document)).toEqual([]);
		document.sheets[0]!.remove();
		reopen(document);
	});

	it('renumbers a list that is longer than a record', () => {
		const text = (value: string) => new ByteWriter().u16(value.length).u8(0).chars(value, false).done();
		const columns = 250;
		const list = new ByteWriter().u16(0x0872).bytes(new Uint8Array(10)).u16(5).u8(0).u32(0).u16(1).u32(0).u16(0);
		list.u16(0).u16(3).u16(0).u16(columns - 1); // range
		list.u32(0).u32(7).u32(1).u32(0).u32(columns + 1).u32(64).u32(0).u32(0x100000).bytes(new Uint8Array(32));
		list.bytes(text('Long')).u16(columns).bytes(text('7'));
		for (let column = 1; column <= columns; column++) {
			list.u32(column).bytes(new Uint8Array(12)).u32(0).u32(0xffffffff).u32(0x80).u32(0).u32(0xffffffff);
			list.bytes(text(`Column ${column}`)).bytes(text(`Column ${column}`));
			list.u16(7).u8(0x3a).u16(column).u16(1).u16(2); // Ref3d
		}
		const data = list.done();
		const records = [rec(0x0872, data.slice(0, 8224))];
		for (let at = 8224; at < data.length; at += 8212)
			records.push(rec(0x0875, new ByteWriter().u16(0x0875).bytes(new Uint8Array(10)).bytes(data.subarray(at, at + 8212)).done()));
		expect(records.length).toBeGreaterThan(2);
		renumberLists([{ kind: 0x10, records: records.map(({ op, data: own }) => rec(op, own.slice())) }], records, ['Long8']);
		const next = listLayout(joinList(records, 0))!;
		expect(next.list).toMatchObject({ id: 8, name: 'Long9' });
		expect(next.list.columns).toHaveLength(columns);
		let formulas = 0;
		expect(visitFormulas(records, ({ base, at }, view) => {
			expect(base).toBe(0x3a);
			expect(view.getUint16(at + 1, true)).toBe(++formulas);
			view.setUint16(at + 1, 9, true);
		})).toBe(true);
		expect(formulas).toBe(columns);
		visitFormulas(records, ({ at }, view) => expect(view.getUint16(at + 1, true)).toBe(9));
	});

	it('leaves custom views to the original sheets', () => {
		const document = load('xls/workbook-controls.xls');
		const views = () => ops(document.serialize()).filter((op) => op === 0x01aa).length;
		const before = views();
		expect(before).toBe(6);
		document.sheets[1]!.copy();
		expect(views()).toBe(before);
		document.sheets[1]!.remove();
		expect(views()).toBe(before - 2);
		reopen(document);
	});

	it('gives copies of sheets a module of their own in the VBA project', () => {
		const document = load('vba/excel-modules.xls');
		const modules = () => readVbaProject(document.serialize(), { storagePath: ['_VBA_PROJECT_CUR'] }).modules;
		const before = modules();
		expect(before.map((item) => item.name)).toEqual(['ThisWorkbook', 'Sheet1', 'Module1', 'Counter', 'UserForm1']);
		document.sheets[0]!.copy();
		const after = modules();
		expect(after.map((item) => item.name)).toEqual([...before.map((item) => item.name), 'Sheet2']);
		expect(after[5]!.source).toBe(before[1]!.source.replace('"Sheet1"', '"Sheet2"'));
		expect(after.slice(0, 5).map((item) => item.source)).toEqual(before.map((item) => item.source));
		document.sheets[0]!.remove();
		expect(modules().map((item) => item.name)).toEqual(['ThisWorkbook', 'Module1', 'Counter', 'UserForm1', 'Sheet2']);
		reopen(document);
		// A pivot table, a comment box with a pattern and a data table do not get in the way of the modules.
		const mixed = load('vba/excel-modules.xls');
		const [data] = mixed.sheets;
		data!.setCells([['K', 'V'], ['a', 1], ['b', 2]].flatMap((line, row) => line.map((value, col) => ({ row: row + 40, col: col + 20, value }))));
		data!.addPivotTable({ name: 'P', row: 50, col: 20, source: { sheet: data!.name, range: { firstRow: 40, lastRow: 42, firstCol: 20, lastCol: 21 } }, rows: ['K'], values: [{ field: 'V' }] });
		data!.setComment(60, 20, { text: 'Look', box: { pattern: 'trellis' } });
		const twin = data!.copy('Twin');
		data!.name = 'Input';
		expect(twin.snapshot.pivotTables).toMatchObject([{ name: 'P', source: { sheet: 'Input' } }]);
		expect(twin.comments.at(-1)).toMatchObject({ text: 'Look', pattern: 'trellis' });
		twin.refreshPivotTable('P');
		data!.remove();
		expect(mixed.sheets.at(-1)!.snapshot.pivotTables).toBeDefined();
		reopen(mixed);
		// ActiveX controls are members of the module.
		const form = load('xls/workbook-controls.xls');
		form.sheets[2]!.copy();
		const own = readVbaProject(form.serialize(), { storagePath: ['_VBA_PROJECT_CUR'] }).modules;
		expect(own.filter((item) => /VB_Control = "CheckX/.test(item.source))).toHaveLength(2);
	});
});
