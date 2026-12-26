import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { viewOf } from '../src/legacy-excel-stream-model.js';
import { parseXls } from '../src/ole2-document.js';
import { listCompoundFile } from '../src/ole2-tree-write.js';
import type { XlsDocument } from '../src/xls-document.js';

const folder = new URL('./fixtures/xls/', import.meta.url);
const open = (name: string): XlsDocument => parseXls(new Uint8Array(readFileSync(new URL(`${name}.xls`, folder))));
const fixtures = (): string[] =>
	readdirSync(folder)
		.filter((name) => /^workbook-(?!encrypted).*\.xls$/.test(name))
		.map((name) => name.slice(0, -4));
/** The workbook in the older format, read again and upgraded. */
function roundTrip(document: XlsDocument): XlsDocument {
	const old = parseXls(document.toBiff5().bytes);
	expect(old.workbook.biffVersion).toBe(5);
	old.upgradeToBiff8();
	return old;
}
const parts = (document: XlsDocument): string[] =>
	document.toBiff5().lost.map(({ part, count, sheet }) => `${sheet ?? '*'} ${part} ${count}`);

/** Types and sizes of the records of the workbook stream. */
function records(bytes: Uint8Array): { op: number; data: Uint8Array }[] {
	const stream = listCompoundFile(bytes).nodes.find(({ path }) => path[0] === 'Book')!.data!;
	const view = viewOf(stream);
	const out = [];
	for (let at = 0; at + 4 <= stream.length; ) {
		const size = view.getUint16(at + 2, true);
		out.push({ op: view.getUint16(at, true), data: stream.subarray(at + 4, at + 4 + size) });
		at += 4 + size;
	}
	return out;
}

describe('saving as an Excel 5.0/95 workbook', () => {
	it('keeps cells, formulas, names, notes and layout, and leaves the document as it was', () => {
		const document = open('workbook-biff5-source');
		const before = document.serialize();
		const old = parseXls(document.toBiff5().bytes).workbook;
		expect(document.serialize()).toEqual(before);
		const [sheet] = old.sheets;
		const cell = (row: number, col: number) => sheet!.cells.find((item) => item.row === row && item.col === col)!;
		expect(cell(2, 0).value).toBe(4);
		expect(cell(2, 1)).toMatchObject({ formula: 'A3*2', value: 8 });
		expect(sheet!.comments.map(({ text }) => text)).toEqual(document.workbook.sheets[0]!.comments.map(({ text }) => text));
		expect(old.names.filter(({ hidden }) => !hidden).map(({ name }) => name)).toEqual(['Far', 'Near']);
	});

	it('names what the format cannot hold', () => {
		const document = open('workbook-biff5-source');
		expect(parts(document)).toEqual([
			'* sheet names, changed 1',
			'* definitions of names 1',
			'* characters outside the code page 2',
			'0 text past 255 characters 1',
			'0 references below row 16384 2',
			'0 formulas 1',
			'0 cells below row 16384 1',
			'0 merged cells 1',
			'0 hyperlinks 1',
			'1 colours outside the palette and gradients 19',
		]);
		const [sheet] = parseXls(document.toBiff5().bytes).workbook.sheets;
		const cell = (row: number, col: number) => sheet!.cells.find((item) => item.row === row && item.col === col);
		expect(sheet!.name).toBe('Limits _');
		expect(cell(0, 0)!.value).toBe('x'.repeat(255));
		expect(cell(1, 0)!.value).toBe('Greek ??, euro €');
		expect(cell(19999, 0)).toBeUndefined();
		expect(cell(0, 1)).toMatchObject({ formula: '#REF!+A3', value: 11 });
		// IFERROR came with Excel 2007: its value stays.
		expect(cell(1, 1)).toMatchObject({ formula: '#N/A', value: 'none' });
	});

	it('writes texts in the code page asked for', () => {
		const { bytes, lost } = open('workbook-biff5-source').toBiff5({ codePage: 1253 });
		const [sheet] = parseXls(bytes).workbook.sheets;
		expect(sheet!.name).toBe('Limits Ω');
		expect(sheet!.cells.find(({ row, col }) => row === 1 && col === 0)!.value).toBe('Greek αβ, euro €');
		expect(lost.some(({ part }) => /code page|changed/.test(part))).toBe(false);
		expect(() => open('workbook-1904').toBiff5({ codePage: 1 })).toThrow();
	});

	it('keeps drawing objects and form controls', () => {
		const document = open('workbook-biff5-source');
		const back = roundTrip(document).workbook.sheets[1]!;
		const source = document.workbook.sheets[1]!;
		const names = (list: readonly { name?: string }[]) => list.map(({ name }) => name);
		expect(names(back.shapes)).toEqual(names(source.shapes));
		const shape = (name: string) => back.shapes.find((item) => item.name === name)!;
		const original = (name: string) => source.shapes.find((item) => item.name === name)!;
		for (const name of ['Plain', 'Oval', 'Triangle', 'After']) expect(shape(name).anchor).toEqual(original(name).anchor);
		expect(shape('Text').text!.text).toBe('Bold\nsecond line');
		// Longer than one record.
		expect(shape('Long').text!.text).toBe('0123456789'.repeat(240));
		expect(shape('Round').type).toBe('roundedRectangle');
		expect(shape('Diamond').path!.steps).toHaveLength(6);
		expect(shape('Triangle').path!.steps.at(-1)).toEqual({ close: true });
		expect(shape('Curve').path!.steps.some((step) => 'close' in step)).toBe(false);
		expect(shape('Group').members).toHaveLength(2);
		expect(back.controls.map(({ name, linkedCell }) => [name, linkedCell])).toEqual(source.controls.map(({ name, linkedCell }) => [name, linkedCell]));
	});

	it('keeps charts, pivot tables with groups and embedded files', () => {
		const charts = open('workbook-objects');
		const series = (document: XlsDocument) =>
			document.workbook.sheets.map((sheet) => sheet.charts.map((chart) => [chart.type, chart.title, chart.groups.length, chart.series.map(({ values }) => values)]));
		expect(series(roundTrip(charts))).toEqual(series(charts));
		const pivots = open('workbook-pivot-groups');
		const tables = (document: XlsDocument) => document.workbook.sheets.flatMap((sheet) => (sheet.pivotTables ?? []).map(({ name }) => name));
		// Two of them have calculated fields or items, which came later.
		expect(tables(roundTrip(pivots))).toEqual(tables(pivots).filter((name) => name !== 'PCalc' && name !== 'PCItem'));
		expect(parts(pivots).filter((part) => part.includes('pivot'))).toEqual(['4 pivot tables 1', '5 pivot tables 1']);
		const files = open('workbook-biff5-parts');
		files.upgradeToBiff8();
		const objects = (document: XlsDocument) => document.workbook.sheets.flatMap((sheet) => sheet.oleObjects.map(({ kind, progId }) => [kind, progId]));
		expect(objects(roundTrip(files))).toEqual(objects(files));
	});

	it('has the caller convert pictures of other formats', () => {
		const document = open('workbook-objects');
		expect(parts(document)).toContain('1 pictures 2');
		const seen: number[] = [];
		const png = new Uint8Array(readFileSync(new URL('../doc/objects-input-a.png', folder)));
		const { bytes, lost } = document.toBiff5({
			convertPicture: (picture) => {
				seen.push(picture[0]!);
				return png;
			},
		});
		expect(seen).toEqual([0xff, 0xff]);
		expect(lost.some(({ part }) => part === 'pictures')).toBe(false);
		const old = parseXls(bytes);
		old.upgradeToBiff8();
		expect(old.workbook.sheets[1]!.pictures).toHaveLength(document.workbook.sheets[1]!.pictures.length);
	});

	it('keeps the formulas and names of every fixture, back and forth', () => {
		for (const file of fixtures()) {
			const document = open(file);
			if (document.workbook.biffVersion !== 8) document.upgradeToBiff8();
			// These have formulas and names that the format does not know.
			if (parts(document).some((part) => /formulas|names|below row/.test(part))) continue;
			const text = (from: XlsDocument) => ({
				names: from.workbook.names,
				cells: from.workbook.sheets.map((sheet) => sheet.cells.flatMap(({ row, col, formula }) => (formula === undefined ? [] : [[row, col, formula]]))),
			});
			expect(text(roundTrip(document)), file).toEqual(text(document));
		}
	});

	it('lists damaged shapes as lost instead of failing', () => {
		const bytes = open('workbook-biff5-source').serialize();
		const view = viewOf(bytes);
		const properties = [];
		// Property tables of shapes: record F00B, version 3, with its number of entries.
		for (let at = 0; at + 8 < bytes.length; at++)
			if (view.getUint16(at + 2, true) === 0xf00b && (view.getUint16(at, true) & 15) === 3 && view.getUint32(at + 4, true) < 1000) properties.push(at);
		const whole = parseXls(bytes);
		const drawn = (document: XlsDocument) => records(document.toBiff5().bytes).filter(({ op }) => op === 0x005d).length;
		const count = drawn(whole);
		view.setUint16(properties.at(-1)!, 0xfff3, true);
		const damaged = parseXls(bytes);
		// The shapes of a damaged drawing are not read, but the other controls are.
		expect(damaged.workbook.sheets[1]!.shapes).toEqual([]);
		expect(parts(damaged)).toEqual(expect.arrayContaining(['1 drawings 16', '1 controls 1']));
		expect(drawn(damaged)).toBe(count - 17);
	});

	it('lists what protection, filters and tables lose', () => {
		expect(parts(open('workbook-protection'))).toEqual([
			'0 permissions of protected sheets 1', '1 editable ranges of protected sheets 2', '1 permissions of protected sheets 1',
		]);
		expect(parts(open('workbook-filters')).filter((part) => part.includes('filters'))).toEqual([0, 1, 2, 3, 4].map((sheet) => `${sheet} filters 1`));
		expect(parts(open('workbook-lists')).filter((part) => /tables|filters/.test(part))).toEqual([
			...[0, 1, 2, 3, 4].map((sheet) => `${sheet} tables 1`), '5 filters 1', '6 filters 1', '7 query tables 1', '8 query tables 1', '8 tables 1',
		]);
	});

	it('writes every fixture with records of a size that Excel accepts', () => {
		for (const file of fixtures()) {
			const document = open(file);
			if (document.workbook.biffVersion !== 8) {
				// It has that format already.
				expect(document.toBiff5(), file).toEqual({ bytes: document.serialize(), lost: [] });
				continue;
			}
			const { bytes } = document.toBiff5();
			expect(Math.max(...records(bytes).map(({ data }) => data.length)), file).toBeLessThanOrEqual(2080);
			const old = parseXls(bytes);
			expect(old.workbook.sheets.length, file).toBe(document.workbook.sheets.length);
			expect(old.upgradeToBiff8().filter((part) => part !== 'drawings'), file).toEqual([]);
		}
	});
});
