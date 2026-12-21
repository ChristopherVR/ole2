import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, readDocFormatting, readDocModel } from '../src/index.js';
import type { DocEditableTable } from '../src/index.js';
import { concatBytes, prl16 } from '../src/doc-edit-prl.js';
import { openEditSource, readBlock, writeEdit } from '../src/doc-edit-source.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());
const grid = (table: DocEditableTable) => table.rows.map((r) => r.cells.map((c) => c.text));
const shape = (table: DocEditableTable) => table.rows.map((r) => r.cells.map((c) => [c.props!.widthTwips, c.rowSpan]));

describe('DOC table creation', () => {
	it('adds a table to the main text and leaves everything else alone', () => {
		const doc = open('rich-runs'), before = readDocFormatting(doc.serialize()).paragraphs;
		const table = doc.paragraphs[1]!.insertTableBefore({
			rows: 2, columns: 3, widthsTwips: [2000, 3000, 1500], texts: [['a', 'b', 'c\rc2'], ['Ωм']], characterFormat: { bold: true }, paragraphFormat: { alignment: 'center' },
		});
		expect(grid(table)).toStrictEqual([['a', 'b', 'c\rc2'], ['Ωм', '', '']]);
		expect(table.columnWidths).toStrictEqual([2000, 3000, 1500]);
		const copy = again(doc), props = copy.tables[0]!.rows[0]!.cells[2]!;
		expect(shape(copy.tables[0]!)).toStrictEqual([[[2000, 1], [3000, 1], [1500, 1]], [[2000, 1], [3000, 1], [1500, 1]]]);
		expect(props.paragraphs.map((p) => [p.format.alignment, p.runs[0]!.format.bold])).toStrictEqual([['center', true], ['center', true]]);
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
		table.remove();
		const strip = (list: typeof before) => list.map((p) => [p.text, p.props, p.runs.map((r) => [r.text, r.props])]);
		expect(strip(readDocFormatting(doc.serialize()).paragraphs)).toStrictEqual(strip(before));
		expect(() => table.rows).toThrow('stale-table');
	});

	it('adds tables at the end of the document, in cells, headers, notes, comments and text boxes', () => {
		const make = (name: string, edit: (doc: DocDocument) => DocEditableTable) => {
			const doc = open(name);
			expect(grid(edit(doc))).toStrictEqual([['1', '2'], ['', '']]);
			return again(doc);
		};
		const options = { rows: 2, columns: 2, texts: [['1', '2']] };
		const end = make('rich-runs', (d) => d.paragraphs.at(-1)!.insertTableAfter(options));
		expect(readDocFormatting(end.serialize()).stories.main.at(-1)!.text).toBe('');
		const nested = make('structure-table-simple', (d) => d.tables[0]!.rows[1]!.cells[0]!.paragraphs[0]!.insertTableBefore(options));
		expect(nested.tables[0]!.rows[1]!.cells[0]!.tables[0]!.level).toBe(2);
		expect(nested.tables[0]!.rows[1]!.cells[0]!.paragraphs.at(-1)!.text).toBe('R2C1');
		const headers = make('structure-headers', (d) => d.headersFooters.find((h) => !h.empty)!.paragraphs[0]!.insertTableAfter(options));
		expect(headers.headersFooters.map((h) => h.empty)).toStrictEqual(open('structure-headers').headersFooters.map((h) => h.empty));
		const notes = make('structure-notes', (d) => d.footnotes[0]!.paragraphs[0]!.insertTableAfter(options));
		expect(notes.footnotes[1]!.text).toBe(open('structure-notes').footnotes[1]!.text);
		make('structure-notes', (d) => d.comments[0]!.paragraphs[0]!.insertTableAfter(options));
		const boxes = make('structure-textbox', (d) => d.textBoxes[0]!.paragraphs[0]!.insertTableAfter(options));
		expect(boxes.textBoxes[1]!.text).toBe(open('structure-textbox').textBoxes[1]!.text);
	});

	it('refuses tables that would join another one or have impossible measurements', () => {
		const at = (d: DocDocument) => d.paragraphs.find((p) => p.text === 'Before table')!;
		expectRefused(load('structure-table-simple'), (d) => at(d).insertTableAfter({ rows: 1, columns: 1 }), 'adjacent-tables');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 64 }), 'invalid');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 2, widthsTwips: [1] }), 'invalid-widths');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 2, widthsTwips: [20000, 20000] }), 'table-width');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 1, texts: [['a', 'b']] }), 'invalid-cells');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 32767, columns: 63 }), 'resource-limit');
		expectRefused(load('rich-runs'), (d) => d.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 1, styleId: 0 }), 'unknown-style');
	});
});

describe('DOC table columns and cells', () => {
	it('inserts and deletes columns, also through merged cells', () => {
		const doc = open('structure-table-simple'), table = doc.tables[0]!;
		table.insertColumn(1, { texts: ['n1', 'n2'], widthTwips: 1000 });
		table.insertColumn(3);
		table.deleteColumn(0);
		expect(grid(again(doc).tables[0]!)).toStrictEqual([['n1', 'R1C2', ''], ['n2', 'R2C2', ''], ['', 'R3C2', '']]);
		expect(table.columnWidths).toStrictEqual([1000, 3000, 3000]);
		const merged = open('structure-table-merged');
		merged.tables[0]!.insertColumn(1, { widthTwips: 1000 });
		expect(shape(again(merged).tables[0]!)).toStrictEqual([
			[[7240, 1], [3120, 1]], [[3120, 1], [1000, 1], [3120, 1], [3120, 2]], [[3120, 1], [1000, 1], [3120, 1], [3120, 1]],
		]);
		merged.tables[0]!.deleteColumn(0);
		expect(shape(again(merged).tables[0]!)[0]).toStrictEqual([[4120, 1], [3120, 1]]);
		const single = open('rich-runs');
		single.paragraphs[0]!.insertTableBefore({ rows: 1, columns: 1 });
		expectRefused(single.serialize(), (d) => d.tables[0]!.deleteColumn(0), 'only-column');
		expectRefused(load('structure-table-merged'), (d) => d.tables[0]!.insertColumn(1, { texts: ['inside the wide cell'] }), 'merged-cells');
	});

	it('changes widths', () => {
		const doc = open('structure-table-merged');
		doc.tables[0]!.setColumnWidths([1000, 2000, 4000]);
		doc.tables[0]!.rows[2]!.cells[0]!.setWidth(1500);
		expect(shape(again(doc).tables[0]!).map((r) => r.map(([w]) => w))).toStrictEqual([[3000, 4000], [1000, 2000, 4000], [1500, 2000, 4000]]);
		expectRefused(load('structure-table-merged'), (d) => d.tables[0]!.setColumnWidths([1000]), 'invalid-widths');
		expectRefused(load('structure-table-merged'), (d) => d.tables[0]!.rows[0]!.cells[0]!.setWidth(0));
	});

	it('merges and splits cells in both directions', () => {
		const doc = open('structure-table-simple'), { rows } = doc.tables[0]!;
		const wide = rows[0]!.cells[0]!.mergeRight();
		expect([wide.text, wide.props!.widthTwips]).toStrictEqual(['R1C1\rR1C2', 5000]);
		rows[1]!.cells[0]!.mergeDown();
		rows[2]!.cells[1]!.split({ columns: 3 });
		expect(grid(again(doc).tables[0]!)).toStrictEqual([['R1C1\rR1C2'], ['R2C1\rR3C1', 'R2C2'], ['', 'R3C2', '', '']]);
		expect(shape(again(doc).tables[0]!)).toStrictEqual([[[5000, 1]], [[2000, 2], [3000, 1]], [[2000, 1], [1000, 1], [1000, 1], [1000, 1]]]);
		rows[1]!.cells[0]!.unmerge();
		rows[2]!.cells[0]!.text = 'free';
		rows[1]!.cells[1]!.split({ rows: 3 });
		expect(again(doc).tables[0]!.rows.map((r) => [r.cells[0]!.text, r.cells[0]!.rowSpan])).toStrictEqual([['R1C1\rR1C2', 1], ['R2C1\rR3C1', 3], ['', 1], ['', 1], ['free', 1]]);
	});

	it('refuses merges that would leave cells of different shapes', () => {
		const file = load('structure-table-merged');
		expectRefused(file, (d) => d.tables[0]!.rows[0]!.cells[0]!.mergeDown(), 'merged-cells');
		expectRefused(file, (d) => d.tables[0]!.rows[1]!.cells[1]!.mergeRight(), 'merged-cells');
		expectRefused(file, (d) => d.tables[0]!.rows[0]!.cells[1]!.mergeRight(), 'no-such-cell');
		expectRefused(file, (d) => d.tables[0]!.rows[0]!.cells[0]!.unmerge(), 'not-merged');
		expectRefused(file, (d) => d.tables[0]!.rows[0]!.cells[0]!.split({ rows: 2, columns: 2 }), 'invalid-split');
	});

	it('writes more than 255 bytes of formatting for one run and long paragraph formatting', () => {
		const src = openEditSource(load('rich-runs'), load('rich-runs')), [first] = src.paragraphs;
		const block = readBlock(src, 0, first!.cpEnd);
		// Repeated records are allowed; the last one counts.
		const many = (opcode: number, count: number, last: number) => concatBytes([...Array.from({ length: count }, () => prl16(opcode, 1)), prl16(opcode, last)]);
		block.runs = [{ length: 5, grpprl: many(0x4a43, 100, 40) }, { length: block.text.length - 5, grpprl: new Uint8Array(0) }];
		block.paragraphs[0]!.grpprl = many(0x840f, 200, 720);
		const out = writeEdit(src, { content: { start: 0, end: first!.cpEnd, block } });
		const [p] = new DocDocument(out).paragraphs;
		expect(p!.runs.map((r) => [r.text.length, r.format.sizePt])).toStrictEqual([[5, 20], [block.text.length - 6, 12]]);
		expect(p!.format.indentLeftTwips).toBe(720);
		const doc = new DocDocument(out);
		doc.paragraphs[0]!.text = 'Rewritten';
		expect(again(doc).paragraphs[0]!.format.indentLeftTwips).toBe(720);
	});
});
