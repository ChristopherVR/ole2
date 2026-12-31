import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument } from '../src/index.js';
import type { DocEditableTable } from '../src/index.js';
import { concatBytes, prl, prl16, splitPrls } from '../src/doc-edit-prl.js';
import { newerRowProps, TABLE_PROPS } from '../src/doc-edit-layout.js';
import { DataStore, openEditSource, readBlock, writeEdit } from '../src/doc-edit-source.js';

const again = (d: DocDocument) => new DocDocument(d.serialize());
/** A 3 x 3 table with two paragraphs in each cell; indents and sizes tell the paragraphs and characters apart. */
function table(): DocDocument {
	const d = createDoc();
	d.replaceRange(0, 0, 'before\rafter');
	d.paragraphs[0]!.insertTableAfter({ rows: 3, columns: 3, widthsTwips: [1000, 2000, 3000], texts: [0, 1, 2].map(() => ['xy\nzw', 'xy\nzw', 'xy\nzw']) });
	for (let r = 0; r < 3; r++) for (let c = 0; c < 3; c++) for (const i of [0, 1]) {
		const paragraph = () => d.tables[0]!.rows[r]!.cells[c]!.paragraphs[i]!;
		paragraph().setFormat({ indentLeftTwips: 1000 + 100 * r + 10 * c + i });
		const { cpStart } = paragraph();
		for (let k = 0; k < 3; k++) d.formatRange(cpStart + k, cpStart + k + 1, { sizePt: 10 + 5 * i + k });
	}
	return d;
}
/** Text, and per paragraph the indent and the size at the mark. */
const cells = (d: DocDocument, r: number) => again(d).tables[0]!.rows[r]!.cells.map((c) => {
	const src = openEditSource(d.serialize());
	return [c.text, ...c.paragraphs.map((p) => {
		const size = splitPrls(readBlock(src, p.cpEnd - 1, p.cpEnd).runs.at(-1)!.grpprl).find((x) => x.opcode === 0x4a43)!.bytes;
		return `${p.format.indentLeftTwips}/${size[2]! / 2}`;
	})];
});

describe('DOC table edits as Word 16 makes them', () => {
	it('formats the cells of a new row and column like the first paragraph and character of their neighbours', () => {
		const below = table();
		below.tables[0]!.rows[1]!.insertAfter();
		expect(cells(below, 2)).toStrictEqual([['', '1100/10'], ['', '1110/10'], ['', '1120/10']]);
		const middle = table();
		middle.tables[0]!.insertColumn(1);
		expect(cells(middle, 1)[1]).toStrictEqual(['', '1110/10']);
		expect(middle.tables[0]!.columnWidths).toStrictEqual([1000, 2000, 2000, 3000]);
		const end = table();
		end.tables[0]!.insertColumn(3);
		expect(cells(end, 1)[3]).toStrictEqual(['', '1120/10']);
		expect(end.tables[0]!.columnWidths).toStrictEqual([1000, 2000, 3000, 3000]);
		const rows = table();
		rows.tables[0]!.rows[1]!.cells[1]!.split({ rows: 2 });
		expect(cells(rows, 2)).toStrictEqual([['', '1100/10'], ['', '1110/10'], ['', '1120/10']]);
	});

	it('spreads the paragraphs of a cell over the cells it is divided into', () => {
		const three = table();
		three.tables[0]!.rows[1]!.cells[1]!.split({ columns: 3 });
		expect(cells(three, 1).slice(1, 4)).toStrictEqual([['xy', '1110/12'], ['zw', '1111/17'], ['', '1111/17']]);
		const shares = (text: string, columns: number) => {
			const d = createDoc();
			d.paragraphs[0]!.insertTableAfter({ rows: 1, columns: 1, texts: [[text]] });
			d.tables[0]!.rows[0]!.cells[0]!.split({ columns });
			return again(d).tables[0]!.rows[0]!.cells.map((c) => c.text);
		};
		expect(shares('0\n1\n2\n3\n4', 2)).toStrictEqual(['0\r1\r2', '3\r4']);
		expect(shares('0\n1\n2\n3\n4', 3)).toStrictEqual(['0\r1', '2\r3', '4']);
		expect(shares('0\n1\n2\n3\n4\n5', 4)).toStrictEqual(['0\r1', '2\r3', '4', '5']);
		expect(shares('x\n\ny', 2)).toStrictEqual(['x\r', 'y']);
		expect(shares('x', 2)).toStrictEqual(['x', '']);
	});

	it('drops the empty paragraph at the end of a cell that is merged with the next', () => {
		const joined = (a: string, b: string, edit: (t: DocEditableTable) => void, down = false) => {
			const d = createDoc();
			d.paragraphs[0]!.insertTableAfter({ rows: 2, columns: 2, texts: down ? [[a], [b]] : [[a, b]] });
			edit(d.tables[0]!);
			return again(d).tables[0]!.rows[0]!.cells[0]!.text;
		};
		// Measured in Word: the same results for both directions.
		for (const [a, b, all] of [['x', 'v', 'x\rv'], ['x\n', 'v', 'x\rv'], ['\n', '\n', '\r\r'], ['x\n\n', '\nv', 'x\r\r\rv'], ['x\n', '', 'x\r'], ['', 'v\n', 'v\r']] as const) {
			expect(joined(a, b, (t) => t.rows[0]!.cells[0]!.mergeRight())).toBe(all);
			expect(joined(a, b, (t) => t.rows[0]!.cells[0]!.mergeDown(), true)).toBe(all);
		}
	});

	it('names the cell margin before the edges of a row that newer versions of Word wrote for themselves', () => {
		const d = table();
		let src = openEditSource(d.serialize());
		const end = src.structure.tables[0]!.rows[1]!.end;
		const mark = readBlock(src, end - 1, end), store = new DataStore(src.ctx.data);
		// The order of these records in files of Word: edges, cells, widths, style, margin.
		const newer = concatBytes([prl(0x2416, 1), prl(0x2417, 1), prl(0x6649, 1, 0, 0, 0), prl16(0x9601, 0), prl(0x7621, 0, 3, 0xe8, 3), prl(0x7623, 1, 2, 0xd0, 7), prl(0x7623, 2, 3, 0xb8, 11), prl16(0x563a, 11), prl16(0x9602, 108)]);
		mark.paragraphs = [{ ...mark.paragraphs[0]!, grpprl: concatBytes([prl(TABLE_PROPS, ...store.addPrc(newer)), mark.paragraphs[0]!.grpprl]) }];
		const file = new DocDocument(writeEdit(src, { content: { start: end - 1, end, block: mark }, data: store.data! }));
		file.tables[0]!.rows[1]!.cells[0]!.setWidth(1500);
		src = openEditSource(file.serialize());
		const written = readBlock(src, end - 1, end).paragraphs[0]!, all = splitPrls((written.expanded ?? written).grpprl);
		const pointer = all.find((x) => x.opcode === TABLE_PROPS);
		const order = (pointer ? splitPrls(newerRowProps(src, pointer)) : all).map((x) => x.opcode).filter((op) => [0x563a, 0x9602, 0xd608].includes(op));
		expect(order).toStrictEqual([0x563a, 0x9602, 0xd608]);
		expect(src.structure.tables[0]!.rows[1]!.props!.gridTwips![0]).toBe(-108);
	});

	it('deletes the bookmarks in a row or table, and the notes and drawings on request', () => {
		const d = table();
		const row = d.tables[0]!.rows[1]!, from = row.cells[0]!.paragraphs[0]!.cpStart, to = row.cells[2]!.paragraphs.at(-1)!.cpEnd + 1;
		for (const [name, a, b] of [['at', from, from], ['in', from, from + 2], ['whole', from, to], ['point', from + 1, from + 1], ['over', from + 1, to + 1], ['before', from - 1, from + 2], ['after', to, to + 1]] as const) d.addBookmark(name, a, b);
		const file = d.serialize();
		d.tables[0]!.rows[1]!.remove();
		// Measured in Word with 309 bookmarks over a table; a point where the row starts stays.
		expect(again(d).bookmarks.map((b) => b.name).sort()).toStrictEqual(['after', 'at', 'before', 'over']);
		const recorded = new DocDocument(file);
		recorded.recordChanges = { author: 'A' };
		recorded.tables[0]!.rows[1]!.remove();
		expect(again(recorded).bookmarks).toHaveLength(7);

		const noted = table();
		noted.addFootnote(noted.tables[0]!.rows[1]!.cells[1]!.paragraphs[0]!.cpStart, 'note');
		const saved = noted.serialize();
		for (const [remove, left] of [
			[(t: DocEditableTable, removeAnchors: boolean) => t.rows[1]!.remove({ removeAnchors }), 2],
			[(t: DocEditableTable, removeAnchors: boolean) => t.deleteColumn(1, { removeAnchors }), 3],
			[(t: DocEditableTable, removeAnchors: boolean) => t.remove({ removeAnchors }), undefined],
		] as const) {
			const file = new DocDocument(saved);
			expect(() => remove(file.tables[0]!, false)).toThrow('note-reference');
			expect(file.serialize()).toStrictEqual(saved);
			remove(file.tables[0]!, true);
			expect(again(file).tables[0]?.rows.length).toBe(left);
			expect(again(file).footnotes).toHaveLength(0);
		}
	});

	it('shares the height of a divided row and starts the text of a new column at the top', () => {
		for (const [height, rule, parts] of [[709, 'atLeast', [353, 352]], [281, 'atLeast', [143, 142]], [3776, 'atLeast', [1890, 1890]], [86, 'exact', [45, 45]]] as const) {
			const d = table();
			d.tables[0]!.rows[0]!.setFormat({ heightTwips: height, heightRule: rule });
			d.tables[0]!.rows[0]!.cells[0]!.split({ rows: 2 });
			expect(again(d).tables[0]!.rows.slice(0, 2).map((r) => [r.props!.heightTwips, r.props!.heightRule])).toStrictEqual(parts.map((p) => [p, 'atLeast']));
		}
		const d = table();
		d.tables[0]!.rows[1]!.cells[1]!.setFormat({ verticalAlign: 'center' });
		d.tables[0]!.insertColumn(1);
		d.tables[0]!.rows[1]!.insertAfter();
		expect(again(d).tables[0]!.rows.slice(1, 3).map((r) => r.cells.map((c) => c.props!.verticalAlign))).toStrictEqual([['top', 'top', 'center', 'top'], ['top', 'top', 'center', 'top']]);
	});
});
