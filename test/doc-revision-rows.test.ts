import { describe, expect, it } from 'vitest';
import { openEditSource, readBlock, writeEdit } from '../src/doc-edit-source.js';
import { createDoc, DocDocument } from '../src/index.js';

/** A document with a table of these texts, and changes to it before the marks are put in. */
function build(rows: number, columns: number, change: (d: DocDocument) => void = () => {}): DocDocument {
	const d = createDoc();
	d.replaceRange(0, 0, 'before\rafter');
	d.paragraphs[0]!.insertTableAfter({ rows, columns, texts: Array.from({ length: rows }, (_, i) => Array.from({ length: columns }, (_, j) => `t${i}${j}`)) });
	change(d);
	return d;
}

/** The file with deleted marks on the characters that `pick` names. */
function deleted(d: DocDocument, pick: (tables: ReturnType<typeof openEditSource>['structure']['tables']) => Iterable<number>): Uint8Array {
	const s = openEditSource(d.getBytes()), chosen = new Set(pick(s.structure.tables)), { start, end } = s.structure.tables[0]!;
	const block = readBlock(s, start, end);
	let cp = start;
	block.runs = block.runs.flatMap((r) => Array.from({ length: r.length }, () => ({ length: 1, grpprl: chosen.has(cp++) ? Uint8Array.from([0, 8, 1, ...r.grpprl]) : r.grpprl })));
	return writeEdit(s, { content: { start, end, block } });
}

function accepted(bytes: Uint8Array): DocDocument {
	const d = new DocDocument(bytes);
	d.acceptAllRevisions();
	expect(d.revisions).toEqual([]);
	return new DocDocument(d.getBytes());
}

const texts = (d: DocDocument) => d.tables[0]?.rows.map((r) => r.cells.map((c) => c.text));
const spans = (d: DocDocument) => openEditSource(d.getBytes()).structure.tables[0]!.rows.map((r) => r.cells.map((c) => c.rowSpan));

describe('rows removed when all changes are settled, measured with Word 16', () => {
	it('removes many rows in one go', () => {
		const bytes = deleted(build(1000, 2), ([t]) => t!.rows.filter((_, i) => i % 2).map((r) => r.end - 1));
		const start = performance.now(), d = accepted(bytes);
		// One edit for each row took more than half a minute.
		expect(performance.now() - start).toBeLessThan(10_000);
		expect(texts(d)).toHaveLength(500);
		expect(texts(d)!.at(-1)).toEqual(['t9980', 't9981']);
	}, 30_000);

	it.each<[string, number[], number[][]]>([
		['its top row', [1], [[1, 1], [2, 1], [1, 1], [1, 1], [1, 1]]],
		['all but its last row', [1, 2], [[1, 1], [1, 1], [1, 1], [1, 1]]],
		['its last row', [3], [[1, 1], [2, 1], [1, 1], [1, 1], [1, 1]]],
		['all of it', [1, 2, 3], [[1, 1], [1, 1], [1, 1]]],
	])('keeps the rest of a merge over three rows without %s', (_, gone, left) => {
		const d = build(6, 2, (x) => x.tables[0]!.rows[1]!.cells[0]!.mergeDown(2));
		expect(spans(accepted(deleted(d, ([t]) => gone.map((n) => t!.rows[n]!.end - 1))))).toEqual(left);
	});

	it('lets the rest of a merge continue the one that then stands above it', () => {
		const d = build(4, 2, (x) => {
			x.tables[0]!.rows[0]!.cells[0]!.mergeDown(1);
			x.tables[0]!.rows[2]!.cells[0]!.mergeDown(1);
		});
		expect(spans(accepted(deleted(d, ([t]) => [t!.rows[1]!.end - 1, t!.rows[2]!.end - 1])))).toEqual([[2, 1], [1, 1]]);
	});

	it('removes notes, comments and links that stand in a removed row', () => {
		const d = build(3, 2, (x) => {
			x.addComment(x.stories[0]!.text.indexOf('t10'), x.stories[0]!.text.indexOf('t10') + 2, 'note', { author: 'A' });
			x.addFootnote(x.stories[0]!.text.indexOf('t11') + 1, 'foot');
		});
		const left = accepted(deleted(d, ([t]) => [t!.rows[1]!.end - 1]));
		expect([texts(left), left.footnotes.length, left.comments.length]).toEqual([[['t00', 't01'], ['t20', 't21']], 0, 0]);
	});

	const nested = () => build(2, 2, (x) => {
		const cell = openEditSource(x.getBytes()).structure.tables[0]!.rows[0]!.cells[0]!;
		x.paragraphs.find((p) => p.cpStart === cell.start)!.insertTableBefore({ rows: 2, columns: 1, texts: [['n0'], ['n1']] });
	});

	it.each<[string, number[], boolean, string]>([
		['a row of the nested table', [1], false, 'before\rn0\r\rt00\u0007t01\u0007\u0007t10\u0007t11\u0007\u0007after'],
		['the outer row alone, which then stays', [], true, 'before\rn0\r\rn1\r\rt00\u0007t01\u0007\u0007t10\u0007t11\u0007\u0007after'],
		['the outer row and the first nested one', [0], true, 'before\rt10\u0007t11\u0007\u0007after'],
	])('settles %s', (_, inner, outer, text) => {
		const bytes = deleted(nested(), ([t]) => {
			const row = t!.rows[0]!, inside = row.cells[0]!.nestedTables[0]!;
			return [...inner.map((n) => inside.rows[n]!.end - 1), ...(outer ? [row.end - 1] : [])];
		});
		expect(accepted(bytes).stories[0]!.text).toBe(text);
	});

	it('knows that a row begins with the table in its first cell', () => {
		const d = nested(), [table] = openEditSource(d.getBytes()).structure.tables;
		expect(table!.rows[0]!.start).toBe(table!.start);
		d.tables[0]!.rows[0]!.remove();
		expect(d.stories[0]!.text).toBe('before\rt10\u0007t11\u0007\u0007after');
		expect(texts(new DocDocument(d.getBytes()))).toEqual([['t10', 't11']]);
	});
});

describe('single changes of table marks, measured with Word 16', () => {
	const single = (d: DocDocument, pick: Parameters<typeof deleted>[1]) => {
		const x = new DocDocument(deleted(d, pick));
		expect(x.revisions).toHaveLength(1);
		x.revisions[0]!.accept();
		expect(x.revisions).toEqual([]);
		return new DocDocument(x.getBytes());
	};
	const widths = (d: DocDocument) => openEditSource(d.getBytes()).structure.tables[0]!.rows.map((r) => r.cells.map((c) => c.props!.widthTwips));

	it('removes a row whose end alone is marked', () => {
		expect(texts(single(build(3, 2), ([t]) => [t!.rows[1]!.end - 1]))).toEqual([['t00', 't01'], ['t20', 't21']]);
	});

	it('joins a cell whose end is marked with the next one, which keeps its width and look', () => {
		const d = single(build(3, 2, (x) => {
			x.tables[0]!.setColumnWidths([2000, 1500]);
			x.tables[0]!.rows[1]!.cells[0]!.text = 'one\ntwo';
			x.tables[0]!.rows[1]!.cells[1]!.paragraphs[0]!.setFormat({ alignment: 'right' });
		}), ([t]) => [t!.rows[1]!.cells[0]!.end - 1]);
		expect(texts(d)).toEqual([['t00', 't01'], ['one\rtwot11'], ['t20', 't21']]);
		expect(widths(d)[1]).toEqual([1500]);
		expect(d.tables[0]!.rows[1]!.cells[0]!.paragraphs.map((p) => p.format.alignment)).toEqual([undefined, 'right']);
	});

	it('removes a cell with all of its text, also the last one, and a row with all of its cells', () => {
		const cell = (row: number, column: number) => ([t]: Parameters<Parameters<typeof deleted>[1]>[0]) => {
			const c = t!.rows[row]!.cells[column]!;
			return Array.from({ length: c.end - c.start }, (_, i) => c.start + i);
		};
		expect(texts(single(build(2, 2), cell(0, 0)))).toEqual([['t01'], ['t10', 't11']]);
		expect(texts(single(build(2, 2), cell(0, 1)))).toEqual([['t00'], ['t10', 't11']]);
		expect(texts(single(build(2, 2), ([t]) => [...cell(0, 0)([t!]), ...cell(0, 1)([t!])]))).toEqual([['t10', 't11']]);
	});

	it('keeps the last cell of a row when only its end is marked and text is left', () => {
		expect(texts(single(build(2, 2), ([t]) => [t!.rows[0]!.cells[1]!.end - 1]))).toEqual([['t00', 't01'], ['t10', 't11']]);
	});
});
