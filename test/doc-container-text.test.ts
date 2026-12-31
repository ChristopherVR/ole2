import { describe, expect, it } from 'vitest';
import { FTXBXS_SIZE, readPlc, view, writePlc } from '../src/doc-edit-boxes.js';
import { writeSplices } from '../src/doc-edit-parts.js';
import { headerTable } from '../src/doc-edit-sections.js';
import { openEditSource, writeEdit } from '../src/doc-edit-source.js';
import { createDoc, DocDocument } from '../src/index.js';

const reopened = (d: DocDocument) => new DocDocument(d.getBytes());
const table = { rows: 1, columns: 2, texts: [['a', 'b']] };

describe('the whole text of a container', () => {
	it('replaces the tables in a cell, a header and a text box', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'text');
		const cell = () => d.tables[0]!.rows[0]!.cells[0]!;
		d.stories[0]!.paragraphs[0]!.insertTableAfter(table);
		cell().paragraphs[0]!.insertTableAfter(table);
		expect(cell().text).toBe('a\ra\rb\r\r');
		d.headersFooters[1]!.text = 'head';
		d.headersFooters[1]!.paragraphs[0]!.insertTableAfter(table);
		d.addShape(1, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text: 'box' });
		d.textBoxes[0]!.paragraphs[0]!.insertTableBefore(table);
		expect(d.textBoxes[0]!.text).toBe('a\u0007b\u0007\u0007box');
		for (const container of [cell(), d.headersFooters[1]!, d.textBoxes[0]!]) container.text = 'one\ntwo';
		const after = reopened(d);
		expect(after.tables).toHaveLength(1);
		expect(after.tables[0]!.rows[0]!.cells.map((c) => c.text)).toEqual(['one\rtwo', 'b']);
		expect(after.tables[0]!.rows[0]!.cells[0]!.tables).toHaveLength(0);
		expect(after.headersFooters[1]!.text).toBe('one\rtwo');
		expect(after.textBoxes[0]!.text).toBe('one\rtwo');
	});

	it('refuses while changes are recorded', () => {
		const d = createDoc();
		d.stories[0]!.paragraphs[0]!.insertTableBefore(table);
		d.tables[0]!.rows[0]!.cells[0]!.paragraphs[0]!.insertTableBefore(table);
		d.recordChanges = { author: 'A' };
		expect(() => { d.tables[0]!.rows[0]!.cells[0]!.text = 'x'; }).toThrow('Unsupported');
	});
});

describe('files of other programs', () => {
	it('gives a header to a document with a table of zeros for its headers', () => {
		const empty = createDoc();
		empty.replaceRange(0, 0, 'body');
		const s = openEditSource(empty.getBytes());
		for (const count of [12, 13]) {
			const zeros = count === 12 ? new Uint8Array(4 * 13) : headerTable(Array.from({ length: count }, () => 0)).fill(0);
			const d = new DocDocument(writeEdit(s, { tables: new Map([[11, zeros]]) }));
			expect(d.headersFooters.every((h) => h.empty)).toBe(true);
			d.headersFooters[1]!.text = 'Head';
			d.headersFooters[3]!.text = 'Foot';
			const after = reopened(d);
			expect(after.headersFooters.map((h) => h.text)).toEqual(['', 'Head', '', 'Foot', '', '']);
			expect(after.stories[0]!.text).toBe('body');
		}
	});

	it('records changes in a document with a table of zeros for the authors', () => {
		const empty = createDoc();
		empty.replaceRange(0, 0, 'body');
		const d = new DocDocument(writeEdit(openEditSource(empty.getBytes()), { tables: new Map([[51, new Uint8Array(22)]]) }));
		d.recordChanges = { author: 'Me' };
		d.replaceRange(0, 4, 'text');
		expect(reopened(d).revisions.map((r) => [r.type, r.author, r.text])).toEqual([['insert', 'Me', 'text'], ['delete', 'Me', 'body']]);
	});

	it('drops what an input method knows of text that changes', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'first second');
		const plc = new Uint8Array(4 * 3 + 2 * 20), v = view(plc);
		[0, 6, 13].forEach((cp, i) => v.setInt32(i * 4, cp, true));
		[5, 6].forEach((length, i) => v.setInt32(12 + i * 20 + 8, length, true));
		const changed = new DocDocument(writeEdit(openEditSource(d.getBytes()), { tables: new Map([[110, plc]]) }));
		const left = () => openEditSource(changed.getBytes()).ctx.plc(110, 20)?.cps;
		changed.replaceRange(1, 2, 'III');
		expect(left()).toEqual([8, 15]);
		changed.replaceRange(9, 9, 'x');
		expect(left()).toBeUndefined();
	});

	it('leaves out the entries that Word keeps for later text boxes', () => {
		const d = createDoc();
		d.addShape(0, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text: 'one' });
		d.addShape(0, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text: 'two' });
		expect(d.textBoxes).toHaveLength(2);
		const s = openEditSource(d.getBytes()), texts = readPlc(s, 56, FTXBXS_SIZE);
		texts.data[1] = texts.data[1]!.slice().fill(0);
		view(texts.data[1]!).setUint16(8, 1, true);
		expect(new DocDocument(writeEdit(s, { tables: new Map([[56, writePlc(texts)]]) })).textBoxes).toHaveLength(1);
	});
});

describe('fields without a result', () => {
	// Measured with Fields(1).Unlink in Word 16; the space at the end of the code stays.
	it.each([
		['MACROBUTTON NoMacro [Click here]', '[Click here]'], ['MACROBUTTON  NoMacro   Two  spaces', 'Two  spaces'], ['MACROBUTTON NoMacro "quoted text"', 'quoted text"'],
		['MACROBUTTON "NoMacro" named', 'named'], ['MACROBUTTON NoMacro', ''], ['SET a "b"', ''],
	])('unlinks %s', (code, text) => {
		const d = createDoc();
		d.replaceRange(0, 0, 'start end');
		d.addField(6, code, 'stale');
		d.fields[0]!.unlink();
		expect(reopened(d).stories[0]!.text).toBe(`start ${text && `${text} `}end`);
		expect(d.fields).toHaveLength(0);
	});
});

describe('cells merged downwards', () => {
	it('takes fields, form fields and bookmarks along', () => {
		const d = createDoc();
		d.stories[0]!.paragraphs[0]!.insertTableBefore({ rows: 3, columns: 2, texts: [['top', 'x'], ['second', 'y'], ['', 'z']] });
		const cell = (row: number) => d.tables[0]!.rows[row]!.cells[0]!;
		d.addBookmark('Top', cell(0).cpStart + 1, cell(0).cpEnd - 1);
		d.addBookmark('Word', cell(1).cpStart, cell(1).cpEnd - 1);
		d.addBookmark('Point', cell(1).cpEnd - 1, cell(1).cpEnd - 1);
		d.addField(cell(1).cpStart + 3, 'QUOTE "a"', 'res');
		d.addField(cell(0).cpStart, 'PAGE', '1');
		d.addField(d.tables[0]!.rows[0]!.cells[1]!.cpStart, 'PAGE', '2');
		d.addFormField(cell(2).cpStart, { type: 'text', name: 'Form', defaultText: 'fill' });
		cell(0).mergeDown(2);
		const after = reopened(d), [first] = after.tables[0]!.rows[0]!.cells;
		const code = (s: string) => s.replace(/\u0013[^\u0014]*\u0014/gu, '').replace(/\u0015/gu, '');
		expect(code(first!.text)).toBe('1top\rsecresond\rfill');
		expect(first!.rowSpan).toBe(3);
		expect(after.fields.map((f) => f.result)).toEqual(['1', 'res', 'fill', '2']);
		const { text } = after.stories[0]!, at = (name: string) => {
			const { cpStart, cpEnd } = after.bookmarks.find((b) => b.name === name)!;
			return code(text.slice(cpStart, cpEnd));
		};
		// Measured in Word 16: a bookmark up to the end of a cell takes the new paragraph mark.
		expect(at('Top')).toBe('op\r');
		expect(at('Word')).toBe('secresond\r');
		const point = after.bookmarks.find((b) => b.name === 'Point')!;
		expect([point.cpStart, point.cpEnd]).toEqual([after.tables[0]!.rows[1]!.cells[0]!.cpStart, after.tables[0]!.rows[1]!.cells[0]!.cpStart]);
		expect(after.formFields[0]!.value).toBe('fill');
	});
});

describe('ranges with whole tables', () => {
	const doc = () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'one two\rthree\rfour');
		d.stories[0]!.paragraphs[1]!.insertTableAfter(table);
		d.addComment(d.tables[0]!.rows[0]!.cells[0]!.cpStart, d.tables[0]!.rows[0]!.cells[0]!.cpStart + 1, 'about a');
		return d;
	};
	it('goes with its tables on request only', () => {
		const d = doc(), end = () => d.tables[0]!.rows[0]!.cells[1]!.cpEnd + 1;
		expect(() => d.replaceRange(4, end(), 'new', { removeAnchors: true })).toThrow('table-mark');
		expect(() => d.replaceRange(4, end(), 'new', { removeTables: true })).toThrow('comment-reference');
		expect(() => d.replaceRange(4, end() - 1, 'new', { removeAnchors: true, removeTables: true })).toThrow('table-mark');
		d.replaceRange(4, end(), 'new', { removeAnchors: true, removeTables: true });
		const after = reopened(d);
		expect(after.stories[0]!.text).toBe('one newfour');
		expect([after.tables.length, after.comments.length]).toEqual([0, 0]);
	});

	// Measured in Word 16: typing over a range that ends with a table joins the paragraph behind it.
	it.each([['new', 'one new', 'four'], ['', 'one ', 'four']])('tidies as Word with %j', (text, before, after) => {
		const d = doc();
		d.replaceRange(4, d.tables[0]!.rows[0]!.cells[1]!.cpEnd + 1, text, { removeAnchors: true, removeTables: true, tidy: true });
		expect(reopened(d).stories[0]!.text).toBe(before + after);
	});

	it('deletes a field with the note and the drawing in it on request', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'start end');
		d.addShape(7, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text: 'box' });
		// The marks of a field around the drawing.
		const s = openEditSource(d.getBytes()), run = [{ length: 1, grpprl: Uint8Array.of(0x55, 0x08, 1) }];
		const mark = (at: number, ch: number, value: number) => ({ start: at, end: at, text: String.fromCharCode(ch), runs: run, fieldMarks: [{ offset: 0, ch, value }] });
		const wrapped = new DocDocument(writeSplices(s, [mark(6, 0x13, 0x5f), mark(7, 0x14, 0xff), mark(9, 0x15, 0x80)]).bytes);
		wrapped.addFootnote(wrapped.fields[0]!.details.cpSeparator! + 1, 'note');
		expect(() => wrapped.fields[0]!.remove()).toThrow('Unsupported');
		wrapped.fields[0]!.remove({ removeAnchors: true });
		const after = reopened(wrapped);
		expect(after.stories[0]!.text).toBe('start d');
		expect([after.shapes.length, after.textBoxes.length, after.fields.length, after.footnotes.length]).toEqual([0, 0, 0, 0]);
	});
});
