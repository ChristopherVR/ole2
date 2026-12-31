import { describe, expect, it } from 'vitest';
import { childOf, DrawingEditor, DRAWINGS } from '../src/doc-edit-drawing.js';
import type { ArtNode } from '../src/doc-edit-drawing.js';
import { editTable, FTXBXS_SIZE, PICTURE_TEXT_ID, propertyValue, readPlc, setTextId, spidOf, TEXT_ID, view, writePlc } from '../src/doc-edit-boxes.js';
import type { Plc } from '../src/doc-edit-boxes.js';
import { ART } from '../src/doc-officeart.js';
import { openEditSource, writeEdit } from '../src/doc-edit-source.js';
import { createDoc, DocDocument } from '../src/index.js';

const reopened = (d: DocDocument) => new DocDocument(d.getBytes());
const first = (d: DocDocument) => [...d.fields].sort((a, b) => a.details.cpBegin - b.details.cpBegin)[0]!;

/** `start ab<field>cdefgh end` with one field in the result of another, all of the result with the style of links. */
function nested(outer: string, inner: string): DocDocument {
	const d = createDoc({ builtInStyles: true });
	d.replaceRange(0, 0, 'start abcdefgh end');
	d.addField(8, outer, 'AAABBB');
	d.addField(first(d).details.cpSeparator! + 4, inner, 'IN');
	const { cpSeparator, cpEnd } = first(d).details;
	d.formatRange(cpSeparator! + 1, cpEnd, { styleId: d.styles.find((s) => s.name === 'Hyperlink')!.istd });
	return d;
}

describe('fields and shapes removed as in Word 16', () => {
	it.each(['TOC \\o "1-3"', 'QUOTE "x"', 'HYPERLINK "http://example.com"'])('turns the fields in the result of %s into text as well', (code) => {
		for (const inner of ['PAGEREF mark \\h', 'HYPERLINK "http://example.org"']) {
			const d = nested(code, inner);
			first(d).unlink();
			const after = reopened(d);
			expect(after.fields).toHaveLength(0);
			expect(after.paragraphs[0]!.text).toBe('start abAAAINBBBcdefgh end');
			// Only a link itself loses the look of one.
			const styled = after.paragraphs[0]!.runs.some((r) => r.format.underline !== undefined);
			expect(styled).toBe(!code.startsWith('HYPERLINK'));
		}
	});

	it('removes the bookmarks inside a field and inside a paragraph', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'start abcdefgh end\rsecond\rlast');
		d.addField(8, 'QUOTE "x"', 'RESULT');
		const { cpSeparator, cpEnd } = first(d).details;
		d.addBookmark('inside', cpSeparator! + 2, cpEnd - 1);
		d.addBookmark('around', 2, cpEnd + 3);
		first(d).remove();
		expect(reopened(d).bookmarks.map((b) => b.name)).toEqual(['around']);
		const p = d.paragraphs[1]!;
		d.addBookmark('second', p.cpStart + 1, p.cpEnd - 1);
		p.remove();
		expect(reopened(d).bookmarks.map((b) => b.name)).toEqual(['around']);
	});

	it('removes the text that only the table of text boxes gives to a shape', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'text');
		d.addShape(2, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text: 'left behind' });
		const s = openEditSource(d.getBytes()), drawing = new DrawingEditor(s);
		const [shape] = s.objects.floatingShapes;
		setTextId(drawing.shapes(drawing.find(shape!.spid)!.drawing.label).find((n) => spidOf(n) === shape!.spid)!, 0);
		const bare = new DocDocument(writeEdit(s, { tables: new Map([[DRAWINGS, drawing.bytes()]]) }));
		bare.shapes[0]!.remove();
		expect(bare.textBoxes).toHaveLength(0);
		expect(bare.stories.map((x) => x.text).join('')).not.toContain('left behind');
	});
});

describe('drawings of other programs after a shape is removed', () => {
	/** Two text boxes whose drawing records are changed before the first one is removed. */
	function removedFirst(change: (nodes: readonly ArtNode[], texts: Plc) => void) {
		const d = createDoc();
		d.replaceRange(0, 0, 'some text');
		for (const text of ['first', 'second']) d.addShape(text === 'first' ? 2 : 7, { type: 'textBox', widthTwips: 2000, heightTwips: 1000, text });
		const s = openEditSource(d.getBytes()), drawing = new DrawingEditor(s), texts = readPlc(s, 56, FTXBXS_SIZE);
		const nodes = s.objects.floatingShapes.map((x) => drawing.shapes(0).find((n) => spidOf(n) === x.spid)!);
		change(nodes, texts);
		const changed = new DocDocument(writeEdit(s, { tables: new Map([[DRAWINGS, drawing.bytes()], [56, writePlc(texts)]]) }));
		changed.shapes[0]!.remove();
		const after = openEditSource(changed.getBytes());
		expect(changed.textBoxes.map((b) => b.text.trim())).toEqual(['second']);
		return { node: new DrawingEditor(after).shapes(0).find((n) => spidOf(n) === spidOf(nodes[1]!))!, texts: readPlc(after, 56, FTXBXS_SIZE) };
	}
	const anchor = (n: ArtNode) => childOf(n, ART.clientAnchor)!;

	it('keeps the place of an anchor that is 0 for every shape', () => {
		// Word could not save a file with -1 here.
		expect(view(anchor(removedFirst((nodes) => nodes.forEach((n) => anchor(n).data.fill(0))).node).data).getInt32(0, true)).toBe(0);
	});

	it('moves the place of the text that a picture names in its own property', () => {
		const { node } = removedFirst((nodes) => nodes.forEach((n, i) => editTable(n, ART.fopt, new Map<number, number | null>([[TEXT_ID, null], [PICTURE_TEXT_ID, (i + 1) * 0x10000]]), true)));
		expect(propertyValue(node, ART.fopt, PICTURE_TEXT_ID)).toBe(0x10000);
	});

	it('moves the places in the list of free entries', () => {
		const { texts } = removedFirst((_, { data }) => view(data.at(-1)!).setInt32(0, 5, true));
		expect(view(texts.data.at(-1)!).getInt32(0, true)).toBe(4);
	});
});

describe('styles of notes', () => {
	it('adds the styles of comments and notes when the document has none', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'some text');
		d.addComment(0, 4, 'a comment', { author: 'A' });
		d.addFootnote(9, 'a note');
		const after = reopened(d), names = after.styles.map((s) => s.name);
		for (const name of ['Comment Text', 'Comment Reference', 'Footnote Text', 'Footnote Reference']) expect(names.filter((n) => n === name)).toHaveLength(1);
		const style = (x: { paragraphs: readonly { styleIndex: number | undefined }[] }) => after.styles.find((s) => s.istd === x.paragraphs[0]!.styleIndex)!.name;
		expect(style(after.comments[0]!)).toBe('Comment Text');
		expect(style(after.footnotes[0]!)).toBe('Footnote Text');
	});
});
