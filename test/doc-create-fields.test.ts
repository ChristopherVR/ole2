import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocFormatting, readDocModel } from '../src/index.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());
const list = (doc: DocDocument) => again(doc).fields.map((f) => [f.story, f.details.flt, f.instruction, f.result, f.details.endFlags]);

describe('DOC field creation', () => {
	it('adds fields and links to a document that has none', () => {
		const doc = open('rich-runs'), text = openStoryContext(doc.serialize()).text;
		const page = doc.addField(5, 'PAGE', '7');
		const date = doc.addField(0, 'DATE \\@ "yyyy"', '1999', { characterFormat: { bold: true } });
		const second = doc.paragraphs[1]!.cpStart;
		const link = doc.addHyperlink(second + 2, second + 9, { url: 'https://example.com/a?b=1\\c', tooltip: 'Tip' });
		const jump = doc.addHyperlink(doc.paragraphs[2]!.cpEnd - 1, doc.paragraphs[2]!.cpEnd - 1, { anchor: 'mark', text: 'jump' });
		expect(list(doc)).toStrictEqual([
			['main', 0x1f, 'DATE \\@ "yyyy"', '1999', 0x80], ['main', 0x21, 'PAGE', '7', 0x80],
			['main', 0x58, 'HYPERLINK "https://example.com/a?b=1\\\\c" \\o "Tip"', 'ld text', 0x80], ['main', 0x58, 'HYPERLINK \\l "mark"', 'jump', 0x80],
		]);
		expect([link.details, jump.details]).toMatchObject([{ kind: 'hyperlink', url: 'https://example.com/a?b=1\\c', tooltip: 'Tip' }, { url: undefined, anchor: 'mark' }]);
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
		const run = readDocFormatting(doc.serialize()).paragraphs[1]!.runs.find((r) => r.text.includes('ld text'))!;
		expect([run.props.underline, run.props.color]).toStrictEqual(['single', '0000FF']);
		jump.remove();
		link.unlink();
		date.remove();
		page.result = '';
		page.remove();
		expect(() => page.result).toThrow('stale-field');
		expect(openStoryContext(doc.serialize()).text).toBe(text);
		expect(list(doc)).toStrictEqual([]);
	});

	it('nests fields and keeps the nesting flags right', () => {
		const doc = open('main-field'), [outer] = doc.fields;
		const inner = doc.addField(outer!.details.cpSeparator! + 1, 'PAGE', '3');
		expect(list(doc).map((f) => [f[1], f[4]])).toStrictEqual([[0x23, 0x80], [0x21, 0xc0]]);
		outer!.unlink({ keepNested: true });
		expect(list(doc)).toStrictEqual([['main', 0x21, 'PAGE', '3', 0x80]]);
		doc.addHyperlink(inner.details.cpBegin, inner.details.cpEnd + 1, { url: 'http://x.example/' });
		expect(list(doc).map((f) => [f[1], f[3], f[4]])).toStrictEqual([[0x58, '3', 0x80], [0x21, '3', 0xc0]]);
	});

	it('adds fields to headers, notes, comments and text boxes', () => {
		const headers = open('structure-headers'), footer = headers.headersFooters.find((h) => !h.empty && h.kind === 'footer')!;
		headers.addField(footer.cpStart, 'PAGE', '1');
		expect(again(headers).fields.map((f) => f.story)).toStrictEqual(['headers']);
		const notes = open('structure-notes');
		for (const item of [notes.footnotes[0]!, notes.endnotes[1]!, notes.comments[0]!]) notes.addField(item.cpEnd - 1, 'NUMPAGES', '4');
		expect(list(notes).map((f) => [f[0], f[3]])).toStrictEqual([['footnotes', '4'], ['comments', '4'], ['endnotes', '4']]);
		const boxes = open('structure-textbox');
		boxes.addField(boxes.textBoxes[1]!.cpStart, 'SEQ Fig', '1');
		expect(list(boxes)[0]![0]).toBe('textboxes');
	});

	it('refuses fields that need stored data, unknown fields and ranges it cannot wrap', () => {
		const file = load('rich-runs');
		expectRefused(file, (d) => d.addField(0, 'FORMTEXT', ''), 'unsupported-field-type');
		expectRefused(file, (d) => d.addField(0, 'NOSUCH', ''), 'unsupported-field-type');
		expectRefused(file, (d) => d.addField(0, 'PAGE', 'two\nlines'), 'invalid-text');
		expectRefused(file, (d) => d.addHyperlink(0, 40, { url: 'http://x.example/' }), 'spans-paragraphs');
		expectRefused(file, (d) => d.addHyperlink(0, 4, {}), 'invalid-hyperlink');
		expectRefused(file, (d) => d.addHyperlink(0, 4, { url: 'a"b' }), 'invalid-text');
		expectRefused(load('main-field'), (d) => {
			const f = d.fields[0]!.details;
			d.addHyperlink(f.cpBegin + 1, f.cpEnd + 1, { url: 'http://x.example/' });
		}, 'field-structure');
	});
});
