import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import * as api from '../src/index.js';
import { createDoc, DocDocument, readDocModel, UnsupportedOle2EditError } from '../src/index.js';
import { parseDoc } from '../src/ole2-document.js';

const png = new Uint8Array(readFileSync(new URL('./fixtures/doc/objects-input-a.png', import.meta.url)));
const guide = readFileSync(new URL('../docs/formats/word.md', import.meta.url), 'utf8').replaceAll('\r\n', '\n');

describe('new DOC documents', () => {
	it('is one empty paragraph with the given font and page', () => {
		const bytes = createDoc({ font: 'Georgia', fontSizePt: 10.5, pageWidthTwips: 11906, pageHeightTwips: 16838, marginTwips: 1000, languageId: 0x407 }).serialize();
		const doc = parseDoc(bytes), model = readDocModel(bytes);
		expect(model.warnings).toStrictEqual([]);
		expect(doc.paragraphs.map((p) => p.text)).toStrictEqual(['']);
		expect(doc.styles.map((s) => s.name)).toStrictEqual(['Normal', ...Array.from({ length: 9 }, (_, i) => `Heading ${i + 1}`), 'Default Paragraph Font', 'Table Normal', 'No List']);
		expect(doc.sections[0]!.properties).toMatchObject({ pageWidthTwips: 11906, pageHeightTwips: 16838, marginLeftTwips: 1000, marginTopTwips: 1000 });
		doc.paragraphs[0]!.text = 'Text\nHeading';
		doc.paragraphs[1]!.setFormat({ styleId: 2 });
		const after = new DocDocument(doc.serialize());
		expect(after.stories[0]!.paragraphs[0]!.runs[0]!.format).toMatchObject({ fonts: { ascii: 'Georgia' }, sizePt: 10.5 });
		expect(after.stories[0]!.paragraphs[1]!.runs[0]!.format).toMatchObject({ fonts: { ascii: 'Georgia' }, sizePt: 14, bold: true });
		expect(after.paragraphs[1]!.format).toMatchObject({ keepWithNext: true, outlineLevel: 1 });
		expect(createDoc().serialize()).toStrictEqual(createDoc({}).serialize());
	});

	it('takes every kind of content, and property edits in between', () => {
		const doc = createDoc();
		doc.paragraphs[0]!.text = 'One\nTwo\nThree';
		doc.documentProperties.setBuiltIn('title', 'New title');
		const input = Buffer.from(png);
		doc.addPicture(1, input);
		input.fill(0);
		doc.documentProperties.setCustom('Stage', 'draft');
		doc.addTextBox(0, 'Box');
		doc.addFootnote(3, 'Note');
		doc.addEndnote(3, 'End');
		doc.addComment(0, 2, 'Comment', { author: 'A' }).reply('Reply');
		doc.addBookmark('Mark', 0, 2);
		doc.addField(doc.paragraphs[1]!.cpStart, 'PAGE', '1');
		doc.addSectionBreak(doc.paragraphs[2]!.cpStart);
		doc.sections[1]!.headersFooters[1]!.text = 'Head';
		const bytes = doc.serialize(), after = parseDoc(bytes);
		expect(readDocModel(bytes).warnings).toStrictEqual([]);
		expect([after.pictures.length, after.shapes.length, after.footnotes.length, after.endnotes.length, after.comments.length, after.bookmarks.length, after.fields.length, after.sections.length]).toStrictEqual([1, 1, 1, 1, 2, 1, 1, 2]);
		expect(after.pictures[0]!.details.blip!.data).toStrictEqual(png);
		expect(after.sections[1]!.headersFooters[1]!.text).toBe('Head');
		expect(after.documentProperties.builtIn.title).toBe('New title');
		expect(after.documentProperties.custom.map((p) => [p.name, p.value])).toStrictEqual([['Stage', 'draft']]);
	});

	it('refuses values Word cannot hold', () => {
		for (const bad of [{ font: '' }, { font: 'x'.repeat(40) }, { fontSizePt: 0 }, { fontSizePt: 10.3 }, { pageWidthTwips: 40000 }, { marginTwips: 7000 }, { languageId: -1 }]) {
			expect(() => createDoc(bad), JSON.stringify(bad)).toThrow(UnsupportedOle2EditError);
		}
	});
});

describe('the Word guide', () => {
	it('runs as written', () => {
		const code = [...guide.matchAll(/```ts\n([\s\S]*?)```/gu)].map((m) => m[1]!.replace(/^import .*$/gmu, ''));
		expect(code).toHaveLength(8);
		const input = createDoc();
		input.paragraphs[0]!.text = 'Title\nCustomer\nMore';
		input.addBookmark('Customer', 6, 14);
		input.addFootnote(18, 'Source');
		input.paragraphs[1]!.insertTableAfter({ rows: 2, columns: 1 });
		const run = new Function('api', 'docBytes', 'pngBytes', `const { createDoc, parseDoc } = api;\n${code.join('\n')}\nreturn { reportBytes, saved, formBytes, changes, draft, entries, book, updates };`) as
			(...args: unknown[]) => { reportBytes: Uint8Array; saved: Uint8Array; formBytes: Uint8Array; changes: unknown; draft: DocDocument; entries: unknown; book: DocDocument; updates: readonly { status: string }[] };
		const { reportBytes, saved, formBytes, changes, draft, entries, book, updates } = run(api, input.serialize(), png);
		const report = parseDoc(reportBytes), edited = parseDoc(saved);
		expect(report.tables[0]!.rows.map((r) => r.cells.map((c) => c.text))).toStrictEqual([['Region', 'Sales', 'Change'], ['North', '120', '+4%'], ['South', '95\r-1%']]);
		expect([report.sections.length, report.pictures.length, report.shapes[0]!.textBox!.text, report.fields[0]!.result]).toStrictEqual([2, 1, 'Final', 'Quarterly']);
		expect(report.stories[0]!.paragraphs.slice(-2).map((p) => [p.text, p.format.ilfo])).toStrictEqual([['First step', 1], ['Second step', 1]]);
		expect(edited.paragraphs.slice(0, 3).map((p) => p.text)).toStrictEqual(['A longer title', 'A new paragraph', 'Example Ltd']);
		const form = parseDoc(formBytes);
		expect(form.fields.map((f) => f.instruction)).toStrictEqual(['FORMTEXT', 'FORMCHECKBOX', '= 12 + 30 \\# "0.00"']);
		expect([form.fields[2]!.result, form.formFields.length, form.formsOnly]).toStrictEqual(['42.00', 2, true]);
		expect(changes).toStrictEqual([['insert', 'June'], ['delete', 'May']]);
		expect([draft.paragraphs[0]!.text, draft.revisions.length]).toStrictEqual(['Delivery in June', 0]);
		expect(entries).toStrictEqual(['Dear reader,']);
		expect(updates.map((u) => u.status)).toStrictEqual(['updated']);
		expect(book.fields[0]!.result).toBe('First chapter\t2\r');
		for (const bytes of [reportBytes, saved, formBytes, draft.serialize(), book.serialize()]) expect(readDocModel(bytes).warnings).toStrictEqual([]);
	});
});
