import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocModel, readDocStructure } from '../src/index.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());
const slots = (doc: DocDocument) => again(doc).sections.map((s) => s.headersFooters.map((h) => (h.empty ? (h.inherited ? '^' : '-') : h.text)));

describe('DOC sections', () => {
	it('adds sections and the first header of a document', () => {
		const doc = open('rich-runs'), text = openStoryContext(doc.serialize()).text;
		const last = doc.addSectionBreak(doc.paragraphs[1]!.cpStart, { breakType: 'oddPage', pageWidthTwips: 15840, pageHeightTwips: 12240, orientation: 'landscape' });
		const [first] = doc.sections;
		expect([first!.index, last.index]).toStrictEqual([0, 1]);
		last.headersFooters[1]!.text = 'Landscape\nsecond line';
		first!.headersFooters[1]!.text = 'Portrait';
		first!.headersFooters[3]!.text = 'Footer';
		expect(slots(doc)).toStrictEqual([['-', 'Portrait', '-', 'Footer', '-', '-'], ['-', 'Landscape\rsecond line', '-', '^', '-', '-']]);
		expect(readDocStructure(doc.serialize()).sections.map((s) => [s.start, s.end, s.breakType, s.pageWidthTwips])).toStrictEqual([
			[0, 24, 'nextPage', 12240], [24, text.length + 1, 'oddPage', 15840],
		]);
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
		first!.removeBreak();
		expect(() => first!.properties).toThrow('stale-section');
		expect(last.index).toBe(0);
		expect(slots(doc)).toStrictEqual([['-', 'Landscape\rsecond line', '-', 'Footer', '-', '-']]);
		expect(readDocStructure(doc.serialize()).sections).toHaveLength(1);
		expect(openStoryContext(doc.serialize()).text.slice(0, text.length)).toBe(text);
	});

	it('keeps the headers of the other sections in place', () => {
		const doc = open('structure-headers'), old = slots(doc);
		doc.addSectionBreak(5);
		doc.addSectionBreak(doc.sections[2]!.properties.end - 1);
		const inherited = ['^', '^', '^', '^', '^', '^'];
		expect(slots(doc)).toStrictEqual([old[0], inherited, old[1], inherited]);
		doc.sections[2]!.removeBreak();
		doc.sections[0]!.removeBreak();
		expect(slots(doc)).toStrictEqual(old);
	});

	it('moves headers of a deleted section that the next one lacks, with their fields', () => {
		const doc = open('structure-headers');
		doc.addField(doc.headersFooters[3]!.cpStart, 'PAGE', '1');
		doc.sections[1]!.headersFooters[0]!.text = 'even 2';
		doc.sections[0]!.removeBreak();
		const [all] = slots(doc);
		expect(all).toStrictEqual(['even 2', 'Odd header 2', 'Even footer 1', '\u0013 PAGE \u00141\u0015Odd footer 1', 'First header 1', 'First footer 1']);
		expect(again(doc).fields.map((f) => [f.story, f.result])).toStrictEqual([['headers', '1']]);
	});

	it('works next to notes and text boxes', () => {
		for (const name of ['structure-notes', 'structure-textbox']) {
			const doc = open(name), before = readDocStructure(doc.serialize());
			doc.headersFooters[1]!.text = 'Header';
			doc.addSectionBreak(2);
			const after = readDocStructure(doc.serialize());
			expect(after.footnotes.map((n) => [n.refCp, n.range.text])).toStrictEqual(before.footnotes.map((n) => [n.refCp + 1, n.range.text]));
			expect(after.textboxes.map((t) => t.range.text)).toStrictEqual(before.textboxes.map((t) => t.range.text));
			doc.sections[0]!.removeBreak();
			expect(slots(doc)).toStrictEqual([['-', 'Header', '-', '-', '-', '-']]);
		}
	});

	it('refuses breaks in tables, fields and other stories, and removal of the last section', () => {
		const table = readDocStructure(load('structure-table-simple')).tables[0]!;
		expectRefused(load('structure-table-simple'), (d) => d.addSectionBreak(table.start), 'section-in-table');
		expectRefused(load('main-field'), (d) => d.addSectionBreak(d.fields[0]!.details.cpBegin + 1), 'field-structure');
		expectRefused(load('structure-notes'), (d) => d.addSectionBreak(d.footnotes[0]!.cpStart), 'section-outside-main-text');
		expectRefused(load('structure-headers'), (d) => d.sections[1]!.removeBreak(), 'last-section');
	});
});
