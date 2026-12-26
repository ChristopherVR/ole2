import { describe, expect, it } from 'vitest';

import { createDoc, DocDocument, readDocModel } from '../src/index.js';
import { openEditSource } from '../src/doc-edit-source.js';
import { WORD_INDEXES, WORD_TABLES } from './doc-toc-results.js';

const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFElEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg==', 'base64'));

const styleId = (d: DocDocument, name: string) => d.styles.find((s) => s.name.toLowerCase() === name.toLowerCase())!.istd;
const end = (d: DocDocument, index: number) => d.paragraphs[index]!.cpEnd - 1;
const reopen = (d: DocDocument) => new DocDocument(d.getBytes());

/** Headings, captions, entries and bookmarks, on three pages. */
function tableSource(): DocDocument {
	const d = createDoc({ builtInStyles: true });
	const lines: readonly (readonly [string, string])[] = [
		['Normal', ''], ['Normal', 'Intro text with alpha and beta.'], ['Heading 1', 'First chapter'], ['Normal', 'Body one.'], ['Heading 2', 'A section'], ['Caption', 'Figure : Figure one caption'], ['Normal', 'Body'], ['Heading 3', 'Deep part'],
		['Heading 1', 'Second chapter with italic word'], ['Heading 2', 'Tab\tinside and linebreak'], ['Normal', 'Body apples'], ['My Custom', 'Custom styled'], ['Normal', 'Outline paragraph'], ['Caption', 'Figure : Second figure'], ['Caption', 'Table : A table caption'],
		['Heading 1', ''], ['Heading 1', 'Third chapter'], ['Heading 4', 'Fourth level'], ['Normal', 'End text here'],
	];
	d.addStyle({ name: 'My Custom' });
	d.replaceRange(0, 0, lines.map(([, text]) => text).join('\r'));
	lines.forEach(([style], i) => { if (style !== 'Normal') d.paragraphs[i]!.setFormat({ styleId: styleId(d, style) }); });
	d.paragraphs[12]!.setFormat({ outlineLevel: 1 });
	for (const i of [8, 16]) d.paragraphs[i]!.setFormat({ pageBreakBefore: true });
	// Word had not counted the captions again when it built the tables.
	for (const [i, name] of [[14, 'Table'], [13, 'Figure'], [5, 'Figure']] as const) d.addField(d.paragraphs[i]!.cpStart + name.length + 1, `SEQ ${name} \\* ARABIC`, '1');
	const entries: readonly (readonly [number, string])[] = [
		[3, 'TC "Entry from TC" \\l 2'], [10, 'TC "Other list" \\f x \\l 1'], [10, 'TC "No page" \\n'], [1, 'XE "apple"'], [3, 'XE "Banana:yellow"'], [6, 'XE "apple" \\b'], [10, 'XE "Banana:green:light" \\i'], [10, 'XE "cherry" \\t "See apple"'],
		[18, 'XE "Zebra"'], [1, 'XE "1984"'], [3, 'XE "Äpfel"'], [6, 'XE "banana"'], [10, 'XE "Banana"'], [10, 'XE "date" \\r "rng"'], [18, 'XE "elder" \\f "q"'], [1, 'XE "apple:pie"'], [3, 'XE "co\\:lon"'], [6, 'XE "co-op"'], [10, 'XE "coop"'],
		[10, 'XE "#hash"'], [18, 'XE "Émile"'], [18, 'XE "apple"'], [1, 'XE "apple"'],
	];
	for (const [i, code] of entries) d.addEntryField(end(d, i), code);
	d.addBookmark('part', d.paragraphs[2]!.cpStart, d.paragraphs[7]!.cpEnd);
	d.addBookmark('rng', d.paragraphs[3]!.cpStart, d.paragraphs[11]!.cpEnd);
	d.addFootnote(end(d, 4), 'Note text');
	return reopen(d);
}

/** Paragraphs of the table in the notation of WORD_TABLES. */
function shown(d: DocDocument, code: string): string[] {
	const src = openEditSource(d.getBytes());
	const f = src.fields.find((x) => x.instruction === code)!;
	const names: Record<string, string> = { '\u0013': '{', '\u0014': '|', '\u0015': '}', '\t': '→', '\r': '¶', '\f': '§', '\u0001': '' };
	return src.paragraphs.filter((p) => p.cpEnd > f.cpBegin && p.cpStart <= f.cpEnd).map((p) => {
		const text = src.ctx.text.slice(Math.max(p.cpStart, f.cpSeparator! + 1), Math.min(p.cpEnd, f.cpEnd));
		return `${src.formatting.styles[p.style]?.name}: ${text.replaceAll(/[\u0000-\u001f]/gu, (c) => names[c]!).replaceAll(/_Toc\d+/gu, 'T')}`;
	});
}

describe('tables of contents and indexes', () => {
	const source = tableSource().getBytes();

	/** The table for a code in the source, with the numbers of its three pages. */
	function build(code: string, pages: readonly number[]) {
		const d = new DocDocument(source);
		d.addField(0, code);
		const starts = () => d.paragraphs.filter((p) => p.format.pageBreakBefore).map((p) => p.cpStart);
		const update = () => { const s = starts(); return d.updateFields({ kinds: ['TOC', 'INDEX'], layout: { pageNumber: (cp) => pages[s.filter((x) => x <= cp).length] } })[0]!; };
		return { d, update };
	}

	it.each(WORD_TABLES)('builds %s as Word does', (code, pages, expected) => {
		const { d, update } = build(code, pages);
		expect(update()).toMatchObject({ status: 'updated', cpBegin: 0 });
		expect(shown(d, code)).toEqual(expected);
		expect(readDocModel(d.serialize()).warnings).toEqual([]);
		// The table does not list itself, and a second update has nothing to change.
		expect(update().status).toBe('unchanged');
	}, 30_000);

	it.each(WORD_INDEXES)('builds %s from other entries', (code, expected) => {
		const d = createDoc();
		d.replaceRange(0, 0, 'toc\rone \rtwo \rthree \rfour');
		const entries: readonly (readonly string[])[] = [
			['XE "aa"', 'XE "#s1"', 'XE "bb"'],
			['XE "cc"', 'XE "#s2"', 'XE "1num"', 'XE "dd"', 'XE "twice" \\t "one"', 'XE "twice" \\t "two"', 'XE "both"', 'XE "both" \\t "n1"', 'XE "both" \\t "n2"', 'XE "sp: sub "', 'XE "r" \\r "rg"', 'XE "r"', 'XE "a:"'],
			['XE "ee"', 'XE "#s3"'],
		];
		entries.forEach((list, i) => { for (const e of list) d.addEntryField(end(d, i + 1), e); });
		d.addBookmark('rg', d.paragraphs[2]!.cpStart, end(d, 3));
		d.addBookmark('rh', d.paragraphs[1]!.cpStart, d.paragraphs[2]!.cpEnd);
		d.addField(end(d, 4), code);
		const second = d.paragraphs[2]!.cpStart, third = d.paragraphs[3]!.cpStart;
		const [update] = d.updateFields({ layout: { pageNumber: (cp) => (cp >= third ? 3 : cp >= second ? 2 : 1) } });
		expect(update!.result.replaceAll('\r', '¶')).toBe(expected);
	});

	it('keeps the look of headings, adds missing styles and marks the pages', () => {
		const d = createDoc();
		d.replaceRange(0, 0, '\rOne bold word\rTwo');
		for (const i of [1, 2]) d.paragraphs[i]!.setFormat({ outlineLevel: 0 });
		d.formatRange(d.paragraphs[1]!.cpStart + 4, d.paragraphs[1]!.cpStart + 8, { bold: true, color: 'FF0000' });
		d.addField(0, 'TOC \\u');
		const asked: string[] = [];
		d.updateFields({ layout: { pageNumber: (cp) => { asked.push(d.stories[0]!.text.slice(cp, cp + 3)); return 4; } } });
		expect(new Set(asked)).toEqual(new Set(['One', 'Two']));
		const back = reopen(d);
		expect(back.styles.find((s) => s.name.toLowerCase() === 'toc 1')).toBeDefined();
		const first = back.paragraphs[0]!;
		expect(first.runs.find((r) => r.text === 'bold')!.format).toMatchObject({ bold: true, color: 'FF0000' });
		expect(back.bookmarks.filter((b) => b.name.startsWith('_Toc')).map((b) => b.text)).toEqual(['One bold word', 'Two']);
		expect(back.fields.filter((f) => /^PAGEREF/u.test(f.instruction)).map((f) => f.result)).toEqual(['4', '4']);
	});

	it('leaves tables alone that it cannot build', () => {
		const d = new DocDocument(source);
		d.addField(0, 'TOC \\o', 'old');
		const reason = (options: Parameters<DocDocument['updateFields']>[0]) => d.updateFields({ kinds: ['TOC', 'INDEX'], ...options })[0]!;
		const setCode = (code: string) => { d.fields[0]!.instruction = code; };
		expect(reason({})).toMatchObject({ status: 'skipped', reason: 'no-layout', result: 'old' });
		expect(reason({ layout: { pageNumber: () => undefined } })).toMatchObject({ status: 'skipped', reason: 'no-page-number' });
		setCode('TOC \\b nowhere');
		expect(reason({ layout: { pageNumber: () => 1 } })).toMatchObject({ status: 'skipped', reason: 'missing-bookmark' });
		// Without page numbers there is nothing to ask for.
		setCode('TOC \\o "1-1" \\n');
		expect(reason({})).toMatchObject({ status: 'updated', result: 'First chapter\rSecond chapter with italic word\rThird chapter\r' });
	});

	it('refuses an index in a language whose order is not known', () => {
		const d = new DocDocument(source);
		d.addField(0, 'INDEX \\z "1062"', 'old');
		expect(d.updateFields({ kinds: ['INDEX'], layout: { pageNumber: () => 1 } })[0]).toMatchObject({ status: 'skipped', reason: 'unsupported-language', result: 'old' });
	});

	it('lists and removes entry fields', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'text');
		d.addEntryField(2, 'XE "word:part"');
		expect(d.entryFields).toMatchObject([{ story: 'main', cpBegin: 2, instruction: 'XE "word:part"' }]);
		expect(d.fields).toHaveLength(0);
		expect(() => d.addEntryField(0, 'REF x')).toThrow('unsupported-field-type');
		expect(() => d.replaceRange(2, 5, '')).toThrow('field-structure');
		const [entry] = reopen(d).entryFields;
		d.replaceRange(entry!.cpBegin, entry!.cpEnd + 1, '');
		expect(d.paragraphs[0]!.text).toBe('text');
	});
});

describe('results from the caller', () => {
	function build(): DocDocument {
		const d = createDoc();
		d.replaceRange(0, 0, 'Source words here\rPicture: \rBefore table\rAfter table\rA note\rfields ');
		d.addPicture(end(d, 1), PNG, { widthTwips: 600, heightTwips: 600 });
		d.paragraphs[2]!.insertTableAfter({ rows: 2, columns: 2, texts: [['a', 'b'], ['c', 'd']] });
		const note = d.paragraphs.findIndex((p) => p.text === 'A note');
		d.addFootnote(end(d, note), 'the note');
		d.formatRange(0, 6, { bold: true });
		d.addBookmark('words', 0, 17);
		d.addBookmark('withpic', d.paragraphs[1]!.cpStart, end(d, 1));
		const cell = d.tables[0]!.rows[0]!.cells[0]!.cpStart;
		d.addBookmark('tab', cell, cell + 10);
		d.addBookmark('noted', d.paragraphs[note]!.cpStart, end(d, note));
		return d;
	}
	const at = (d: DocDocument, code: string) => { d.addField(end(d, d.paragraphs.length - 1), code); };

	it('takes page numbers, answers and other files', () => {
		const d = build();
		const codes = ['SET mybm "stored text"', 'ASK reply "Your name?" \\d "nobody"', 'FILLIN "City?"', 'INCLUDETEXT "part.doc" sect', 'REF mybm', 'REF reply', 'PAGE', 'NUMPAGES', 'SECTIONPAGES', 'SECTION', 'PAGEREF words \\h', 'PAGE \\* roman'];
		for (const c of codes) at(d, c);
		const questions: unknown[] = [];
		const updates = d.updateFields({
			layout: { pageNumber: (cp) => (cp === 0 ? 1 : 3), pageCount: 7, sectionPageCount: () => 6 },
			answer: (q) => { questions.push([q.field, q.prompt, q.suggestion, q.bookmark]); return q.field === 'ASK' ? 'Ada' : 'Paris'; },
			include: ({ field, source: file, item }) => ({ text: `${field} ${file} ${item}\nnext` }),
		});
		expect(updates.map((u) => u.result)).toEqual(['stored text', 'Ada', 'Paris', 'INCLUDETEXT part.doc sect\rnext', 'stored text', 'Ada', '3', '7', '6', '1', '1', 'iii']);
		expect(questions).toEqual([['ASK', 'Your name?', 'nobody', 'reply'], ['FILLIN', 'City?', undefined, undefined]]);
		const back = reopen(d);
		expect(back.bookmarks.filter((b) => ['mybm', 'reply'].includes(b.name)).map((b) => b.text)).toEqual(['stored text', 'Ada']);
		expect(back.fields.map((f) => f.details.cpBegin)).toEqual(updates.map((u) => u.cpBegin));
	});

	it('leaves these fields alone when the caller gives nothing', () => {
		const d = build();
		for (const c of ['FILLIN "City?"', 'INCLUDETEXT "part.doc"', 'INCLUDEPICTURE "a.png"', 'PAGE', 'NUMPAGES']) at(d, c);
		const before = d.getBytes();
		expect(d.updateFields().every((u) => u.status === 'skipped' && u.reason)).toBe(true);
		expect(d.updateFields({ include: () => undefined, answer: () => undefined, layout: { pageNumber: () => undefined } }).every((u) => u.status === 'skipped')).toBe(true);
		expect(d.getBytes()).toEqual(before);
	});

	it('copies pictures and tables of a bookmark and leaves note marks out', () => {
		const d = build();
		for (const c of ['REF withpic', 'REF tab', 'REF noted', 'INCLUDEPICTURE "a.png" \\d']) at(d, c);
		const updates = d.updateFields({ include: () => ({ picture: PNG, widthTwips: 900, heightTwips: 900 }) });
		expect(updates.map((u) => [u.status, u.result])).toEqual([['updated', 'Picture: \u0001'], ['updated', 'a\u0007b\u0007\u0007c\u0007d\u0007\u0007'], ['updated', 'A note'], ['updated', '\u0001']]);
		const back = reopen(d);
		// Word 16 opens the same content with these counts, and gets the same results when it updates the REF fields.
		expect(back.pictures).toHaveLength(3);
		expect(back.tables.map((t) => t.rows.map((r) => r.cells.map((c) => c.text)))).toEqual([[['a', 'b'], ['c', 'd']], [['a', 'b'], ['c', 'd']]]);
		expect(back.footnotes).toHaveLength(1);
		expect(back.pictures.at(-1)).toMatchObject({ widthTwips: 900 });
	});

	it('gives references the formatting of their source on request', () => {
		const d = build();
		at(d, 'REF words');
		const bold = () => reopen(d).paragraphs.at(-1)!.runs.find((r) => r.text.startsWith('Source'))!.format.bold ?? false;
		d.updateFields();
		expect(bold()).toBe(false);
		d.updateFields({ referenceFormatting: true });
		expect(bold()).toBe(true);
	});

	it('counts words and characters as Word does', () => {
		const d = build();
		for (const c of ['SET mybm "stored text"', 'NUMWORDS', 'NUMCHARS']) at(d, c);
		const [, words, characters] = d.updateFields();
		expect(words!.result).toBe('15');
		expect(Number(characters!.result)).toBeGreaterThan(60);
		// The numbers count themselves, so a second update can change them once more.
		d.updateFields();
		expect(d.updateFields().every((u) => u.status === 'unchanged')).toBe(true);
	});
});
