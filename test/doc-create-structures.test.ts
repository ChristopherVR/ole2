import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, openStoryContext, parseDoc, readDocModel } from '../src/index.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const reopen = (doc: DocDocument) => {
	const bytes = doc.serialize();
	expect(readDocModel(bytes).warnings).toStrictEqual([]);
	return new DocDocument(bytes);
};
const threads = (doc: DocDocument) => reopen(doc).comments.map((c) => [c.text.slice(1), c.replies.map((r) => r.text.slice(1))]);

describe('DOC comment replies', () => {
	it('reads, adds and deletes replies', () => {
		const doc = open('structure-replies.doc');
		expect(threads(doc)).toStrictEqual([['Parent', ['Reply one', 'Reply two']], ['Reply one', []], ['Reply two', []], ['Other', []]]);
		const added = doc.comments[1]!.reply('Third', { author: 'New Author', date: '2024-02-03T10:30' });
		expect([added.author, added.date, added.scope]).toStrictEqual(['New Author', '2024-02-03T10:30:00', { cpStart: 0, cpEnd: 5 }]);
		doc.comments[4]!.reply('To other');
		expect(threads(doc)).toStrictEqual([['Parent', ['Reply one', 'Reply two', 'Third']], ['Reply one', []], ['Reply two', []], ['Third', []], ['Other', ['To other']], ['To other', []]]);
		doc.comments[1]!.remove();
		expect(threads(doc)[0]).toStrictEqual(['Parent', ['Reply two', 'Third']]);
		doc.comments[0]!.remove();
		expect(threads(doc)).toStrictEqual([['Other', ['To other']], ['To other', []]]);
		expect(doc.paragraphs[0]!.text).toBe('Alpha beta g\u0005\u0005amma delta');
	});

	it('answers a comment in a file without replies', () => {
		const doc = open('structure-notes.doc'), first = doc.comments[0]!;
		first.reply('Answer');
		expect(threads(doc)).toStrictEqual([['First comment text', ['Answer']], ['Answer', []], ['Second comment text', []]]);
		first.remove();
		expect(threads(doc)).toStrictEqual([['Second comment text', []]]);
	});
});

describe('DOC note marks', () => {
	it('adds, changes and deletes notes with typed marks', () => {
		const doc = open('rich-runs.doc'), text = doc.paragraphs[0]!.text;
		const star = doc.addFootnote(5, 'Star note', '**'), auto = doc.addFootnote(9, 'Counted');
		const end = doc.addEndnote(0, 'End note', '\u2020');
		expect([star.mark, auto.mark, end.mark]).toStrictEqual(['**', undefined, '\u2020']);
		expect([star.autoNumbered, auto.autoNumbered]).toStrictEqual([false, true]);
		star.mark = 'abc';
		const after = reopen(doc);
		expect(after.footnotes.map((n) => [n.mark, n.text])).toStrictEqual([['abc', 'abc Star note'], [undefined, '\u0002 Counted']]);
		expect(openStoryContext(after.serialize()).text.startsWith('\u2020Firstabc p\u0002lain')).toBe(true);
		expect(() => { auto.mark = 'x'; }).toThrow('automatic-note-mark');
		for (const note of [star, auto, end]) note.remove();
		expect(doc.paragraphs[0]!.text).toBe(text);
		expect([doc.footnotes.length, doc.endnotes.length]).toStrictEqual([0, 0]);
	});

	it('refuses marks that are empty, spaced or too long', () => {
		for (const mark of ['', 'a b', 'x'.repeat(11), '\u0002']) expectRefused(load('rich-runs.doc'), (d) => d.addFootnote(1, 'x', mark), 'invalid-note-mark');
	});
});

describe('DOC lists and styles', () => {
	it('adds lists and instances with their own numbers', () => {
		const doc = open('rich-runs.doc');
		const numbers = doc.addList({ levels: [{ text: '(%1)', numberFormat: 1 }] }), bullets = doc.addList({ bullets: true });
		const again = doc.addListInstance(numbers.list!);
		again.overrideLevel(0, { startAt: 7 });
		again.overrideLevel(2, { text: '%3)', character: { bold: true } });
		again.overrideLevel(0, { alignment: 'right' });
		[numbers, again, bullets].forEach((list, i) => doc.paragraphs[i]!.setFormat({ ilfo: list.ilfo, ilvl: 0 }));
		const after = reopen(doc), model = readDocModel(after.serialize());
		expect(after.lists.map((l) => [l.levels.length, l.levels[0]!.properties.text, l.levels[1]!.properties.numberFormat])).toStrictEqual([[9, '(%1)', 4], [9, '\u2022', 23]]);
		expect(after.lists[0]!.lsid).toBeLessThan(after.lists[1]!.lsid);
		expect(after.listInstances.map((x) => [x.list, x.overrides.map((o) => o.level)])).toStrictEqual([[0, []], [1, []], [0, [0, 2]]]);
		expect(after.listInstances[2]!.overrides[0]!.definition).toMatchObject({ startAt: 7, alignment: 'right', text: '(%1)' });
		expect(after.listInstances[2]!.overrides[1]!.definition).toMatchObject({ text: '%3)', character: { bold: true } });
		expect(model.lists.overrides).toHaveLength(3);
		again.overrideLevel(0, null);
		expect(again.overrides.map((o) => o.level)).toStrictEqual([2]);
	});

	it('keeps the lists of a file sorted and unchanged when one is added', () => {
		const doc = open('formatting-lists.doc'), before = doc.lists.map((l) => l.levels.map((x) => x.properties));
		doc.addList();
		const after = reopen(doc), ids = after.lists.map((l) => l.lsid);
		expect(after.lists.slice(0, -1).map((l) => l.levels.map((x) => x.properties))).toStrictEqual(before);
		expect(ids).toStrictEqual([...ids].sort((a, b) => a - b));
		expectRefused(load('formatting-lists.doc'), (d) => d.listInstances[0]!.overrideLevel(9, { startAt: 1 }), 'unknown-list-level');
		expectRefused(load('formatting-lists.doc'), (d) => d.addListInstance(99), 'unknown-list');
	});

	it('adds styles and changes a table style', () => {
		const doc = open('table-style.doc');
		const own = doc.addStyle({ name: 'Own', character: { bold: true, font: 'Georgia' }, paragraph: { alignment: 'center' }, next: 0 });
		const child = doc.addStyle({ name: 'Child', basedOn: own.istd, character: { italic: true } });
		const letters = doc.addStyle({ name: 'Letters', type: 'character', character: { color: 'FF0000' } });
		doc.paragraphs.at(-1)!.setFormat({ styleId: child.istd });
		const table = doc.styles.find((s) => s.type === 'table' && s.name === 'My Table')!;
		table.setFormat({ character: { bold: null, color: '00FF00' }, paragraph: { alignment: 'right' } });
		const after = reopen(doc), named = (name: string) => after.styles.find((s) => s.name === name)!;
		expect([named('Child').basedOn, named('Letters').type]).toStrictEqual([own.istd, 'character']);
		expect(after.paragraphs.at(-1)!.format).toMatchObject({ alignment: 'center' });
		expect(named('My Table').paragraph).toMatchObject({ alignment: 'right' });
		expect(named('My Table').character.bold).toBeUndefined();
		expect(letters.istd).toBe(after.styles.at(-1)!.istd);
		expectRefused(load('table-style.doc'), (d) => d.addStyle({ name: 'my table' }), 'style-exists');
		expectRefused(load('table-style.doc'), (d) => d.addStyle({ name: 'x', basedOn: 10 }), 'unknown-style');
	});
});

describe('built-in styles', () => {
	it('gives a style with a built-in name its identifier and a look to start from', () => {
		const doc = createDoc();
		const title = doc.addStyle({ name: 'title', character: { color: 'FF0000' } });
		const list = doc.addStyle({ name: 'List Number 2' });
		doc.paragraphs[0]!.text = 'T\none';
		doc.paragraphs[0]!.setFormat({ styleId: title.istd });
		doc.paragraphs[1]!.setFormat({ styleId: list.istd });
		const after = reopen(doc);
		expect(after.styles.find((s) => s.istd === title.istd)).toMatchObject({ name: 'Title', basedOn: 0 });
		expect(readDocModel(doc.serialize())!.styles[title.istd]).toMatchObject({ sti: 62, builtIn: true, next: 0 });
		expect(after.stories[0]!.paragraphs[0]!.runs[0]!.format).toMatchObject({ sizePt: 28, color: 'FF0000' });
		expect(after.paragraphs[1]!.format).toMatchObject({ ilfo: 1, ilvl: 0 });
		expectRefused(createDoc().serialize(), (d) => d.addStyle({ name: 'Strong', type: 'paragraph' }), 'unsupported-style-type');
	});

	it('writes all of them, once, also under a password', () => {
		const doc = createDoc({ builtInStyles: true });
		const bytes = doc.serialize({ password: 'p' });
		expect(doc.serialize().length).toBeLessThan(40_000);
		const after = parseDoc(bytes, { password: 'p' });
		const names = after.styles.map((s) => s.name);
		expect(new Set(names).size).toBe(names.length);
		expect(names.length).toBe(121);
		expect(names).toEqual(expect.arrayContaining(['TOC 9', 'List Bullet 5', 'Table Grid', 'Footnote Text', 'Book Title']));
		after.addFootnote(0, 'Note');
		expect(after.footnotes[0]!.paragraphs[0]!.format.styleId).toBe(after.styles.find((s) => s.name === 'Footnote Text')!.istd);
		const revision = after.revision;
		after.addBuiltInStyles();
		expect(after.styles).toHaveLength(121);
		expect(after.revision).toBeLessThanOrEqual(revision + 1);
		expect(readDocModel(doc.serialize())!.warnings).toEqual([]);
	}, 30_000);
});

describe('DOC templates with AutoText', () => {
	it('edits the body and keeps the entries and what they share', () => {
		const doc = open('autotext.dot');
		doc.paragraphs[0]!.text = 'Changed body\nSecond';
		doc.paragraphs[0]!.setCharacterFormat({ bold: true });
		// Its stylesheet ends with empty entries.
		expect(doc.addStyle({ name: 'Added' }).istd).toBe(15);
		const after = reopen(doc);
		expect(after.paragraphs.map((p) => p.text)).toStrictEqual(['Changed body', 'Second']);
		const pairs = (bytes: Uint8Array) => {
			const { word, table, fib } = openStoryContext(bytes), v = new DataView(word.buffer, word.byteOffset, word.byteLength);
			const at = v.getUint16(8, true) * 512;
			const pair = (base: number, i: number) => [v.getUint32(base + fib.fibRgFcLcbOffset + i * 8, true), v.getUint32(base + fib.fibRgFcLcbOffset + i * 8 + 4, true)] as const;
			const names = pair(at, 9);
			return { shared: [12, 13].map((i) => [pair(0, i), pair(at, i)]), names: table.slice(names[0], names[0] + names[1]) };
		};
		const now = pairs(doc.serialize());
		for (const [own, theirs] of now.shared) expect(theirs).toStrictEqual(own);
		expect(now.names.length).toBeGreaterThan(20);
		expect(now.names).toStrictEqual(pairs(load('autotext.dot')).names);
	});
});
