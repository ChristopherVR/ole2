import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { concatBytes, splitPrls } from '../src/doc-edit-prl.js';
import { rewriteFormatting } from '../src/doc-edit-revisions.js';
import { openEditSource, readBlock } from '../src/doc-edit-source.js';
import { DocDocument, UnsupportedOle2EditError, createDoc, parseDoc, readDocModel } from '../src/index.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(fixture(name));
const who = { author: 'Reviewer', date: '2026-01-02T03:04' };
const main = (d: DocDocument) => d.stories[0]!.text;

/** Text and resolved formatting of every story, with neighbouring equal runs joined. */
function look(d: DocDocument): unknown {
	const plain = (o: object | undefined) => JSON.stringify(Object.entries(o ?? {})
		.filter(([key, v]) => v !== undefined && v !== false && v !== 0 && key !== 'fontIds' && !(key === 'color' && v === 'auto') && !(key === 'alignment' && v === 'left') && !(key === 'tabs' && !v.length)).sort());
	return d.stories.map((s) => s.paragraphs.map((p) => {
		const runs: [string, string][] = [];
		for (const r of p.runs) {
			const key = plain(r.format);
			if (runs.at(-1)?.[0] === key) runs.at(-1)![1] += r.text;
			else runs.push([key, r.text]);
		}
		return [p.text, plain(p.format), runs];
	}));
}

/** The recorded edit must accept to the plain edit and reject to the original. */
function expectRecorded(bytes: Uint8Array, edit: (d: DocDocument) => void): DocDocument {
	const before = look(new DocDocument(bytes));
	const plain = new DocDocument(bytes);
	edit(plain);
	const recorded = new DocDocument(bytes);
	recorded.recordChanges = who;
	edit(recorded);
	const saved = recorded.serialize();
	expect(readDocModel(saved).warnings).toEqual(readDocModel(bytes).warnings);
	const accepted = new DocDocument(saved), rejected = new DocDocument(saved);
	accepted.acceptAllRevisions();
	rejected.rejectAllRevisions();
	expect(accepted.revisions).toHaveLength(0);
	expect(rejected.revisions).toHaveLength(0);
	expect(look(accepted)).toEqual(look(plain));
	expect(look(rejected)).toEqual(before);
	return new DocDocument(saved);
}

const sample = () => {
	const d = createDoc();
	d.paragraphs[0]!.text = 'Alpha beta gamma\rSecond line\rThird line\rLast line';
	d.paragraphs[1]!.setFormat({ alignment: 'center', tabs: [{ positionTwips: 1000, alignment: 'left', leader: 'none' }] });
	d.paragraphs[2]!.setCharacterFormat({ bold: true, sizePt: 20, color: 'FF0000', font: 'Arial' });
	d.paragraphs[3]!.insertTableBefore({ rows: 3, columns: 2, texts: [['a1', 'a2'], ['b1', 'b2'], ['c1', 'c2']] });
	return d.serialize();
};

describe('reading tracked changes', () => {
	it('lists the changes Word lists', () => {
		const d = open('tracked-changes');
		expect(d.trackChanges).toBe(true);
		expect(d.revisions.map((r) => [r.type, r.story, r.cpStart, r.cpEnd])).toEqual([
			['characterFormat', 'main', 0, 1], ['sectionFormat', 'main', 0, 95], ['insert', 'main', 1, 2], ['characterFormat', 'main', 2, 3],
			['insert', 'main', 3, 6], ['characterFormat', 'main', 6, 9], ['insert', 'main', 10, 14], ['delete', 'main', 14, 18],
			['delete', 'main', 31, 53], ['paragraphFormat', 'main', 31, 53], ['insert', 'main', 63, 66], ['delete', 'main', 66, 68],
			['delete', 'main', 73, 80], ['insert', 'main', 87, 90], ['insert', 'footnotes', 95, 106],
		]);
		expect(new Set(d.revisions.map((r) => r.author))).toEqual(new Set(['Test User']));
		expect(d.revisions[7]).toMatchObject({ text: 'beta', date: '2026-12-22T12:21:00' });
		expect(open('structure-notes').revisions).toEqual([]);
	});

	it('shows formatting before and after, and the new style of a paragraph', () => {
		const d = open('tracked-formatting');
		const [style, bold] = d.revisions;
		expect(style!.after).toMatchObject({ styleId: 1 });
		expect(d.paragraphs[0]!.format.styleId).toBe(1);
		expect(bold!.before).toMatchObject({ bold: true });
		expect(bold!.after).toMatchObject({ bold: false });
	});
});

describe('accepting and rejecting', () => {
	// The expected texts are those of Word's own AcceptAll and RejectAll on this file.
	const accepted = 'A\u0002lX\rYpha BETA gamma delta\rThird one\rnew\u0007c2\u0007\u0007c5\u0007c6\u0007\u0007\u0007\u0007\u0007Last';
	const rejected = 'Alpha beta gamma delta\rSecond paragraph here\rThird one\rc1\u0007c2\u0007\u0007c3\u0007c4\u0007\u0007c5\u0007c6\u0007\u0007Last';

	it.each([[true, accepted], [false, rejected]] as const)('settles everything at once and one by one (accept: %s)', (accept, text) => {
		const all = open('tracked-changes');
		if (accept) all.acceptAllRevisions();
		else all.rejectAllRevisions();
		expect(main(all)).toBe(text);
		expect(all.footnotes).toHaveLength(accept ? 1 : 0);
		expect(new DocDocument(all.serialize()).revisions).toHaveLength(0);
		const single = open('tracked-changes');
		for (let i = 0; i < 20 && single.revisions.length; i++) single.revisions[0]![accept ? 'accept' : 'reject']();
		expect(look(single)).toEqual(look(all));
	}, 30_000);

	it('settles style, tab and list changes', () => {
		const yes = open('tracked-formatting'), no = open('tracked-formatting');
		yes.acceptAllRevisions();
		no.rejectAllRevisions();
		expect(yes.paragraphs.map((p) => p.format.styleId)).toEqual([1, 0, 0, 0, 0, 0, 0]);
		expect(yes.paragraphs[4]!.format.indentLeftTwips).toBe(720);
		expect(no.paragraphs[0]!.format.styleId).toBe(0);
		expect(no.paragraphs[2]!.format.alignment).toBe('center');
		expect(no.paragraphs[5]!.format.tabs ?? []).toEqual([]);
		expect(no.paragraphs[6]!.format.ilfo ?? 0).toBe(0);
	});

	it('expires handles of settled changes', () => {
		const d = open('tracked-changes');
		const [first, , second] = d.revisions;
		first!.accept();
		second!.reject();
		expect(d.footnotes).toHaveLength(0);
		const bytes = d.serialize();
		expect(() => second!.accept()).toThrow('stale-revision');
		expect(d.serialize()).toEqual(bytes);
	});
});

describe('recording changes', () => {
	it.each<[string, (d: DocDocument) => void, string[]]>([
		['a word', (d) => { d.paragraphs[0]!.text = 'Alpha BETA gamma'; }, ['insert BETA', 'delete beta']],
		['text over paragraphs', (d) => d.replaceRange(3, 20, 'x\ry\rz'), ['insert x\ry\rz', 'delete ha beta gamma\rSec']],
		['paragraphs', (d) => { d.paragraphs[1]!.remove(); d.paragraphs[0]!.insertBefore('first'); }, ['insert first\r', 'delete Second line\r']],
		['cells', (d) => { d.tables[0]!.rows[0]!.cells[0]!.text = 'new'; }, ['insert new', 'delete a1']],
		['a deleted row', (d) => d.tables[0]!.rows[1]!.remove(), ['delete b1\u0007b2\u0007\u0007']],
		['a new row', (d) => d.tables[0]!.rows[1]!.insertAfter(['n1', 'n2']), ['insert n1\u0007n2\u0007\u0007']],
		['a deleted table', (d) => d.tables[0]!.remove(), ['delete a1\u0007a2\u0007\u0007b1\u0007b2\u0007\u0007c1\u0007c2\u0007\u0007']],
		['a footnote', (d) => { d.addFootnote(5, 'a note'); }, ['insert \u0002', 'insert \u0002 a note']],
		['a section break', (d) => { d.addSectionBreak(17); }, ['insert \u000c']],
	])('%s', (_, edit, expected) => {
		const d = expectRecorded(sample(), edit);
		expect(d.revisions.map((r) => `${r.type} ${r.text}`)).toEqual(expected);
		expect(d.revisions[0]).toMatchObject({ author: 'Reviewer', date: '2026-01-02T03:04:00' });
	}, 30_000);

	it('formatting, with what the style says in place of removed properties', () => {
		const d = expectRecorded(sample(), (x) => {
			x.paragraphs[0]!.setFormat({ alignment: 'right', indentLeftTwips: 720 });
			x.formatRange(6, 10, { bold: true });
			x.paragraphs[1]!.setFormat({ alignment: null, tabs: null });
			x.paragraphs[2]!.setCharacterFormat({ bold: null, sizePt: null, color: null, font: null });
		});
		expect(d.revisions.map((r) => r.type)).toEqual(['paragraphFormat', 'characterFormat', 'paragraphFormat', 'characterFormat']);
		expectRecorded(sample(), (x) => x.paragraphs[1]!.setFormat({ styleId: 2 }));
		expectRecorded(sample(), (x) => x.paragraphs[1]!.setFormat({ tabs: [{ positionTwips: 2000, alignment: 'right', leader: 'dot' }] }));
	}, 30_000);

	it('a link around text, whose text Word would otherwise lose on rejecting', () => {
		const d = expectRecorded(sample(), (x) => { x.addHyperlink(17, 23, { url: 'https://example.com/' }); });
		expect(d.revisions.map((r) => r.type)).toEqual(['insert', 'delete']);
		const linked = new DocDocument(sample());
		linked.addHyperlink(17, 23, { url: 'https://example.com/' });
		expectRecorded(linked.serialize(), (x) => x.fields[0]!.unlink());
	}, 30_000);

	it('removes for good what the same author added', () => {
		const d = new DocDocument(sample());
		d.recordChanges = who;
		d.replaceRange(5, 5, ' extra');
		d.replaceRange(5, 11, '');
		expect(d.revisions).toHaveLength(0);
		d.replaceRange(5, 5, ' extra');
		d.recordChanges = { author: 'Another', date: '2026-02-03T04:05' };
		d.replaceRange(5, 11, '');
		expect(d.revisions.map((r) => [r.type, r.author])).toEqual([['insert', 'Reviewer'], ['delete', 'Another']]);
	});

	it('makes changes Word does not track directly', () => {
		const d = new DocDocument(sample());
		d.recordChanges = who;
		d.addComment(0, 5, 'Why?', { author: 'X' });
		d.addComment(0, 5, 'And?', { author: 'X' });
		d.comments[0]!.remove();
		d.addBookmark('here', 0, 5);
		expect(d.revisions).toHaveLength(0);
		d.recordChanges = undefined;
		d.replaceRange(0, 0, 'x');
		expect(d.revisions).toHaveLength(0);
	});

	it('records columns and removed shapes as Word 16 does', () => {
		const d = open('tracked-columns'), word = open('tracked-columns-result');
		d.recordChanges = who;
		const [end, percent, auto, narrow, sized, last] = d.tables;
		end!.insertColumn(3);
		percent!.insertColumn(1);
		auto!.insertColumn(3);
		narrow!.deleteColumn(1);
		sized!.setColumnWidths([sized!.columnWidths[0]!, 1200, sized!.columnWidths[2]!]);
		last!.deleteColumn(1);
		d.shapes[0]!.remove();
		d.comments[0]!.remove();
		// Width of the table and edges of its cells, before and after what was tracked.
		const rows = (x: DocDocument) => {
			const src = openEditSource(x.getBytes());
			return src.paragraphs.map((p) => readBlock(src, p.cpStart, p.cpEnd).paragraphs[0]!).map((p) => splitPrls((p.expanded ?? p).grpprl)).filter((l) => l.some((p) => p.opcode === 0x2417)).map((l) => {
				const wall = l.findIndex((p) => p.opcode === 0x3668), at = wall < 0 ? l.length : wall;
				return [l.slice(0, at), l.slice(at)].map((half) => [0xf614, 0xd608].map((op) => half.filter((p) => p.opcode === op).at(-1)?.bytes)
					.map((b, i) => b && (i ? b.slice(4, 7 + b[4]! * 2) : b).join()));
			});
		};
		expect(rows(d)).toEqual(rows(word));
		expect(d.revisions.map((r) => [r.type, r.cpStart])).toEqual(word.revisions.map((r) => [r.type, r.cpStart]));
		expect([d.shapes.length, d.comments.length]).toEqual([word.shapes.length, word.comments.length]);
		expect(d.stories.map((s) => s.text)).toEqual(word.stories.map((s) => s.text));
		for (const x of [d, word]) x.acceptAllRevisions();
		expect(rows(d)).toEqual(rows(word));
		expect(d.shapes).toHaveLength(0);
	});

	it('tracks text put into a new column', () => {
		const d = open('tracked-columns');
		d.recordChanges = who;
		d.tables[0]!.insertColumn(1, { texts: ['new', ''] });
		expect(d.revisions.filter((r) => r.type === 'insert').map((r) => [r.text, r.author])).toEqual([['new', 'Reviewer']]);
		d.rejectAllRevisions();
		expect(d.tables[0]!.rows.map((r) => r.cells.map((c) => c.text))).toEqual([['11', '', '12', '13'], ['21', '', '22', '23']]);
	});

	it('refuses bad authors and leaves the document alone', () => {
		const d = new DocDocument(sample());
		const bytes = d.serialize();
		expect(() => { d.recordChanges = { author: '' }; }).toThrow(UnsupportedOle2EditError);
		expect(() => { d.recordChanges = { author: 'A', date: 'yesterday' }; }).toThrow('invalid-date');
		expect(d.recordChanges).toBeUndefined();
		expect(d.serialize()).toEqual(bytes);
	});

	/** Layout without what only tells how it is stored. */
	const layout = (d: DocDocument) => JSON.parse(JSON.stringify([
		d.sections.map((x) => x.format), d.tables.map((t) => [t.styleId, t.styleOptions, t.rows.map((r) => [r.format, r.cells.map((c) => c.format)])]),
		d.shapes.map((x) => [x.cp, x.text]), d.comments.map((c) => [c.author, c.text]),
	], (key, value: unknown) => (key === 'sprms' ? undefined : value))) as unknown;
	const line = { type: 1, widthPt: 1, color: 'FF0000' };

	it.each<[string, string[], (d: DocDocument) => void]>([
		['page setup', ['sectionFormat'], (d) => d.sections[0]!.setFormat({ marginLeftTwips: 2000, columnCount: 2, orientation: 'landscape', pageNumberStart: 4 })],
		['row height and header', ['rowFormat'], (d) => d.tables[0]!.rows[1]!.setFormat({ heightTwips: 900, isHeader: true, alignment: 'center' })],
		['cell borders and shading', ['rowFormat'], (d) => d.tables[0]!.rows[0]!.cells[1]!.setFormat({ shading: { pattern: 0, background: 'FFFF00' }, borders: { top: line }, verticalAlign: 'center' })],
		['a shape', ['insert'], (d) => { d.addShape(2, { type: 'rectangle' }); }],
		['a text box', ['insert', 'insert'], (d) => { d.addTextBox(2, 'boxed'); }],
	])('records %s and settles it either way', (_, types, edit) => {
		const bytes = sample(), plain = new DocDocument(bytes);
		edit(plain);
		const saved = expectRecorded(bytes, edit);
		expect(saved.revisions.map((r) => r.type)).toEqual(types);
		expect(new Set(saved.revisions.map((r) => r.author))).toEqual(new Set(['Reviewer']));
		const accepted = new DocDocument(saved.serialize()), rejected = new DocDocument(saved.serialize());
		accepted.acceptAllRevisions();
		rejected.rejectAllRevisions();
		expect(layout(new DocDocument(accepted.serialize()))).toEqual(layout(plain));
		expect(layout(new DocDocument(rejected.serialize()))).toEqual(layout(new DocDocument(bytes)));
	});

	it('records layout that goes back, and a second change, against the first state', () => {
		const start = new DocDocument(sample());
		start.sections[0]!.setFormat({ columnCount: 2, pageNumberStart: 3 });
		start.tables[0]!.rows[0]!.cells[0]!.setFormat({ shading: { pattern: 0, background: '00FF00' } });
		const bytes = start.serialize(), first = layout(new DocDocument(bytes));
		const d = new DocDocument(bytes);
		d.recordChanges = who;
		d.sections[0]!.setFormat({ columnCount: 1, pageNumberStart: null });
		d.sections[0]!.setFormat({ marginTopTwips: 999 });
		d.tables[0]!.rows[0]!.cells[0]!.setFormat({ shading: null });
		const now = layout(d);
		expect(d.revisions.map((r) => r.type)).toEqual(['sectionFormat', 'rowFormat']);
		const accepted = new DocDocument(d.serialize()), rejected = new DocDocument(d.serialize());
		accepted.acceptAllRevisions();
		rejected.rejectAllRevisions();
		expect(layout(accepted)).toEqual(now);
		expect(layout(rejected)).toEqual(first);
	});

	it('changes table styles, merged cells and places of shapes at once, as Word does', () => {
		const start = new DocDocument(sample());
		const grid = start.addStyle({ name: 'Table Grid' }).istd;
		start.addShape(3, { type: 'rectangle' });
		const d = new DocDocument(start.serialize());
		d.recordChanges = who;
		d.tables[0]!.setStyle(grid);
		d.shapes[0]!.setFormat({ leftTwips: 3000 });
		d.tables[0]!.rows[0]!.cells[0]!.mergeRight();
		expect(d.revisions).toEqual([]);
	});

	it('keeps comments and drawings in deleted text until the deletion is accepted, as Word does', () => {
		const start = new DocDocument(sample());
		start.addShape(3, { type: 'rectangle' });
		start.addComment(4, 8, 'remark', { author: 'A' });
		start.addTextBox(5, 'boxed');
		const saved = expectRecorded(start.serialize(), (d) => d.replaceRange(1, 14, '', { removeAnchors: true }));
		expect(saved.revisions.map((r) => [r.type, r.story])).toEqual([['delete', 'main']]);
		expect([saved.shapes.length, saved.comments.length]).toEqual([2, 1]);
		saved.acceptAllRevisions();
		expect([saved.shapes.length, saved.comments.length]).toEqual([0, 0]);
	});

	it('survives a protected save, with the switch for Word', () => {
		const d = new DocDocument(sample());
		d.recordChanges = who;
		d.trackChanges = true;
		d.paragraphs[0]!.text = 'Changed';
		const back = parseDoc(d.serialize({ password: 'p' }), { password: 'p' });
		expect(back.trackChanges).toBe(true);
		expect(back.revisions.map((r) => r.type)).toEqual(['insert', 'delete']);
		back.trackChanges = false;
		expect(back.trackChanges).toBe(false);
	});

	// Word 16 accepts and rejects the same files with the same result.
	it.each([['*', true], ['ab', true], [undefined, true], ['*', false], [undefined, false]])('settles a note with the mark %s that was added (%s) or deleted', (mark, added) => {
		const make = () => {
			const doc = createDoc();
			doc.paragraphs[0]!.text = 'Hello world text\nSecond';
			if (!added) doc.addFootnote(8, 'note', mark);
			doc.recordChanges = { author: 'Reviewer' };
			if (added) doc.addFootnote(8, 'note', mark);
			else doc.footnotes[0]!.remove();
			return doc;
		};
		for (const accept of [true, false]) {
			const doc = make();
			expect(doc.revisions.map((r) => r.type)).toContain(added ? 'insert' : 'delete');
			if (accept) doc.acceptAllRevisions();
			else doc.rejectAllRevisions();
			expect([doc.footnotes.length, doc.revisions.length]).toStrictEqual([accept === added ? 1 : 0, 0]);
			expect(doc.paragraphs[0]!.text).toBe(`Hello wo${accept === added ? mark ?? '\u0002' : ''}rld text`);
			expect(readDocModel(doc.serialize())!.warnings).toStrictEqual([]);
		}
	});

	it('deletes several rows of a table at once', () => {
		const doc = createDoc();
		doc.paragraphs[0]!.insertTableBefore({ rows: 4, columns: 2, texts: [['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h']] });
		doc.recordChanges = { author: 'Reviewer' };
		doc.tables[0]!.rows[0]!.remove();
		doc.tables[0]!.rows[1]!.remove();
		doc.acceptAllRevisions();
		expect(doc.tables[0]!.rows.map((r) => r.cells.map((c) => c.text))).toStrictEqual([['e', 'f'], ['g', 'h']]);
	});
});

describe('tracked numbers of Word 97 and 2000', () => {
	/** NumRM: whether there was a number before, the author and the time. */
	const mark = (before: number) => {
		const b = new Uint8Array(131);
		b.set([0x45, 0xc6, 128, before]);
		b.set([0x71, 0xa3, 0x43, 0x26], 7);
		return b;
	};
	const marked = (listed: boolean, before: number) => {
		const d = createDoc();
		d.replaceRange(0, 0, 'one\rtwo\rthree');
		if (listed) d.paragraphs[1]!.setFormat({ ilfo: d.addList({ levels: [{ text: '%1.' }] }).ilfo, ilvl: 0 });
		const s = openEditSource(d.getBytes());
		return new DocDocument(rewriteFormatting(s, 4, 8, (g) => g, (p) => {
			const full = p.expanded ?? p;
			return { length: p.length, istd: full.istd, grpprl: concatBytes([full.grpprl, mark(before)]) };
		}).bytes);
	};

	it.each<[string, boolean, number, 'added' | 'removed']>([['a new number', true, 0, 'added'], ['a number that went', false, 1, 'removed']])('lists %s, and settles it either way with the paragraph as it is', (_, listed, before, numbering) => {
		for (const settle of ['accept', 'reject'] as const) {
			const d = marked(listed, before);
			expect(d.revisions.map((r) => [r.type, r.numbering, r.text, r.date])).toEqual([['paragraphFormat', numbering, 'two\r', '2000-03-20T13:49:00']]);
			d.revisions[0]![settle]();
			const after = new DocDocument(d.getBytes());
			expect(after.revisions).toEqual([]);
			expect(Boolean(after.paragraphs[1]!.format.ilfo)).toBe(listed);
		}
	});

	it('does not list a number that may have stayed the same', () => {
		expect(marked(true, 1).revisions).toEqual([]);
		expect(marked(false, 0).revisions).toEqual([]);
	});
});
