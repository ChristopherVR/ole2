import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, buildClxBytes, openStoryContext, readDocFib, readDocFormatting, readDocModel, readDocObjects, readDocStructure, unwrapDocBytes } from '../src/index.js';
import { shiftCpTables } from '../src/doc-edit-cp.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());
const texts = (doc: DocDocument) => doc.stories.map((s) => s.text);

/** Append a table and point a FIB pair at it. */
function withTable(name: string, index: number, bytes: Uint8Array): Uint8Array {
	const cfb = unwrapDocBytes(load(name))!, word = cfb.wordDocBytes.slice(), fib = readDocFib(word);
	const table = new Uint8Array(cfb.tableBytes.length + bytes.length);
	table.set(cfb.tableBytes);
	table.set(bytes, cfb.tableBytes.length);
	const view = new DataView(word.buffer, word.byteOffset);
	view.setUint32(fib.fibRgFcLcbOffset + index * 8, cfb.tableBytes.length, true);
	view.setUint32(fib.fibRgFcLcbOffset + index * 8 + 4, bytes.length, true);
	return cfb.rewrap(word, table);
}

function plc(cps: number[], data: number[]): Uint8Array {
	const out = new Uint8Array(cps.length * 4 + data.length);
	const view = new DataView(out.buffer);
	cps.forEach((cp, i) => view.setInt32(i * 4, cp, true));
	out.set(data, cps.length * 4);
	return out;
}

describe('DOC text edits in every story', () => {
	it('moves references, note text, comments and separators when text before them grows or shrinks', () => {
		const doc = open('structure-notes'), before = readDocStructure(doc.serialize());
		const [body] = doc.paragraphs;
		body!.text = `Longer start ${body!.text}`;
		let now = readDocStructure(doc.serialize());
		for (const key of ['footnotes', 'endnotes', 'comments'] as const) {
			expect(now[key].map((n) => n.refCp)).toStrictEqual(before[key].map((n) => n.refCp + 13));
			expect(now[key].map((n) => n.range.text)).toStrictEqual(before[key].map((n) => n.range.text));
		}
		expect(now.noteSeparators).toMatchObject({ footnoteSeparator: { text: before.noteSeparators!.footnoteSeparator.text } });
		body!.text = body!.text.slice(13);
		now = readDocStructure(doc.serialize());
		expect(now.footnotes.map((n) => n.refCp)).toStrictEqual(before.footnotes.map((n) => n.refCp));
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
	});

	it('edits footnotes, endnotes and comments and keeps their automatic marks', () => {
		const doc = open('structure-notes'), body = doc.paragraphs[0]!.text;
		doc.footnotes[0]!.text = 'Rewritten footnote of another length';
		doc.footnotes[1]!.paragraphs[0]!.insertAfter('Second paragraph of the second footnote');
		doc.endnotes[1]!.text = '\u0002 E';
		doc.comments[0]!.text = 'New comment\nwith two lines';
		const read = again(doc);
		expect(read.footnotes.map((n) => n.text)).toStrictEqual(['\u0002 Rewritten footnote of another length', '\u0002 Second footnote text\rSecond paragraph of the second footnote']);
		expect(read.endnotes.map((n) => n.text)).toStrictEqual(['\u0002 First endnote text', '\u0002 E']);
		expect(read.comments.map((c) => [c.author, c.text])).toStrictEqual([['Alice Author', '\u0005New comment\rwith two lines'], ['Bob Builder', '\u0005Second comment text']]);
		expect(read.paragraphs[0]!.text).toBe(body);
	});

	it('edits headers and footers, keeps the others, and creates one the section did not have', () => {
		const doc = open('structure-headers'), slots = doc.headersFooters;
		const target = slots.find((h) => h.section === 0 && h.kind === 'header' && h.variant === 'default')!;
		const created = slots.find((h) => h.section === 1 && h.kind === 'footer' && h.variant === 'default')!;
		expect([created.inherited, created.empty, created.text]).toStrictEqual([true, true, '']);
		target.text = 'Odd header, first section\rsecond line';
		created.text = 'Footer of section two';
		const read = again(doc).headersFooters;
		const before = open('structure-headers').headersFooters;
		read.forEach((h, i) => {
			const expected = slots[i] === target ? 'Odd header, first section\rsecond line' : slots[i] === created ? 'Footer of section two' : before[i]!.text;
			expect([h.section, h.kind, h.variant, h.text]).toStrictEqual([before[i]!.section, before[i]!.kind, before[i]!.variant, expected]);
		});
		expect(created.inherited).toBe(false);
		expect(created.paragraphs).toHaveLength(1);
		expect(readDocStructure(doc.serialize()).sections.map((s) => s.end)).toStrictEqual(readDocStructure(load('structure-headers')).sections.map((s) => s.end));
	});

	it('edits text boxes without moving their shapes', () => {
		const doc = open('structure-textbox'), before = readDocStructure(doc.serialize()).textboxes;
		doc.textBoxes[0]!.text = 'One\rtwo\rthree';
		doc.textBoxes[1]!.paragraphs[0]!.insertBefore('Lead');
		const boxes = readDocStructure(doc.serialize()).textboxes;
		expect(again(doc).textBoxes.map((t) => t.text)).toStrictEqual(['One\rtwo\rthree', 'Lead\rText box two']);
		expect(boxes.map((b) => [b.shapeId, b.anchorCp, b.rectTwips])).toStrictEqual(before.map((b) => [b.shapeId, b.anchorCp, b.rectTwips]));
	});

	it('changes field results and instructions and shifts the fields after them', () => {
		const doc = open('objects'), fields = doc.fields, before = fields.map((f) => [f.kind, f.instruction, f.result]);
		const seq = fields.findIndex((f) => f.kind === 'seq'), link = fields.findIndex((f) => f.kind === 'hyperlink');
		fields[seq]!.result = '12345';
		fields[link]!.instruction = 'HYPERLINK "https://example.org/"';
		const read = again(doc).fields.map((f) => [f.kind, f.instruction, f.result]);
		before[seq]![2] = '12345';
		before[link]![1] = 'HYPERLINK "https://example.org/"';
		expect(read).toStrictEqual(before);
		expect(doc.fields[link]!.details).toMatchObject({ url: 'https://example.org/' });
		expectRefused(load('objects'), (d) => { d.fields[link]!.instruction = 'QUOTE "x"'; }, 'field-type');
		expectRefused(load('objects'), (d) => { d.fields[link]!.instruction = 'HYPERLINK "a"\r'; }, 'invalid-text');
	});

	it('keeps pictures, shapes and embedded objects reachable after earlier text moves', () => {
		const doc = open('objects'), before = readDocObjects(doc.serialize());
		doc.paragraphs[0]!.insertBefore('A new first paragraph');
		const now = readDocObjects(doc.serialize());
		expect(now.inlinePictures.map((p) => p.cp)).toStrictEqual(before.inlinePictures.map((p) => p.cp + 22));
		expect(now.floatingShapes.map((s) => [s.spid, s.cp])).toStrictEqual(before.floatingShapes.map((s) => [s.spid, s.cp + 22]));
		expect(now.oleObjects.map((o) => o.storageName)).toStrictEqual(before.oleObjects.map((o) => o.storageName));
	});

	it('inserts and removes paragraphs with their neighbours\' formatting and keeps handles on the same text', () => {
		const doc = open('paragraph-alignment'), [first, second, third] = doc.paragraphs;
		second!.insertAfter('Copy of the centred one\ranother');
		expect(doc.paragraphs.map((p) => p.format.alignment)).toStrictEqual([first!.format.alignment, 'center', 'center', 'center', third!.format.alignment]);
		expect(doc.paragraphs[4]).toBe(third);
		expect(third!.index).toBe(4);
		first!.insertBefore('Top', { paragraphFormat: { alignment: 'right' }, characterFormat: { bold: true } });
		expect(readDocFormatting(doc.serialize()).paragraphs[0]).toMatchObject({ text: 'Top', props: { alignment: 'right' }, runs: [{ text: 'Top', props: { bold: true } }] });
		second!.remove();
		third!.remove();
		expect(() => second!.text).toThrow('stale-paragraph');
		expect(again(doc).paragraphs.map((p) => p.text)).toStrictEqual(['Top', first!.text, 'Copy of the centred one', 'another']);
		expect(Object.isFrozen(doc.paragraphs)).toBe(true);
	});

	it('gives the last main paragraph the same formatting as the closing mark that Word reads it from', () => {
		const doc = open('structure-notes');
		doc.paragraphs[0]!.setFormat({ alignment: 'center' });
		const ctx = openStoryContext(doc.serialize());
		const mark = ctx.runAt('papx', ctx.fcAt(ctx.text.length - 1)!)!;
		expect(ctx.text.endsWith('\r')).toBe(true);
		expect([...mark.grpprl]).toStrictEqual([0x61, 0x24, 1]);
	});

	it('moves section boundaries and keeps each section\'s page layout', () => {
		const doc = open('structure-sections'), before = readDocStructure(doc.serialize()).sections;
		doc.replaceRange(3, 5, 'XXXX\rYY');
		const now = readDocStructure(doc.serialize()).sections;
		expect(now.map((s) => s.end)).toStrictEqual(before.map((s) => s.end + 5));
		const layout = ({ start: _start, end: _end, ...page }: (typeof now)[number]) => page;
		expect(now.map(layout)).toStrictEqual(before.map(layout));
	});

	it('refuses to remove half of a structure and leaves the document untouched', () => {
		const at = (name: string, ch: string) => open(name).stories[0]!.text.indexOf(ch);
		const cases: Array<[string, (d: DocDocument) => void, string]> = [
			['structure-notes', (d) => d.replaceRange(at('structure-notes', '\u0002'), at('structure-notes', '\u0002') + 1, ''), 'note-reference'],
			['structure-notes', (d) => d.replaceRange(at('structure-notes', '\u0005'), at('structure-notes', '\u0005') + 1, ''), 'comment-reference'],
			['structure-textbox', (d) => d.replaceRange(at('structure-textbox', '\b'), at('structure-textbox', '\b') + 1, ''), 'drawing-anchor'],
			['structure-sections', (d) => d.replaceRange(at('structure-sections', '\f'), at('structure-sections', '\f') + 1, ''), 'container-mark'],
			['structure-table-simple', (d) => d.replaceRange(at('structure-table-simple', '\u0007'), at('structure-table-simple', '\u0007') + 1, ''), 'table-mark'],
			['main-field', (d) => d.replaceRange(at('main-field', '\u0013'), at('main-field', '\u0013') + 1, ''), 'field-structure'],
			['main-field', (d) => d.replaceRange(0, 1, 'a\u0007'), 'invalid-text'],
			['main-field', (d) => d.replaceRange(5, 2, ''), 'invalid-range'],
			['main-field', (d) => d.replaceRange(0, 1e6, ''), 'invalid-range'],
		];
		for (const [name, edit, reason] of cases) expectRefused(load(name), edit, reason);
		const single = open('structure-notes');
		expect(() => single.paragraphs[0]!.remove()).toThrow('only-paragraph');
		expect(single.dirty).toBe(false);
	});

	it('shifts proofing, bookmark-like and cookie tables, and refuses populated reserved tables', () => {
		const edit = { at: 5, removed: 2, inserted: 6, story: 'main', dirtyStart: 0, dirtyEnd: 26 } as const;
		const shifted = (index: number, bytes: Uint8Array) => {
			const out = shiftCpTables(openStoryContext(withTable('rich-runs', index, bytes)), [edit]).get(index);
			return out && [...new Int32Array(out.slice(0, Math.floor(out.length / 4) * 4).buffer)];
		};
		// Spelling states: the edited paragraph becomes one dirty range, later states move by four.
		expect(shifted(55, plc([0, 10, 40, 60], [7, 0, 5, 0, 7, 0]))!.slice(0, 5)).toStrictEqual([0, 30, 44, 64, (5 << 16) | 3]);
		expect(shifted(89, plc([0, 6, 40], [1, 0, 0, 0, 2, 0, 0, 0]))!.slice(0, 3)).toStrictEqual([0, 11, 44]);
		expect(shifted(116, plc([30, 60], Array<number>(10).fill(1)))!.slice(0, 2)).toStrictEqual([34, 64]);
		// Obsolete caches are dropped, not left pointing at old positions.
		expect(shiftCpTables(openStoryContext(withTable('rich-runs', 64, new Uint8Array(8))), [edit]).get(64)).toBeNull();
		const grow = (d: DocDocument) => { d.paragraphs[0]!.text = 'Growing text that needs new positions'; };
		expectRefused(withTable('rich-runs', 10, new Uint8Array(8)), grow, 'unknown-table-10');
		// So are pairs whose size [MS-DOC] says must be 0 and must be ignored.
		for (const index of [7, 14]) {
			const doc = new DocDocument(withTable('rich-runs', index, new Uint8Array(8)));
			grow(doc);
			expect(openStoryContext(doc.serialize()).pair(index).lcb).toBe(0);
		}
	});

	it('folds piece modifiers into the rewritten paragraph', () => {
		const cfb = unwrapDocBytes(load('rich-runs'))!, word = cfb.wordDocBytes.slice(), ctx = openStoryContext(load('rich-runs'));
		const clx = buildClxBytes(ctx.pieces.map((p) => ({ ...p, prm: (0x56 << 1) | (1 << 8) })), ctx.prcBytes); // Prm0: italic on
		const table = new Uint8Array(cfb.tableBytes.length + clx.length);
		table.set(cfb.tableBytes);
		table.set(clx, cfb.tableBytes.length);
		const view = new DataView(word.buffer, word.byteOffset);
		view.setUint32(ctx.fib.fibRgFcLcbOffset + 33 * 8, cfb.tableBytes.length, true);
		view.setUint32(ctx.fib.fibRgFcLcbOffset + 33 * 8 + 4, clx.length, true);
		const doc = new DocDocument(cfb.rewrap(word, table));
		expect(doc.paragraphs[0]!.runs[0]!.format!.italic).toBe(true);
		doc.paragraphs[0]!.text = 'Another first paragraph of a different length';
		expect(again(doc).paragraphs.map((p) => p.runs.every((r) => r.format!.italic === true))).toStrictEqual([true, true, true]);
	});

	it('refuses text in the empty paragraph that closes a text box, which Word would not show', () => {
		const bytes = load('structure-textbox'), { extents, text } = openStoryContext(bytes);
		const end = extents.textboxes.start + extents.textboxes.length;
		expect(text[end - 1]).toBe('\r');
		expectRefused(bytes, (d) => d.replaceRange(end - 1, end - 1, 'lost'), 'closing-paragraph');
	});

	it('stays consistent over a long series of mixed edits in every fixture story', () => {
		for (const name of ['structure-notes', 'structure-headers', 'structure-table-nested', 'objects']) {
			const doc = open(name);
			let seed = 7;
			const next = (n: number) => (seed = (seed * 48_271) % 2_147_483_647) % n;
			for (let i = 0; i < 24; i++) {
				const story = doc.stories[next(doc.stories.length)]!, paragraph = story.paragraphs[next(story.paragraphs.length)]!;
				const text = openStoryContext(doc.serialize()).text;
				const at = paragraph.cpStart + next(paragraph.cpEnd - paragraph.cpStart), end = Math.min(story.cpEnd, at + next(6));
				const value = ['', 'x', 'Ω wide', 'two\rlines'][next(4)]!, bytes = doc.serialize();
				try {
					doc.replaceRange(at, end, value);
					expect(openStoryContext(doc.serialize()).text).toBe(text.slice(0, at) + value + text.slice(end));
				} catch (error) {
					expect((error as { reason: string }).reason).toMatch(/^(container-mark|closing-paragraph|table-|field-structure|note-|comment-|drawing-)/u);
					expect(Buffer.compare(doc.serialize(), bytes)).toBe(0);
				}
			}
			expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
			expect(texts(again(doc))).toStrictEqual(texts(doc));
		}
	});
});
