import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocFormatting, readDocStructure, unwrapDocBytes } from '../src/index.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from '../src/index.js';
import { expandHugePapx } from '../src/doc-fkp-runs.js';
import { buildFkpPages, chpxBlob, papxBlob } from '../src/doc-edit-fkp.js';
import { readFkpRuns } from '../src/doc-fkp-runs.js';
import { buildBteTableBytes } from '../src/ole-document-doc-fkp.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());

describe('DOC direct formatting', () => {
	it('sets every character property on part of a run and leaves the other characters alone', () => {
		const change: DocCharacterFormatChange = {
			bold: true, italic: true, underline: 'wave', underlineColor: '00FF00', strike: true, caps: true, hidden: false, verticalAlign: 'superscript',
			sizePt: 17.5, color: '336699', highlight: 'yellow', font: { ascii: 'Brand New Font', hAnsi: 'Brand New Font', cs: 'Arial' },
			spacingTwips: -20, positionPt: 3, scalePercent: 150, kerningPt: 8,
		};
		const doc = open('rich-runs'), before = readDocFormatting(doc.serialize());
		doc.formatRange(2, 7, change);
		const after = readDocFormatting(doc.serialize()), [first] = after.paragraphs;
		expect(first!.runs.map((r) => r.text)).toStrictEqual([first!.text.slice(0, 2), first!.text.slice(2, 7), first!.text.slice(7)]);
		const { font: _font, ...plain } = change;
		expect(first!.runs[1]!.props).toMatchObject({ ...plain, fonts: { ascii: 'Brand New Font', hAnsi: 'Brand New Font', cs: 'Arial' } });
		expect(first!.runs[0]!.props).toStrictEqual(before.paragraphs[0]!.runs[0]!.props);
		expect(first!.runs[2]!.props).toStrictEqual(before.paragraphs[0]!.runs[0]!.props);
		expect(after.paragraphs.slice(1)).toStrictEqual(before.paragraphs.slice(1));
		expect(after.fonts.slice(0, -1)).toStrictEqual(before.fonts);
		// Removing the exceptions restores the inherited look and does not add the font again.
		doc.formatRange(2, 7, Object.fromEntries(Object.keys(change).map((k) => [k, null])) as DocCharacterFormatChange);
		expect(readDocFormatting(doc.serialize()).paragraphs).toStrictEqual(before.paragraphs);
		doc.formatRange(0, 1, { font: 'brand new font' });
		expect(readDocFormatting(doc.serialize()).fonts).toHaveLength(before.fonts.length + 1);
	});

	it('formats single runs through their handles and expires them', () => {
		const doc = open('rich-runs'), run = doc.paragraphs[1]!.runs[1]!;
		expect(run.format!.bold ?? false).toBe(false);
		run.setFormat!({ bold: true, color: 'auto' });
		expect(() => run.setFormat!({ bold: false })).toThrow('stale-run');
		const [cell] = doc.stories[0]!.paragraphs[1]!.runs;
		expect(cell!.directFormat.bold).toBe(true);
		cell!.text = 'Bolder';
		expect(again(doc).paragraphs[1]!.text.startsWith('Bolder')).toBe(true);
		expect(again(doc).paragraphs[1]!.runs[0]!.format!.bold).toBe(true);
	});

	it('sets and removes every paragraph property', () => {
		const change: DocParagraphFormatChange = {
			alignment: 'justify', indentLeftTwips: 720, indentRightTwips: 100, firstLineTwips: -360, spaceBeforeTwips: 60, spaceAfterTwips: 90,
			lineSpacing: { value: 300, rule: 'exact' }, keepTogether: true, keepWithNext: true, pageBreakBefore: true, widowControl: false,
			noLineNumbers: true, noAutoHyphen: true, contextualSpacing: true, bidi: false, outlineLevel: 3,
			tabs: [{ positionTwips: 2000, alignment: 'right', leader: 'dot' }, { positionTwips: 900, alignment: 'left', leader: 'none' }],
			shading: { pattern: 0, background: 'FFEE00' }, borders: { top: { type: 1, widthPt: 1, color: 'FF0000', spacePt: 2 } },
		};
		const doc = open('formatting-styles'), before = readDocFormatting(doc.serialize());
		const target = doc.stories[0]!.paragraphs[1]!;
		target.setFormat(change);
		const { borders, shading, tabs, ...plain } = change;
		expect(again(doc).stories[0]!.paragraphs[1]!.format).toMatchObject({
			...plain, tabs: [...tabs!].reverse(), shading, borders: { top: { widthPt: 1, color: 'FF0000', spacePt: 2 } },
		});
		expect(borders).toBeDefined();
		const others = (bytes: Uint8Array) => readDocFormatting(bytes).paragraphs.filter((_, i) => i !== 1);
		expect(others(doc.serialize())).toStrictEqual(others(load('formatting-styles')));
		target.setFormat(Object.fromEntries(Object.keys(change).map((k) => [k, null])) as DocParagraphFormatChange);
		expect(target.format).toStrictEqual(before.paragraphs[1]!.props);
	});

	it('applies styles by index and reports resolved formatting', () => {
		const doc = open('formatting-styles'), heading = doc.styles.find((s) => s.name.toLowerCase() === 'heading 1')!;
		const character = doc.styles.find((s) => s.type === 'character' && s.character.italic)!;
		const last = doc.stories[0]!.paragraphs.at(-1)!;
		last.setFormat({ styleId: heading.istd });
		expect([last.styleIndex, last.format.keepWithNext]).toStrictEqual([heading.istd, true]);
		doc.formatRange(last.cpStart, last.cpStart + 4, { styleId: character.istd });
		expect(readDocFormatting(doc.serialize()).paragraphs.at(-1)!.runs[0]).toMatchObject({ style: character.istd, props: character.character });
		expectRefused(load('formatting-styles'), (d) => d.paragraphs[0]!.setFormat({ styleId: character.istd }), 'invalid-formatting');
		expectRefused(load('formatting-styles'), (d) => d.formatRange(0, 1, { styleId: heading.istd }), 'invalid-formatting');
	});

	it('changes a style once for every paragraph that uses it', () => {
		const doc = open('formatting-styles'), before = readDocFormatting(doc.serialize());
		const normal = doc.styles.find((s) => s.name === 'Normal')!;
		normal.setFormat({ character: { sizePt: 13, font: 'Georgia' }, paragraph: { spaceAfterTwips: 300 } });
		const after = readDocFormatting(doc.serialize());
		expect(after.styles[normal.istd]).toMatchObject({ name: 'Normal', character: { sizePt: 13 }, paragraph: { spaceAfterTwips: 300 } });
		expect(after.paragraphs.at(-1)).toMatchObject({ props: { spaceAfterTwips: 300 }, runs: [{ props: { sizePt: 13, fonts: { ascii: 'Georgia' } } }, {}, {}] });
		expect(after.styles.filter((_, i) => i !== normal.istd)).toStrictEqual(before.styles.filter((_, i) => i !== normal.istd));
		expectRefused(load('formatting-styles'), (d) => d.styles.find((s) => s.type === 'character')!.setFormat({ paragraph: { alignment: 'center' } }), 'unsupported-style-type');
	});

	it('refuses invalid values and names without changing anything', () => {
		const character: unknown[] = [
			{ sizePt: 0.25 }, { sizePt: 5000 }, { sizePt: '12' }, { bold: 1 }, { color: 'red' }, { color: '12345' }, { highlight: 'pinkish' }, { underline: 'zigzag' },
			{ font: '' }, { font: 'x'.repeat(40) }, { font: { latin: 'Arial' } }, { styleId: 4000 }, { nonsense: true }, null, { scalePercent: 0 },
		];
		for (const change of character) expectRefused(load('rich-runs'), (d) => d.formatRange(0, 3, change as DocCharacterFormatChange), 'invalid-formatting');
		const paragraph: unknown[] = [
			{ alignment: 'middle' }, { indentLeftTwips: 1.5 }, { indentLeftTwips: 99_999 }, { lineSpacing: { value: 0, rule: 'auto' } }, { outlineLevel: 9 },
			{ ilfo: 7 }, { ilvl: 9 }, { tabs: [{ positionTwips: 1, alignment: 'left', leader: 'none' }, { positionTwips: 1, alignment: 'left', leader: 'none' }] },
			{ borders: { middle: null } }, { keepWithNext: 'yes' }, { styleId: 4000 }, { nonsense: 1 },
		];
		for (const change of paragraph) expectRefused(load('rich-runs'), (d) => d.formatParagraphs(0, 3, change as DocParagraphFormatChange), 'invalid-formatting');
		const doc = open('rich-runs');
		doc.formatRange(0, 5, {});
		doc.formatRange(0, 5, { bold: undefined });
		expect(doc.dirty).toBe(false);
	});

	it('packs many runs over several pages and shares equal exceptions', () => {
		const doc = open('rich-runs');
		doc.paragraphs[0]!.text = 'ab'.repeat(400);
		const wide = doc.paragraphs[0]!;
		for (let i = 0; i < 260; i += 2) doc.formatRange(i, i + 1, { sizePt: 5 + (i % 97), color: i.toString(16).padStart(6, '0') });
		const runs = readDocFormatting(doc.serialize()).paragraphs[0]!.runs;
		expect(runs).toHaveLength(260);
		expect(runs[258]!.props).toMatchObject({ sizePt: 5 + (258 % 97), color: '000102' });
		expect(wide.text).toBe('ab'.repeat(400));
	});

	it('round-trips property blobs of every length and refuses what a page cannot hold', () => {
		for (let n = 0; n < 160; n++) {
			const grpprl = Uint8Array.from({ length: n * 3 }, (_, i) => [0x05, 0x24, 1][i % 3]!);
			if (n * 3 > 480) continue;
			const { pages } = buildFkpPages('papx', [{ fcStart: 512, fcEnd: 600, blob: papxBlob(7, grpprl) }, { fcStart: 600, fcEnd: 700, blob: papxBlob(7, grpprl) }]);
			const word = new Uint8Array(1024 + pages.length * 512);
			pages.forEach((p, i) => word.set(p, 1024 + i * 512));
			const table = buildBteTableBytes({ fcs: pages.map((_, i) => 512 + i).concat(700), pns: pages.map((_, i) => 2 + i) });
			const runs = readFkpRuns(word, table, { fc: 0, lcb: table.length }, 'papx', { maxPages: 9, maxRuns: 99 });
			expect(runs.map((r) => [r.fcStart, r.fcEnd, r.istd, r.grpprl.length])).toStrictEqual([[512, 600, 7, n * 3], [600, 700, 7, n * 3]]);
		}
		expect(() => papxBlob(1, new Uint8Array(490))).toThrow('formatting-too-large');
		expect(() => chpxBlob(new Uint8Array(256))).toThrow('formatting-too-large');
	});

	it('follows a huge paragraph exception into the Data stream within bounds', () => {
		const run = { fcStart: 0, fcEnd: 4, istd: 0, grpprl: Uint8Array.of(0x46, 0x66, 4, 0, 0, 0) };
		const data = Uint8Array.of(0, 0, 0, 0, 7, 0, 0x00, 0x46, 9, 0, 0x05, 0x24, 1);
		expect(expandHugePapx(run, data)).toMatchObject({ istd: 9, stored: run.grpprl, grpprl: data.subarray(6) });
		expect(expandHugePapx(run, data.subarray(0, 12))).toBe(run);
		expect(expandHugePapx(run, undefined)).toBe(run);
		const loop = Uint8Array.of(0, 0, 0, 0, 6, 0, 0x46, 0x66, 4, 0, 0, 0);
		expect(expandHugePapx(run, loop).grpprl).toHaveLength(6);
	});
});

describe('DOC table cells and rows', () => {
	const grid = (doc: DocDocument) => doc.tables[0]!.rows.map((r) => r.cells.map((c) => c.text));

	it('replaces cell text of any length, with several paragraphs, in simple, merged and nested tables', () => {
		const doc = open('structure-table-simple'), before = grid(doc), cell = doc.tables[0]!.rows[1]!.cells[1]!;
		const props = readDocStructure(doc.serialize()).tables[0]!.rows.map((r) => r.props);
		cell.text = 'Much longer cell text\nin two paragraphs';
		doc.tables[0]!.rows[0]!.cells[0]!.text = '';
		before[1]![1] = 'Much longer cell text\rin two paragraphs';
		before[0]![0] = '';
		expect(grid(again(doc))).toStrictEqual(before);
		expect(cell.paragraphs.map((p) => p.endsCell)).toStrictEqual([false, true]);
		expect(readDocStructure(doc.serialize()).tables[0]!.rows.map((r) => r.props)).toStrictEqual(props);
		cell.paragraphs[1]!.remove();
		expect(cell.text).toBe('Much longer cell text');
		expect(() => cell.paragraphs[0]!.remove()).toThrow('only-paragraph');

		const nested = open('structure-table-nested'), inner = nested.tables[0]!.rows[0]!.cells.find((c) => c.tables.length > 0)!;
		inner.tables[0]!.rows[0]!.cells[0]!.text = 'inner\rtext';
		inner.paragraphs[0]!.text = 'Changed lead';
		expect(inner.tables[0]!.rows[0]!.cells[0]!.text).toBe('inner\rtext');
		expect(again(nested).tables[0]!.rows[0]!.cells[1]!.text.startsWith('Changed lead\r')).toBe(true);
		expect(nested.tables[0]!.rows).toHaveLength(open('structure-table-nested').tables[0]!.rows.length);
	});

	it('formats cells without touching their neighbours', () => {
		const doc = open('structure-table-simple'), cell = doc.tables[0]!.rows[0]!.cells[1]!;
		cell.paragraphs[0]!.setFormat({ alignment: 'right' });
		cell.paragraphs[0]!.setCharacterFormat({ bold: true });
		const cells = again(doc).tables[0]!.rows.flatMap((r) => r.cells);
		expect(cells.map((c) => c.paragraphs[0]!.format.alignment === 'right' && c.paragraphs[0]!.runs[0]!.format.bold === true)).toStrictEqual(cells.map((_, i) => i === 1));
	});

	it('inserts and deletes rows with the layout of their model and keeps handles', () => {
		const doc = open('structure-table-simple'), [table] = doc.tables, before = grid(doc), [first, second] = table!.rows;
		const layout = first!.props;
		first!.insertAfter(['new one', 'new two']);
		first!.insertBefore(['top']);
		expect(grid(again(doc))).toStrictEqual([['top', ''], before[0], ['new one', 'new two'], ...before.slice(1)]);
		expect(table!.rows[0]!.props).toStrictEqual(layout);
		expect(second!.cells[0]!.text).toBe(before[1]![0]);
		first!.remove();
		expect(() => first!.cells).toThrow('stale-row');
		expect(grid(doc)).toStrictEqual([['top', ''], ['new one', 'new two'], ...before.slice(1)]);
		expect(() => second!.insertAfter(['1', '2', '3'])).toThrow('invalid-cells');
		for (const row of [...table!.rows]) row.remove();
		expect(doc.tables).toHaveLength(0);
		expect(() => table!.rows).toThrow('stale-table');
		expect(again(doc).paragraphs.map((p) => p.text)).toContain('After table');
	});

	it('keeps a vertical merge together when rows are copied or deleted', () => {
		const spans = (d: DocDocument) => readDocStructure(d.serialize()).tables[0]!.rows.map((r) => r.cells.at(-1)!).map((c) => [c.rowSpan, c.props!.vertMerge]);
		const inserted = new DocDocument(load('structure-table-merged'));
		expect(spans(inserted)).toStrictEqual([[1, undefined], [2, 'restart'], [1, 'continue']]);
		inserted.tables[0]!.rows[1]!.insertAfter(['in', 'side']);
		inserted.tables[0]!.rows[1]!.insertBefore(['a', 'b', 'c']);
		expect(spans(inserted)).toStrictEqual([[1, undefined], [1, undefined], [3, 'restart'], [1, 'continue'], [1, 'continue']]);
		inserted.tables[0]!.rows[2]!.remove();
		expect(spans(inserted)).toStrictEqual([[1, undefined], [1, undefined], [2, 'restart'], [1, 'continue']]);
		inserted.tables[0]!.rows[2]!.remove();
		expect(spans(inserted)).toStrictEqual([[1, undefined], [1, undefined], [1, undefined]]);
		expectRefused(load('structure-table-merged'), (d) => d.tables[0]!.rows[1]!.insertAfter(['', '', 'covered']), 'merged-cells');
	});
});

describe('DOC bookmarks', () => {
	const marks = (doc: DocDocument) => again(doc).bookmarks.map((b) => [b.name, b.text]);

	it('creates, fills, renames and deletes bookmarks and keeps nested ones apart', () => {
		const doc = open('rich-runs');
		const outer = doc.addBookmark('Outer', 0, 11), inner = doc.addBookmark('Inner_1', 6, 11), point = doc.addBookmark('Point', 3);
		expect(marks(doc)).toStrictEqual([['Outer', 'First plain'], ['Point', ''], ['Inner_1', 'plain']]);
		inner.text = 'replacement text';
		expect(marks(doc)).toStrictEqual([['Outer', 'First replacement text'], ['Point', ''], ['Inner_1', 'replacement text']]);
		point.text = '[here]';
		expect(marks(doc)).toStrictEqual([['Outer', 'Fir[here]st replacement text'], ['Point', '[here]'], ['Inner_1', 'replacement text']]);
		doc.paragraphs[0]!.insertBefore('Before');
		expect(outer.cpStart).toBe(7);
		inner.name = 'Renamed';
		expect(inner.name).toBe('Renamed');
		outer.remove();
		expect(() => outer.text).toThrow('stale-bookmark');
		expect(marks(doc)).toStrictEqual([['Point', '[here]'], ['Renamed', 'replacement text']]);
		inner.remove();
		point.remove();
		expect(marks(doc)).toStrictEqual([]);
		expect(openStoryContext(doc.serialize()).pair(22).lcb).toBe(0);
	});

	it('refuses invalid and duplicate names and ranges across stories', () => {
		const doc = open('structure-notes');
		for (const name of ['', '1st', 'has space', 'x'.repeat(41)]) expectRefused(load('structure-notes'), (d) => { d.addBookmark(name, 0, 1); }, 'invalid-bookmark-name');
		expectRefused(load('structure-notes'), (d) => { d.addBookmark('Wide', 0, d.stories[0]!.cpEnd + 1); }, 'invalid-range');
		doc.addBookmark('One', 0, 2);
		expect(() => doc.addBookmark('one', 3, 4)).toThrow('duplicate-bookmark');
		const note = doc.footnotes[0]!.paragraphs[0]!;
		expect(doc.addBookmark('InNote', note.cpStart + 2, note.cpEnd - 1)).toMatchObject({ story: 'footnotes', text: 'First footnote text' });
	});

	it('keeps the other streams byte for byte', () => {
		const doc = open('objects'), before = open('objects');
		doc.addBookmark('Extra', 0, 3);
		doc.paragraphs[1]!.setFormat({ alignment: 'center' });
		const names = before.entries.filter((e) => e.type === 2 && !['WordDocument', unwrapDocBytes(load('objects'))!.tableStreamName].includes(e.name));
		expect(names.length).toBeGreaterThan(3);
		for (const e of names) expect(Buffer.compare(doc.getStreamByPath(e.path!)!, before.getStreamByPath(e.path!)!), e.name).toBe(0);
	});
});
