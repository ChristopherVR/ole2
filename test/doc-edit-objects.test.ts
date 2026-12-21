import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocFormatting, readDocModel, readDocStructure } from '../src/index.js';
import type { DocSectionFormatChange } from '../src/index.js';
import { splitPrls } from '../src/doc-edit-prl.js';
import { openEditSource, readBlock } from '../src/doc-edit-source.js';
import { expectRefused } from './doc-edit-assert.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}.doc`, import.meta.url)));
const open = (name: string) => new DocDocument(load(name));
const again = (doc: DocDocument) => new DocDocument(doc.serialize());
const texts = (list: ReadonlyArray<{ text: string }>) => list.map((x) => x.text);

describe('DOC notes and comments', () => {
	it('adds the first notes and comments of a document and removes them again', () => {
		const doc = open('rich-runs'), before = readDocFormatting(doc.serialize());
		const late = doc.addFootnote(5, 'Late\rtwo paragraphs');
		const early = doc.addFootnote(2, 'Early');
		const end = doc.addEndnote(9, 'Endnote');
		const comment = doc.addComment(0, 2, 'Remark', { author: 'Jane Roe', date: '2026-12-22T10:30' });
		const point = doc.addComment(20, 20, 'Point', { author: 'John Doe', initials: 'XY' });
		const copy = again(doc);
		expect(texts(copy.footnotes)).toStrictEqual(texts([early, late]));
		expect(copy.footnotes.map((n) => [n.autoNumbered, doc.paragraphs[0]!.text[n.refCp]])).toStrictEqual([[true, '\u0002'], [true, '\u0002']]);
		expect(texts(copy.endnotes)).toStrictEqual([end.text]);
		expect(copy.comments.map((c) => [c.author, c.initials, c.date?.slice(0, 16)])).toStrictEqual([['Jane Roe', 'JR', '2026-12-22T10:30'], ['John Doe', 'XY', undefined]]);
		const [ranged, spot] = readDocStructure(doc.serialize()).comments;
		expect(spot!.scope).toBeUndefined();
		expect(openStoryContext(doc.serialize()).text.slice(ranged!.scope!.cpStart, ranged!.scope!.cpEnd)).toBe('Fi');
		for (const item of [late, comment, end, early, point]) item.remove();
		expect(readDocFormatting(doc.serialize()).stories).toStrictEqual(before.stories);
		expect(openStoryContext(doc.serialize()).text).toBe(openStoryContext(load('rich-runs')).text);
		expect(() => late.text).toThrow();
	});

	it('removes some of the existing notes and comments and keeps the rest', () => {
		const doc = open('structure-notes');
		const kept = [doc.footnotes[1]!, doc.endnotes[0]!, doc.comments[1]!], expected = texts(kept), author = doc.comments[1]!.author;
		doc.footnotes[0]!.remove();
		doc.endnotes[1]!.remove();
		doc.comments[0]!.remove();
		expect(texts(kept)).toStrictEqual(expected);
		const copy = again(doc);
		expect([copy.footnotes, copy.endnotes, copy.comments].map(texts)).toStrictEqual(expected.map((t) => [t]));
		expect(copy.comments[0]!.author).toBe(author);
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual(readDocModel(load('structure-notes')).warnings);
		for (const item of kept) item.remove();
		const { extents, text } = openStoryContext(doc.serialize());
		expect(readDocStructure(load('structure-notes')).comments[0]!.scope).toBeDefined();
		expect([extents.footnotes.length, extents.endnotes.length, extents.comments.length]).toStrictEqual([0, 0, 0]);
		expect(text).not.toMatch(/[\u0002\u0005]/u);
	});

	it('refuses notes outside the main text and invalid comment data', () => {
		const start = openStoryContext(load('structure-notes')).extents.footnotes.start;
		expectRefused(load('structure-notes'), (d) => d.addFootnote(start + 3, 'x'), 'note-outside-main-text');
		expectRefused(load('rich-runs'), (d) => d.addComment(0, 1, 'x', { initials: 'much too long' }), 'invalid-comment-author');
		expectRefused(load('rich-runs'), (d) => d.addComment(0, 1, 'x', { date: '2026-02-30T00:00' }), 'invalid-date');
		expectRefused(load('rich-runs'), (d) => d.addFootnote(0, 'a\u0002b'));
	});
});

describe('DOC section page setup', () => {
	it('changes one section and leaves the others alone', () => {
		const doc = open('structure-sections'), before = readDocStructure(doc.serialize()).sections;
		const change = {
			breakType: 'oddPage', pageWidthTwips: 14000, pageHeightTwips: 10000, orientation: 'landscape', marginLeftTwips: 1000, marginRightTwips: 1100,
			marginTopTwips: 900, marginBottomTwips: 800, gutterTwips: 100, headerDistanceTwips: 500, footerDistanceTwips: 600, titlePage: true,
			lineBetweenColumns: true, pageNumberFormat: 'upperRoman', pageNumberStart: 5,
		} satisfies DocSectionFormatChange;
		doc.sections[1]!.setFormat({ ...change, columnCount: 3, columnSpacingTwips: 400 });
		const after = readDocStructure(doc.serialize()).sections;
		const { pageNumberStart: _start, ...plain } = change;
		expect(after[1]).toMatchObject({ ...plain, columnCount: 3, columnSpacingTwips: 400 });
		expect(JSON.stringify(after[1])).toContain('5');
		expect(after.filter((_, i) => i !== 1)).toStrictEqual(before.filter((_, i) => i !== 1));
		doc.sections[1]!.setFormat({ columns: [{ widthTwips: 3000, spacingTwips: 500 }, { widthTwips: 5000 }] });
		expect(again(doc).sections[1]!.properties.columnCount).toBe(2);
		expect(texts(again(doc).paragraphs)).toStrictEqual(texts(open('structure-sections').paragraphs));
	});

	it('switches separate odd and even headers', () => {
		const doc = open('structure-sections'), value = doc.facingPages;
		doc.facingPages = !value;
		expect(again(doc).facingPages).toBe(!value);
	});

	it('refuses invalid page setup', () => {
		for (const change of [{ pageWidthTwips: 5 }, { columnCount: 0 }, { breakType: 'x' }, { columns: [] }, { unknown: 1 }] as unknown as DocSectionFormatChange[])
			expectRefused(load('structure-sections'), (d) => d.sections[0]!.setFormat(change), 'invalid-formatting');
	});
});

describe('DOC row and cell properties', () => {
	/** The row properties Word 2002 and later read, from the `Data` stream. */
	const newer = (bytes: Uint8Array, markCp: number) => {
		const src = openEditSource(bytes), p = src.paragraphs.find((x) => x.cpEnd === markCp + 1)!;
		const own = readBlock(src, p.cpStart, p.cpEnd).paragraphs[0]!;
		const pointer = splitPrls((own.expanded ?? own).grpprl).find((x) => x.opcode === 0x646b)!;
		const data = src.ctx.data!, at = new DataView(pointer.bytes.buffer, pointer.bytes.byteOffset).getUint32(2, true);
		return new Set(splitPrls(data.subarray(at + 2, at + 2 + data[at]! + data[at + 1]! * 256)).map((x) => x.opcode));
	};
	const rows = (bytes: Uint8Array) => readDocStructure(bytes).tables[0]!.rows;

	it('writes both stored copies of a row and keeps the other rows', () => {
		const doc = open('structure-table-simple'), before = rows(doc.serialize());
		const [, row] = doc.tables[0]!.rows;
		row!.setFormat({ isHeader: true, cantSplit: true, heightTwips: 900, heightRule: 'exact', alignment: 'right' });
		row!.cells[1]!.setFormat({ verticalAlign: 'bottom', shading: { pattern: 0, background: 'FFCC00' }, borders: { top: { type: 3, widthPt: 1.5, color: 'FF0000' } } });
		row!.cells[0]!.setFormat({ shading: null, borders: { left: null } });
		const after = rows(doc.serialize());
		expect(after[1]!.props).toMatchObject({ isHeader: true, cantSplit: true, alignment: 'right' });
		expect(Math.abs(after[1]!.props!.heightTwips!)).toBe(900);
		expect(after[1]!.props!.cells[1]).toMatchObject({ verticalAlign: 'bottom', shading: { fill: 'FFCC00' }, borders: { top: { type: 3, widthPt: 1.5, color: 'FF0000' } } });
		expect(after[1]!.props!.cells[0]!.shading?.fill ?? 'auto').toBe('auto');
		expect([after[0], after[2]].map((r) => r!.props)).toStrictEqual([before[0], before[2]].map((r) => r!.props));
		const opcodes = newer(doc.serialize(), after[1]!.markCp);
		for (const opcode of [0x3404, 0x3403, 0x9407, 0x548a, 0xd62c, 0xd62d, 0xd62f]) expect(opcodes.has(opcode)).toBe(true);
	});

	it('moves formatting that no longer fits a page to the Data stream', () => {
		const doc = open('structure-table-merged'), [first, second] = doc.tables[0]!.rows;
		for (const row of [first!, second!]) for (const cell of row.cells) for (const edge of ['top', 'left', 'bottom', 'right'] as const)
			cell.setFormat({ verticalAlign: 'center', shading: { pattern: 0, background: 'FFFF00' }, borders: { [edge]: { type: 1, widthPt: 1, color: '112233' } } });
		first!.insertAfter();
		const [changed, added] = rows(doc.serialize());
		for (const row of [changed, added]) for (const cell of row!.props!.cells) expect(cell).toMatchObject({ verticalAlign: 'center', borders: { right: { color: '112233' } } });
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual(readDocModel(load('structure-table-merged')).warnings);
	});

	it('refuses invalid values', () => {
		expectRefused(load('structure-table-simple'), (d) => d.tables[0]!.rows[0]!.setFormat({ heightTwips: -1 }), 'invalid-formatting');
		expectRefused(load('structure-table-simple'), (d) => d.tables[0]!.rows[0]!.setFormat({ heightRule: 'exact' }), 'invalid-formatting');
		expectRefused(load('structure-table-simple'), (d) => d.tables[0]!.rows[0]!.cells[0]!.setFormat({ verticalAlign: 'middle' as 'top' }), 'invalid-formatting');
	});
});

describe('DOC list definitions', () => {
	it('changes one level and keeps the other levels, lists and paragraphs', () => {
		const doc = open('formatting-lists'), before = readDocFormatting(doc.serialize());
		const at = before.lists.definitions.findIndex((d) => d.levels.length === 9);
		const level = doc.lists[at]!.levels[1]!;
		level.setFormat({
			startAt: 7, numberFormat: 1, text: '(%1-%2) ', alignment: 'right', follow: 'space', legal: true, noRestart: true,
			paragraph: { indentLeftTwips: 1111 }, character: { bold: true, font: 'List Test Font' },
		});
		const after = readDocFormatting(doc.serialize());
		expect(after.lists.definitions[at]!.levels[1]).toMatchObject({
			startAt: 7, numberFormatName: 'upperRoman', text: '(%1-%2) ', alignment: 'right', follow: 'space', legal: true, noRestart: true,
			paragraph: { indentLeftTwips: 1111 }, character: { bold: true, fonts: { ascii: 'List Test Font' } },
		});
		const others = (f: typeof before) => f.lists.definitions.map((d, i) => ({ ...d, levels: d.levels.filter((l) => i !== at || l.level !== 1) }));
		expect(others(after)).toStrictEqual(others(before));
		expect(after.lists.overrides).toStrictEqual(before.lists.overrides);
		expect(texts(after.paragraphs)).toStrictEqual(texts(before.paragraphs));
		level.setFormat({ numberFormat: 23, text: '%' });
		expect(again(doc).lists[at]!.levels[1]!.properties).toMatchObject({ isBullet: true, text: '%' });
	});

	it('refuses number text a level cannot have', () => {
		for (const change of [{ text: '%2.' }, { numberFormat: 23, text: 'ab' }, { startAt: -1 }, { numberFormat: 100 }])
			expectRefused(load('formatting-lists'), (d) => d.lists[0]!.levels[0]!.setFormat(change), 'invalid-formatting');
	});
});
