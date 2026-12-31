import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, readDocFib, unwrapDocBytes } from '../src/index.js';
import { openEditSource, readBlock, writeEdit } from '../src/doc-edit-source.js';
import { rewriteFormatting } from '../src/doc-edit-revisions.js';

type Change = (word: DataView, table: DataView, fib: ReturnType<typeof readDocFib>) => void;

function source(): DocDocument {
	const d = createDoc();
	d.replaceRange(0, 0, 'one two three\rfour');
	d.addBookmark('first', 0, 3);
	d.addBookmark('second', 4, 7);
	return d;
}

/** A document whose streams are changed as programs other than Word write them. */
function changed(change: Change, d = source()): Uint8Array {
	const file = unwrapDocBytes(d.getBytes())!, word = file.wordDocBytes.slice(), table = file.tableBytes.slice();
	change(new DataView(word.buffer), new DataView(table.buffer), readDocFib(word));
	return file.rewrap(word, table);
}

/** Give the file header the arrays of an older version, `count` places long. */
const shorter = (count: number, stated: readonly number[]): Change => (word, _, fib) => {
	word.setUint16(fib.fibRgFcLcbOffset - 2, count, true);
	const at = fib.fibRgFcLcbOffset + count * 8;
	word.setUint16(at, stated.length, true);
	stated.forEach((x, i) => word.setUint16(at + 2 + i * 2, x, true));
};

describe('files of older versions and other programs', () => {
	it.each([0xc0, 0xc2])('opens files of version %i, which Word 97 for right-to-left languages wrote', (version) => {
		const d = new DocDocument(changed((word) => word.setUint16(2, version, true)));
		d.replaceRange(0, 3, '1');
		expect(new DocDocument(d.getBytes()).stories[0]!.text).toBe('1 two three\rfour');
	});

	it.each<[number, number[]]>([[108, [0xc3, 0, 0, 0]], [108, []], [136, [0xd9, 0]]])('goes by the length of the array, %i, and not by the version', (count, stated) => {
		const d = new DocDocument(changed(shorter(count, stated)));
		d.replaceRange(0, 3, '1');
		expect(new DocDocument(d.getBytes()).stories[0]!.text).toBe('1 two three\rfour');
		expect(() => readDocFib(changed(shorter(107, [])))).toThrow();
	});

	it('adds a comment to a file that has no place for its date', () => {
		const d = new DocDocument(changed(shorter(108, [0xd9, 0])));
		d.addComment(0, 3, 'note', { author: 'A', date: '2020-02-01T00:00:00' });
		const again = new DocDocument(d.getBytes());
		expect(again.comments.map((c) => [c.text, c.author, c.date])).toEqual([['\u0005note', 'A', undefined]]);
		expect(() => again.comments[0]!.reply('answer')).toThrow('file-version');
	});

	it('edits a file with bytes behind the last sector', () => {
		const bytes = source().getBytes(), longer = new Uint8Array(bytes.length + 1);
		longer.set(bytes);
		const d = new DocDocument(longer);
		d.replaceRange(0, 3, '1');
		d.compact();
		expect(new DocDocument(d.getBytes()).stories[0]!.text).toBe('1 two three\rfour');
	});

	it('takes bookmarks that share an end', () => {
		const starts = 22;
		const d = new DocDocument(changed((word, table, fib) => {
			const at = word.getUint32(fib.fibRgFcLcbOffset + starts * 8, true);
			// Two bookmarks: three positions, and then the number of the end of each.
			table.setUint16(at + 12, table.getUint16(at + 16, true), true);
		}));
		d.replaceRange(0, 0, '_');
		d.addBookmark('third', 0, 1);
		expect(new DocDocument(d.getBytes()).bookmarks.map((b) => [b.name, b.cpStart, b.cpEnd])).toEqual([['first', 0, 8], ['third', 0, 1], ['second', 5, 8]]);
	});

	it('edits text that no run of formatting covers', () => {
		const d = new DocDocument(changed((word, table, fib) => {
			const { fc, lcb } = fib.plcfbteChpx, pages = (lcb - 4) / 8, last = table.getUint32(fc + (pages + 1) * 4 + (pages - 1) * 4, true) * 512;
			// The last run of the last page ends one character earlier.
			const runs = word.getUint8(last + 511);
			word.setUint32(last + runs * 4, word.getUint32(last + runs * 4, true) - 2, true);
			table.setUint32(fc + pages * 4, table.getUint32(fc + pages * 4, true) - 2, true);
		}));
		const { length } = d.stories[0]!.text;
		d.replaceRange(length, length, '!');
		expect(new DocDocument(d.getBytes()).stories[0]!.text).toBe('one two three\rfour!');
		expect(openEditSource(d.getBytes()).paragraphs).toHaveLength(2);
	});

	it('clears the numbers of formatting pages when it compacts, because Word refuses numbers that are too large', () => {
		const at = [112, 116, 124, 128];
		const d = new DocDocument(changed((word) => at.forEach((x) => word.setUint32(x, 9, true))));
		d.compact();
		const word = unwrapDocBytes(d.getBytes())!.wordDocBytes, v = new DataView(word.buffer, word.byteOffset);
		expect(at.map((x) => v.getUint32(x, true))).toEqual([0, 0, 0, 0]);
	});

	// Measured with Word 16 on files of Word 97: both ways the marks go and the formatting stays.
	it.each(['accept', 'reject'] as const)('%ss formatting that Word 97 marked without what was before, and tracked numbers', (what) => {
		const bold = [0x35, 0x08, 1], mark = [0x57, 0xca, 7, 1, 0, 0, 0x37, 0x5b, 0x48, 0xa6];
		const numbers = [0x43, 0x24, 1, 0x45, 0xc6, 128, 0, 0, 1, 0, 0x37, 0x5b, 0x48, 0xa6, ...Array<number>(120).fill(0)];
		const source = openEditSource(createDocWith('one two\rthree'));
		const made = rewriteFormatting(source, 0, 3, () => Uint8Array.from([...bold, ...mark]), (p) => ({ length: p.length, istd: p.istd, grpprl: Uint8Array.from(numbers) }));
		const d = new DocDocument(made.bytes);
		expect(d.revisions.map((r) => [r.type, r.cpStart, r.cpEnd, r.date?.slice(0, 4)])).toEqual([['characterFormat', 0, 3, '2000']]);
		if (what === 'accept') d.acceptAllRevisions();
		else d.rejectAllRevisions();
		expect(d.revisions).toEqual([]);
		const { runs, paragraphs } = readBlock(openEditSource(d.getBytes()), 0, 8);
		expect([...runs[0]!.grpprl]).toEqual(bold);
		expect(paragraphs[0]!.grpprl).toHaveLength(0);
	});

	// Measured with Word 16 on random marks: the end of the row alone decides.
	it.each([
		['the end of a row', [0], ['c', 'd']],
		['all ends', [0, 1], undefined],
	] as const)('removes a row whose end is inserted or deleted though its text is not: %s', (_, marked, left) => {
		for (const [mark, what] of [[0x01, 'rejectAllRevisions'], [0x00, 'acceptAllRevisions']] as const) {
			const made = createDoc();
			made.replaceRange(0, 0, 'before\rafter');
			made.paragraphs[0]!.insertTableAfter({ rows: 2, columns: 2 });
			made.tables[0]!.rows.forEach((r, i) => r.cells.forEach((c, j) => { c.text = 'abcd'[i * 2 + j]!; }));
			let source = openEditSource(made.getBytes());
			for (const n of marked) {
				const cp = source.structure.tables[0]!.rows[n]!.end - 1;
				source = openEditSource(rewriteFormatting(source, cp, cp + 1, (g) => Uint8Array.from([mark, 8, 1, ...g])).bytes);
			}
			const d = new DocDocument(source.bytes);
			d[what]();
			expect(d.tables[0]?.rows.flatMap((r) => r.cells.map((c) => c.text))).toEqual(left);
			expect(d.stories[0]!.text).toMatch(/^before\r[^]*after$/u);
		}
	});

	it('takes paragraphs marked as part of a table without any row as plain text', () => {
		const d = source(), src = openEditSource(d.serialize());
		const block = readBlock(src, 0, 14);
		block.paragraphs = block.paragraphs.map((p) => ({ ...p, grpprl: Uint8Array.of(0x16, 0x24, 1) }));
		const file = new DocDocument(writeEdit(src, { content: { start: 0, end: 14, block } }));
		expect(file.tables).toHaveLength(0);
		expect(file.paragraphs.map((p) => p.text)).toStrictEqual(['one two three', 'four']);
	});
});

function createDocWith(text: string): Uint8Array {
	const d = createDoc();
	d.replaceRange(0, 0, text);
	return d.getBytes();
}
