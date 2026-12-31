import { describe, expect, it } from 'vitest';
import { createDoc } from '../src/index.js';
import { splitPrls } from '../src/doc-edit-prl.js';
import { openEditSource, readBlock } from '../src/doc-edit-source.js';
import { pieces } from '../src/doc-import-look.js';

const hex = (n: number) => n.toString(16).padStart(6, '0').toUpperCase();
type Doc = ReturnType<typeof createDoc>;

/** Each word, and each character between words, gets a colour of its own, and each paragraph an indent. */
function paint(d: Doc, from: number, to: number, colour: number, indent: number) {
	for (const [i, m] of [...d.stories[0]!.text.slice(from, to).matchAll(/[\w'-]+|[^]/gu)].entries()) d.formatRange(from + m.index, from + m.index + m[0].length, { color: hex(colour + i) });
	d.paragraphs.filter((p) => p.cpEnd > from && p.cpStart < to).forEach((p, i) => p.setFormat({ indentLeftTwips: indent + 20 * i }));
}

function merged(old: string, content: string): string[] {
	const other = createDoc();
	other.replaceRange(0, 0, content);
	paint(other, 0, content.length, 0x100, 1000);
	other.addBookmark('part', 0, content.length);
	const d = createDoc();
	d.replaceRange(0, 0, 'after\rend');
	d.addField(0, 'INCLUDETEXT "x.doc" part \\* MERGEFORMAT', 'x');
	const result = () => {
		const { cpSeparator, cpEnd } = d.fields[0]!.details;
		return { start: cpSeparator! + 1, end: cpEnd };
	};
	d.replaceRange(result().start, result().end, old);
	paint(d, result().start, result().end, 0x200, 100);
	d.paragraphs.find((p) => p.cpEnd > result().end)!.setFormat({ indentLeftTwips: 500 });
	expect(d.updateFields({ include: () => ({ document: other.getBytes() }) })[0]).toMatchObject({ status: 'updated' });
	const src = openEditSource(d.getBytes()), { start, end } = result();
	return src.paragraphs.filter((p) => p.cpEnd > start && p.cpStart <= end).map((p) => {
		const colours = readBlock(src, p.cpStart, p.cpEnd).runs.flatMap((r) => {
			const c = splitPrls(r.grpprl).find((x) => x.opcode === 0x6870)?.bytes;
			return Array.from({ length: r.length }, () => (c ? ((c[3]! << 8) | c[4]!).toString(16) : ''));
		}).slice(Math.max(start, p.cpStart) - p.cpStart, Math.min(end, p.cpEnd) - p.cpStart);
		return `${p.props.indentLeftTwips ?? 0}: ${colours.filter((c, i) => c !== colours[i - 1]).join(' ')}`;
	});
}

describe('format switches of INCLUDETEXT', () => {
	// Colours that Word 16 gave the words of the content: 2.. from the old result, 1.. their own.
	it.each([
		['cde vwx co-op\rcde lmnop cde lmnop\r', "co-op\rjk, vwx\rvwx co-op it's co-op\rit's\r", ['100: 200 201', '100: 202 203 204 205 106', '120: 206 207 208 209 20a 20b 20c 20d', '1060: 10f 110', '500: ']],
		['cde\rqrs, jk\rco-op\r', "yz12\rco-op it's ab fghi\rjk vwx it's cde\r", ['100: 200 201', '120: 202 203 204 205 206 107 108 109', '140: 207 208 10c 10d 10e 10f 110 111', '500: ']],
		['cde, ab, yz12\rjk\rfghi\r', "qrs ab tu\rco-op  cde  vwx  it's\rlmnop, tu, tu\rlmnop yz12 vwx fghi\rlmnop co-op qrs vwx", ['100: 200 201 202 203 204 205', '100: 206 207 109 10a 10b 10c 10d 10e 10f 110', '120: 208 209 113 114 115 116 117 118', '140: 20a 20b 11b 11c 11d 11e 11f 120', '500: 121 122 123 124 125 126 127']],
		["yz12, it's, ab\rjk it's qrs", "qrs yz12 qrs ab\rab jk it's it's\rit's tu cde\rtu\r", ['100: 200 202 203 204 205 206 207 107', '500: 208 209 20a 20b 20c 10d 10e 10f', '1040: 110 111 112 113 114 115', '1060: 116 117', '500: ']],
	])('MERGEFORMAT keeps the look of %j by words and paragraphs', (old, content, word) => {
		expect(merged(old, content)).toEqual(word);
	});

	it('takes words as Word 16 does', () => {
		const cut = (text: string) => pieces(text).map(({ at, length }) => text.slice(at, at + length)).join('|');
		expect(cut('ab,cd 12,34 ab, 12, ,ab ,12 a,,b 1,,2')).toBe('ab|,|cd| |12,34| |ab|,| |12,| |,|ab| |,|12| |a|,|,|b| |1,,2');
		expect(cut('ab$cd 12$34 a1,b 12-,5 1$,.2 1,-2')).toBe('ab|$|cd| |12$34| |a1,b| |12-,5| |1$,.2| |1,-2');
		expect(cut('ab-cd -ab 12+34 ab\u2019cd a\u00a0b a\u2011b ab_cd 12/34 5%  \tx')).toBe('ab-cd| |-ab| |12+34| |ab\u2019cd| |a\u00a0b| |a|\u2011|b| |ab|_|cd| |12|/|34| |5|%|  \t|x');
		expect(cut('漢字 ー々〆 、。x हिन्दी में, १२,३ א״ב ٣,٤ \u{1f600}\u{1f600} 1½')).toBe('漢字| |ー々〆| |、。x| |हिन्दी| |में|,| |१२,३| |א|״|ב| |٣,٤| |\u{1f600}\u{1f600}| |1|½');
	});

	it('CHARFORMAT gives the look of the code in the style of the first new paragraph', () => {
		const other = createDoc({ builtInStyles: true });
		other.replaceRange(0, 0, 'title\rtext');
		other.paragraphs[0]!.setFormat({ styleId: other.styles.find((s) => s.name === 'Heading 1')!.istd });
		const d = createDoc();
		d.addField(0, 'INCLUDETEXT "x.doc" \\* CHARFORMAT', 'old');
		d.updateFields({ include: () => ({ document: other.getBytes() }) });
		const [title, text] = d.paragraphs, size = (p: typeof title) => p!.runs.find((r) => /title|text/u.test(r.text))!.format.sizePt;
		expect(title!.format.styleId).not.toBe(text!.format.styleId);
		expect(size(text)).toBe(size(title));
	});

	/** Update a field twice with a table, after changing the look of what came first. */
	const twice = (change: (d: Doc) => void, second = 2) => {
		const source = (rows: number) => {
			const other = createDoc();
			other.replaceRange(0, 0, 'before\rlast');
			other.paragraphs[1]!.insertTableBefore({ rows, columns: 2, texts: Array.from({ length: rows }, (_, r) => [`c${r}0`, `c${r}1`]) });
			return other.getBytes();
		};
		const d = createDoc();
		d.replaceRange(0, 0, 'x\rend');
		d.addField(0, 'INCLUDETEXT "x.doc" \\* MERGEFORMAT', 'old');
		expect(d.updateFields({ include: () => ({ document: source(2) }) })[0]).toMatchObject({ status: 'updated' });
		change(d);
		return { d, update: d.updateFields({ include: () => ({ document: source(second) }) })[0]! };
	};
	const colours = (d: Doc) => d.paragraphs.flatMap((p) => p.runs.filter((r) => /^\W*(?:c\d\d|last)/u.test(r.text)).map((r) => `${r.text.replace(/\W/gu, '')} ${r.format?.color ?? ''}`.trim()));

	it('MERGEFORMAT takes the look of table cells and of the text after the table along', () => {
		const { d, update } = twice((x) => {
			for (const [word, color] of [['c01', 'FF0000'], ['c10', '00FF00'], ['last', '0000FF']] as const) {
				const at = x.stories[0]!.text.indexOf(word);
				x.formatRange(at, at + word.length, { color });
			}
		});
		expect(update).toMatchObject({ status: 'updated' });
		expect(colours(d)).toEqual(['c00', 'c01 FF0000', 'c10 00FF00', 'c11', 'last 0000FF']);
	});

	it('MERGEFORMAT leaves tables with more rows than before alone', () => {
		expect(twice(() => undefined, 3).update).toMatchObject({ status: 'skipped', reason: 'unsupported-format' });
	});

	it('single boxes of a chain of linked text boxes come empty', () => {
		const other = createDoc();
		other.replaceRange(0, 0, 'one two three');
		const box = (cp: number, text: string) => other.addTextBox(cp, text, { leftTwips: 0, topTwips: 0, widthTwips: 1000, heightTwips: 500 });
		const second = box(8, ''), first = box(0, 'shown in both');
		first.linkTo(second);
		const from = other.stories[0]!.text.indexOf('two');
		other.addBookmark('part', from, other.stories[0]!.text.indexOf('three') + 3);
		const d = createDoc();
		d.addField(0, 'INCLUDETEXT "x.doc" part', 'old');
		expect(d.updateFields({ include: () => ({ document: other.getBytes() }) })[0]).toMatchObject({ status: 'updated' });
		const src = openEditSource(d.getBytes());
		expect(src.objects.floatingShapes.map((x) => [x.textboxId! & 0xffff, x.nextShapeId ?? 0])).toEqual([[0, 0]]);
		expect(src.structure.textboxes.map((x) => x.range.text)).toEqual(['\r\r']);
	});
});
