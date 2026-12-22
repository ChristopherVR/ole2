import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, parseDoc, readDocModel } from '../src/index.js';
import type { DocListLevelFormatChange } from '../src/index.js';

const LEVELS = [0, 1, 2, 3, 1, 2, 0, 1];
/** A list with one paragraph for each of `LEVELS`, a bookmark on each, and a last paragraph without a number. */
function outline(levels: DocListLevelFormatChange[]): DocDocument {
	const doc = createDoc();
	doc.paragraphs[0]!.text = [...LEVELS.map((_, i) => `Item ${i}`), 'End'].join('\n');
	const { ilfo } = doc.addList({ levels });
	LEVELS.forEach((ilvl, i) => doc.paragraphs[i]!.setFormat({ ilfo, ilvl }));
	LEVELS.forEach((_, i) => doc.addBookmark(`b${i}`, doc.paragraphs[i]!.cpStart, doc.paragraphs[i]!.cpStart + 4));
	return doc;
}
/** Results of a REF field to each paragraph, put at the end of paragraph `from`. */
function references(levels: DocListLevelFormatChange[], switches: string, from = LEVELS.length): string {
	const doc = outline(levels);
	LEVELS.forEach((_, i) => doc.addField(doc.paragraphs[from]!.cpEnd - 1, `REF b${i} ${switches}`, '?'));
	expect(doc.updateFields().map((u) => u.status)).toStrictEqual(LEVELS.map(() => 'updated'));
	return new DocDocument(doc.serialize()).fields.map((f) => f.result).join(' | ');
}
const level = (numberFormat: number, text: string, startAt = 1): DocListLevelFormatChange => ({ numberFormat, text, startAt });
const separate = [level(0, '%1.'), level(4, '%2.'), level(2, '%3.'), level(0, '%4)')];
const articles = [level(1, 'Article %1.'), level(22, 'Section %1.%2'), level(4, '(%3)'), level(2, '(%4) -')];
const bullets = [level(23, '\u2022'), level(0, '%2.'), level(4, '%2-%3.'), level(0, 'x%4')];

// The texts of the outlines and of REF fields to them are what Word 16 showed for the same lists.
describe('DOC list numbers', () => {
	it('reads the number of each paragraph', () => {
		const doc = outline(articles);
		expect(doc.paragraphs.map((p) => p.listNumber?.text)).toStrictEqual([
			'Article I.', 'Section I.01', '(a)', '(i) -', 'Section I.02', '(a)', 'Article II.', 'Section II.01', undefined,
		]);
		expect(doc.stories[0]!.paragraphs[1]!.listNumber).toStrictEqual({ ilfo: 1, level: 1, text: 'Section I.01', value: 1, isBullet: false });
		expect(outline(bullets).paragraphs[0]!.listNumber).toStrictEqual({ ilfo: 1, level: 0, text: '\u2022', value: undefined, isBullet: true });
		const block = readDocModel(doc.serialize()).sections[0]!.blocks[4]!;
		expect(block.type === 'paragraph' && block.list?.number?.text).toBe('Section I.02');
		expect(parseDoc(doc.serialize({ password: 'p' }), { password: 'p' }).paragraphs[4]!.listNumber?.text).toBe('Section I.02');
		doc.paragraphs[0]!.remove();
		expect(doc.paragraphs[0]!.listNumber?.text).toBe('Section I.01');
	});

	it('starts again where an instance of the list says so', () => {
		const doc = createDoc();
		doc.paragraphs[0]!.text = 'a\nb\nc\nd\ne';
		const list = doc.addList({ levels: [level(5, '(%1)')] });
		const second = doc.addListInstance(0);
		second.overrideLevel(0, { startAt: 5 });
		[list, list, second, second, list].forEach(({ ilfo }, i) => doc.paragraphs[i]!.setFormat({ ilfo, ilvl: 0 }));
		expect(doc.paragraphs.map((p) => p.listNumber!.text)).toStrictEqual(['(1st)', '(2nd)', '(5th)', '(6th)', '(7th)']);
	});

	it('gives no text for a number format it does not write', () => {
		expect(outline([level(10, '%1.')]).paragraphs[0]!.listNumber).toMatchObject({ text: undefined, value: 1 });
	});
});

describe('REF to paragraph numbers', () => {
	it('gives the number alone and with the levels above it', () => {
		expect(references(separate, '\\n')).toBe('1 | a | i | 1) | b | i | 2 | a');
		expect(references(separate, '\\w')).toBe('1 | 1.a | 1.a.i | 1.a.i.1) | 1.b | 1.b.i | 2 | 2.a');
		expect(references(articles, '\\w')).toBe('Article I | Section I.01 | Section I.01(a) | Section I.01(a)(i) - | Section I.02 | Section I.02(a) | Article II | Section II.01');
		expect(references(bullets, '\\w')).toBe('\u2022 | \u20221 | \u20221-a | \u20221-a.x1 | \u20222 | \u20222-a | \u2022 | \u20221');
	});

	it('leaves out the levels that the field shares', () => {
		expect(references(separate, '\\r')).toBe('1 | 1.a | 1.a.i | 1.a.i.1) | 1.b | 1.b.i | 2 | a');
		expect(references(separate, '\\r', 1)).toBe('1 | a | i | i.1) | b | b.i | 2 | 2.a');
		expect(references(separate, '\\r', 5)).toBe('1 | a | a.i | a.i.1) | b | i | 2 | 2.a');
		expect(references(articles, '\\r', 1)).toBe('Article I | Section I.01 | (a) | (a)(i) - | Section I.02 | Section I.02(a) | Article II | Section II.01');
	});

	it('drops words with \\t and adds the direction with \\p', () => {
		expect(references(articles, '\\w \\t')).toBe('I | I.01 | I.01(a) | I.01(a)(i)- | I.02 | I.02(a) | II | II.01');
		expect(references(bullets, '\\w \\t')).toBe('0 | 1 | 1-a | 1-a.1 | 2 | 2-a | 0 | 1');
		expect(references(separate, '\\n \\p')).toBe('1 above | a above | i above | 1) above | b above | i above | 2 above | a above');
	});
});
