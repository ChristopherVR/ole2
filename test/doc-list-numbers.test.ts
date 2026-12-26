import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, parseDoc, readDocModel } from '../src/index.js';
import { levelNumber } from '../src/doc-number-formats.js';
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
		const block = readDocModel(doc.serialize())!.body.blocks[4]!;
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

	it('counts as Word does with levels that go on, tracked deletions, hidden text, notes and headers', () => {
		const doc = new DocDocument(new Uint8Array(readFileSync(new URL('./fixtures/doc/list-numbers.doc', import.meta.url))));
		const shown = (story: string) => doc.stories.find((s) => s.story === story)!.paragraphs.flatMap((p) => p.listNumber?.text ?? []);
		// Paragraphs 4, 8 and 10 are deleted: they show first numbers and do not count.
		expect(shown('main')).toStrictEqual(['1.', '1.1.', '1.1.1.', '1.1.1.', '1.2.', '1.2.2.', '1.2.2.1.', '1.', '2.', '1.1.', '2.1.3.', '2.1.3.1.', '3.', '3.1.4.']);
		expect(shown('footnotes')).toStrictEqual(['1.', '1.1.']);
		expect(shown('headers')).toStrictEqual(['1.', '2.', '2.1.']);
	});

	it('counts as Word does through instances that replace levels and first numbers', { timeout: 60_000 }, () => {
		// Random lists that showed how Word counts, with the numbers Word 16 gave them.
		type Level = [numberFormat: number, text: string, startAt: number, flags: number];
		type Case = { lists: Level[][]; instances: [list: number, ...[level: number, startAt: number, numberFormat?: number, text?: string][]][]; paragraphs: (0 | [ilfo: number, ilvl: number, shown: string])[] };
		const cases = JSON.parse(readFileSync(new URL('./fixtures/doc/list-numbers.json', import.meta.url), 'utf8')) as Case[];
		for (const { lists, instances, paragraphs } of cases) {
			const doc = createDoc();
			doc.paragraphs[0]!.text = paragraphs.map((_, i) => `p${i}`).join('\n');
			let known = 0;
			for (const [list, ...overrides] of instances) {
				const made = list < known ? doc.addListInstance(list) : doc.addList({
					levels: lists[known++]!.map(([numberFormat, text, startAt, flags]) => ({ numberFormat, text, startAt, legal: (flags & 1) !== 0, noRestart: (flags & 2) !== 0 })),
				});
				for (const [at, startAt, numberFormat, text] of overrides) doc.listInstances[made.ilfo - 1]!.overrideLevel(at, numberFormat === undefined ? { startAt } : { startAt, numberFormat, text });
			}
			paragraphs.forEach((p, i) => { if (p) doc.paragraphs[i]!.setFormat({ ilfo: p[0], ilvl: p[1] }); });
			expect(doc.paragraphs.map((p) => p.listNumber?.text)).toStrictEqual(paragraphs.map((p) => (p ? p[2] : undefined)));
		}
	});

	it('writes every number format as Word does, in the language of the paragraph', () => {
		// Keys are the format, the number and, for ordinals and words, the language of the paragraph mark.
		const shown = JSON.parse(readFileSync(new URL('./fixtures/doc/list-formats.json', import.meta.url), 'utf8')) as Record<string, string>;
		const doc = new DocDocument(new Uint8Array(readFileSync(new URL('./fixtures/doc/list-formats.doc', import.meta.url))));
		const wrong: unknown[] = [];
		const unknown = new Set<string>();
		for (const { text, listNumber } of doc.paragraphs) {
			if (!text) continue;
			if (listNumber!.text === undefined) unknown.add(text.split(' ')[2]!);
			else if (listNumber!.text !== shown[text]) wrong.push([text, listNumber!.text, shown[text]]);
		}
		expect(wrong).toStrictEqual([]);
		expect(doc.paragraphs.length).toBeGreaterThan(2700);
		// Word has words of its own for these languages; they are not known here.
		expect([...unknown].join()).toBe('1026,1027,1029,1030,1031,1032,1035,1036,1038,1040,1043,1044,1045,1046,1048,1049,1050,1051,1053,1055,1058,1060,1061,1062,1063,1069,3082');
	});

	it('gives no text for a value that is not a number format', () => {
		for (const format of [23, 60, 99, 255]) expect(levelNumber(1, format)).toBeUndefined();
	});

	it('gives REF fields the number in the format of the list', () => {
		expect(references([level(30, '%1、'), level(18, '%2'), level(46, '(%3)'), level(56, '%4')], '\\n')).toBe('甲、 | ① | (أ\u200c) | mô\u0323t | ② | (أ\u200c) | 乙、 | ①');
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

	it('gives 0 for a paragraph without a number', () => {
		const doc = outline(separate);
		doc.addBookmark('none', doc.paragraphs[8]!.cpStart, doc.paragraphs[8]!.cpStart + 2);
		for (const switches of ['\\n', '\\w \\p', '\\n \\t']) doc.addField(doc.paragraphs[8]!.cpEnd - 1, `REF none ${switches}`, '?');
		doc.updateFields();
		expect(doc.fields.map((f) => f.result)).toStrictEqual(['0', '0 above', '0']);
	});

	it('drops words with \\t and adds the direction with \\p', () => {
		expect(references(articles, '\\w \\t')).toBe('I | I.01 | I.01(a) | I.01(a)(i)- | I.02 | I.02(a) | II | II.01');
		expect(references(bullets, '\\w \\t')).toBe('0 | 1 | 1-a | 1-a.1 | 2 | 2-a | 0 | 1');
		expect(references(separate, '\\n \\p')).toBe('1 above | a above | i above | 1) above | b above | i above | 2 above | a above');
	});
});
