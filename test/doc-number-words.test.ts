import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument } from '../src/index.js';
import { levelNumber } from '../src/doc-number-formats.js';
import { numberWords } from '../src/doc-number-words.js';

interface Shown { readonly shown: string[]; readonly sha256: string }
const measured = JSON.parse(readFileSync(new URL('./fixtures/doc/number-words.json', import.meta.url), 'utf8')) as {
	numbers: number[]; languages: Record<string, { cardinal: Shown; ordinal: Shown }>; amounts: Record<string, string[]>;
};

// The words are what fields in Word 16 showed for text in each language.
describe('DOC numbers in words', () => {
	it('writes the words of Word in 28 languages', () => {
		const all = [...Array.from({ length: 3000 }, (_, i) => i), ...Array.from({ length: 997 }, (_, i) => i + 3).flatMap((q) => [q * 1000, q * 1000 + 1, q * 1000 + 121])];
		for (const [language, { cardinal, ordinal }] of Object.entries(measured.languages)) {
			for (const [asOrdinal, { shown, sha256 }] of [[false, cardinal], [true, ordinal]] as const) {
				expect(measured.numbers.map((n) => numberWords(n, asOrdinal, Number(language)))).toStrictEqual(shown);
				expect(createHash('sha256').update(all.map((n) => numberWords(n, asOrdinal, Number(language))).join('\r')).digest('hex'), `${language} ${asOrdinal}`).toBe(sha256);
			}
		}
	});

	it('goes by the primary language, and by the alphabet for Serbian and Bosnian', () => {
		expect([2055, 3079, 1031].map((l) => numberWords(21, false, l))).toStrictEqual(Array(3).fill('Einundzwanzig'));
		expect([4122, 5146, 6170, 9242].map((l) => numberWords(3, false, l))).toStrictEqual(Array(4).fill('tri'));
		expect([3098, 7194, 8218, 10266, 12314].map((l) => numberWords(3, false, l))).toStrictEqual(['три', 'три', 'tri', 'три', 'три']);
		// Word uses English for the others, such as Japanese and Persian.
		expect([1041, 1065, 1033].map((l) => numberWords(21, true, l))).toStrictEqual(Array(3).fill('twenty-first'));
	});

	it('stores them in fields and shows them in list numbers', () => {
		const show = (languageId: number, ...codes: string[]) => {
			const d = createDoc({ languageId });
			for (const code of [...codes].reverse()) d.addField(0, code);
			const updates = d.updateFields();
			return updates.map((u, i) => (u.status === 'skipped' ? u.reason : new DocDocument(d.serialize()).fields[i]!.result));
		};
		expect(show(1031, '= 21 \\* CardText', '= 21 \\* OrdText', '= 21 \\* CardText \\* Upper')).toStrictEqual(['Einundzwanzig', 'Einundzwanzigste', 'EINUNDZWANZIG']);
		expect(show(1036, '= 1000000 \\* CardText')).toStrictEqual(['number-out-of-range']);
		for (const [language, shown] of Object.entries(measured.amounts)) {
			const amounts = language.endsWith('b') ? ['0', '0.05', '2.5', '100.07'] : ['0.5', '1', '21.75', '100000'];
			expect(show(Number.parseInt(language, 10), ...amounts.map((n) => `= ${n} \\* DollarText`)), language).toStrictEqual(shown);
		}
		// Word 16 itself stops working on this one.
		expect(show(1046, '= 2.5 \\* DollarText')).toStrictEqual(['unsupported-language']);
		// List numbers begin with a capital letter, which Turkish writes with a dot.
		expect([1055, 1040, 1033].map((l) => levelNumber(2, 6, l))).toStrictEqual(['İki', 'Due', 'Two']);
	});
});
