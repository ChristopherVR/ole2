import { describe, expect, it } from 'vitest';
import { createDoc } from '../src/index.js';

/** Text with `[` and `]` around the range. */
function replaced(marked: string, text = ''): string {
	const from = marked.indexOf('['), to = marked.indexOf(']') - 1, d = createDoc();
	d.replaceRange(0, 0, marked.replace(/[[\]]/gu, ''));
	d.paragraphs.forEach((p, i) => p.setFormat({ indentLeftTwips: 100 * (i + 1) }));
	d.replaceRange(from, to, text, { tidy: true });
	return `${d.stories[0]!.text} ${d.paragraphs.map((p) => (p.format.indentLeftTwips ?? 0) / 100).join('')}`;
}

describe('replaceRange tidies up as Word 16 does', () => {
	// What Word left of each text after its user deleted the range.
	it.each([
		// Spaces.
		['ab,[x]cd', 'ab, cd 1'], ['ab[ x ]cd', 'ab cd 1'], ['ab[ x]cd', 'abcd 1'], ['ab [x] cd', 'ab cd 1'], ['ab [ ] cd', 'ab  cd 1'], ['ab [x],cd', 'ab,cd 1'],
		['[x] cd', 'cd 1'], ['ab([x] cd', 'ab(cd 1'], ['ab"[x]-cd', 'ab" -cd 1'], ['ab[x]-cd', 'ab-cd 1'], ['ab"[x y]cd', 'ab" cd 1'], ['ab-[-x]cd', 'ab-cd 1'],
		['ab[x](cd', 'ab (cd 1'], ['ab[x ]', 'ab  1'], ['\u6f22[ x ]cd', '\u6f22cd 1'], ['ab["x"]cd', 'abcd 1'],
		// Paragraph marks: one stays when the range begins within a paragraph, and the paragraph at the beginning keeps its format.
		['ab[cd\ref]gh\rij', 'ab\rgh\rij 123'], ['ab[\ref]gh\rij', 'abgh\rij 13'], ['[ab\rcd]ef\rij', 'ef\rij 23'], ['[ab\r]cd', 'cd 2'], ['ab[\r\rcd]ef', 'ab\ref 13'],
	])('deletes %j', (marked, word) => expect(replaced(marked)).toBe(word));

	it.each([
		['ab,[x]cd', 'ab,Ncd 1'], ['ab[cd\ref]gh\rij', 'abNgh\rij 13'], ['ab[cd\r]gh', 'abN\rgh 12'], ['ab[\r\r]gh', 'abN\rgh 13'], ['[ab\rcd\r]gh', 'N\rgh 23'], ['[\r]gh', 'N\rgh 12'],
	])('types over %j', (marked, word) => expect(replaced(marked, 'N')).toBe(word));

	it('replaces exactly the range without the option', () => {
		const d = createDoc();
		d.replaceRange(0, 0, 'ab,xcd\ref');
		d.replaceRange(3, 4, '');
		d.replaceRange(3, 6, '');
		expect(d.stories[0]!.text).toBe('ab,ef');
	});

	it('joins text before a section break with the next section on request', () => {
		const make = () => {
			const d = createDoc();
			d.replaceRange(0, 0, 'one\rtwo\rthree');
			d.addSectionBreak(8);
			d.replaceRange(7, 8, '');
			[0, 4, 8].forEach((cp, i) => d.formatParagraphs(cp, cp + 1, { indentLeftTwips: 100 * (i + 1) }));
			return d;
		};
		const text = (d: ReturnType<typeof make>) => `${d.stories[0]!.text} ${d.paragraphs.map((p) => (p.format.indentLeftTwips ?? 0) / 100).join('')}`;
		const apart = make(), joined = make();
		expect(text(apart)).toBe('one\rtwo\fthree 12');
		apart.sections[0]!.removeBreak();
		expect(text(apart)).toBe('one\rtwo\rthree 123');
		joined.sections[0]!.removeBreak({ join: true });
		expect(text(joined)).toBe('one\rtwothree 12');
		expect(joined.sections).toHaveLength(1);
	});
});
