import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { parseDoc } from '../src/index.js';

const load = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));

describe('top-level DOC paragraph handles', () => {
	it('runs the Word guide example', () => {
		const document = parseDoc(load('rich-runs.doc')), title = document.paragraphs[0]!, next = document.paragraphs[1]!.text;
		title.text = 'A longer title';
		title.setFormat({ alignment: 'center', spaceAfterTwips: 240 });
		title.setCharacterFormat({ bold: true, sizePt: 18, color: '1F4E79', font: 'Georgia' });
		title.insertAfter('A new paragraph');
		const saved = parseDoc(document.serialize());
		expect(saved.paragraphs.slice(0, 3).map((p) => p.text)).toEqual(['A longer title', 'A new paragraph', next]);
		expect(saved.paragraphs[0]!.format).toMatchObject({ alignment: 'center', spaceAfterTwips: 240 });
		expect(saved.paragraphs[0]!.runs.every((run) => run.directBold === true && run.directFontSizePoints === 18)).toBe(true);
		expect(saved.paragraphs[2]!.runs.some((run) => run.directFontSizePoints === 18)).toBe(false);
	});
	it('reports positions that range edits accept and that follow earlier edits', () => {
		const document = parseDoc(load('rich-runs.doc')), first = document.paragraphs[0]!, second = document.paragraphs[1]!;
		expect(first.cpStart).toBe(0);
		expect(second.cpStart).toBe(first.cpEnd);
		const length = first.text.length;
		first.text = 'Longer than it was before the edit';
		expect(second.cpStart).toBe(first.text.length + 1);
		expect(first.text.length).not.toBe(length);
		document.formatRange(second.cpStart, second.cpStart + 3, { sizePt: 33 });
		expect(second.runs[0]).toMatchObject({ text: second.text.slice(0, 3), directFontSizePoints: 33 });
	});
	it('refuses formatting through the handle of a removed paragraph', () => {
		const document = parseDoc(load('rich-runs.doc')), removed = document.paragraphs[0]!;
		removed.remove();
		const saved = document.serialize();
		expect(() => removed.setCharacterFormat({ bold: true })).toThrow();
		expect(document.serialize()).toEqual(saved);
	});
});
