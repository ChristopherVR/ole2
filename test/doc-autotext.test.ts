import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, createDoc, parseDoc, readDocModel } from '../src/index.js';

const word = () => new DocDocument(new Uint8Array(readFileSync(new URL('./fixtures/doc/template-autotext.dot', import.meta.url))));
const texts = (d: DocDocument) => d.autoText.map((e) => [e.name, e.text]);
const reopen = (d: DocDocument) => {
	const saved = d.serialize();
	expect(readDocModel(saved).warnings).toEqual([]);
	return new DocDocument(saved);
};
const original = [['greet', 'Dear Sir or Madam,'], ['Bold para', 'Bold words here\r'], ['alpha', 'Dear']];

describe('AutoText entries', () => {
	it('reads the entries of a template Word wrote', () => {
		const d = word();
		expect(d.isTemplate).toBe(true);
		expect(texts(d)).toEqual(original);
		expect(d.autoText[0]).toMatchObject({ type: 'autoText', style: 'Normal', cpStart: 0, cpEnd: 18 });
		expect(d.paragraphs.map((p) => p.text)).toEqual(['Template text']);
		expect(createDoc().autoText).toEqual([]);
	});

	it('changes, renames, adds and removes entries and leaves the text of the template alone', () => {
		const d = word();
		const [greet, bold, alpha] = d.autoText;
		greet!.text = 'Hello,\nall';
		bold!.name = 'Renamed';
		alpha!.remove();
		d.addAutoText('closing', { text: 'Yours\n', format: { italic: true } });
		const back = reopen(d);
		expect(texts(back)).toEqual([['greet', 'Hello,\rall'], ['Renamed', 'Bold words here\r'], ['closing', 'Yours\r']]);
		expect(back.paragraphs.map((p) => p.text)).toEqual(['Template text']);
		back.editAutoText((content) => {
			const { cpStart } = back.autoText[1]!;
			expect(content.paragraphs.map((p) => p.runs[0]?.format?.bold ?? false)).toEqual([false, false, true, false, false, false, false]);
			content.formatRange(cpStart, cpStart + 4, { underline: 'single' });
			content.paragraphs[0]!.insertTableAfter({ rows: 1, columns: 2, texts: [['a', 'b']] });
		});
		expect(texts(reopen(back))).toEqual([['greet', 'Hello,\ra\u0007b\u0007\u0007all'], ['Renamed', 'Bold words here\r'], ['closing', 'Yours\r']]);
		expect(() => alpha!.text).toThrow('stale-autotext');
	});

	it('keeps the entries when the template itself changes, and properties when the entries do', () => {
		const d = word();
		d.autoText[0]!.text = 'A much longer greeting than there was before';
		d.paragraphs[0]!.insertAfter('More text');
		d.addFootnote(3, 'A note');
		d.autoText[2]!.text = 'Omega';
		const back = reopen(d);
		expect(texts(back).map(([, text]) => text)).toEqual(['A much longer greeting than there was before', 'Bold words here\r', 'Omega']);
		expect(back.paragraphs.map((p) => p.text)).toEqual(['Template\u0002 text'.replace('Template\u0002', 'Tem\u0002plate'), 'More text']);
		while (back.autoText.length) back.autoText[0]!.remove();
		expect(reopen(back).autoText).toEqual([]);
	});

	it('gives a new template its first entry, also under a password', () => {
		const d = createDoc();
		d.paragraphs[0]!.text = 'Letter';
		expect(() => d.addAutoText('one', { text: 'x' })).toThrow('not-a-template');
		d.isTemplate = true;
		d.addAutoText('one', { text: 'First entry' });
		d.addAutoText('two', { text: 'Second\nentry\n', format: { bold: true } });
		expect(texts(reopen(d))).toEqual([['one', 'First entry'], ['two', 'Second\rentry\r']]);
		for (const scheme of ['rc4-cryptoapi', 'rc4', 'xor'] as const) {
			const back = parseDoc(d.serialize({ password: 'p', scheme }), { password: 'p' });
			expect(texts(back)).toEqual([['one', 'First entry'], ['two', 'Second\rentry\r']]);
			back.autoText[0]!.text = 'Changed';
			expect(texts(parseDoc(back.serialize(), { password: 'p' }))[0]).toEqual(['one', 'Changed']);
		}
	}, 30_000);

	it('refuses bad names and texts without a trace', () => {
		const d = word();
		const before = d.serialize();
		for (const [edit, reason] of [
			[() => d.addAutoText('GREET', { text: 'x' }), 'duplicate-autotext-name'],
			[() => d.addAutoText('x'.repeat(33), { text: 'x' }), 'invalid-autotext-name'],
			[() => { d.autoText[0]!.name = ''; }, 'invalid-autotext-name'],
			[() => d.addAutoText('ok', { text: 'a\u0007b' }), 'invalid-text'],
			[() => { d.isTemplate = false; }, 'template-has-autotext'],
			[() => createDoc().editAutoText(() => {}), 'no-autotext'],
		] as const) expect(edit).toThrow(reason);
		expect(() => d.editAutoText((content) => content.replaceRange(10, 25, ''))).toThrow();
		expect(d.serialize()).toEqual(before);
	});
});
