import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, readDocModel } from '../src/index.js';
import { parseDoc } from '../src/ole2-document.js';
import { expectRefused } from './doc-edit-assert.js';

const bytes = new Uint8Array(readFileSync(new URL('./fixtures/doc/form-fields.doc', import.meta.url)));
const reopen = (doc: DocDocument) => {
	const saved = doc.serialize();
	expect(readDocModel(saved).warnings).toStrictEqual([]);
	return new DocDocument(saved);
};
const state = (doc: DocDocument) => doc.formFields.map((f) => [f.type, f.name, f.value]);

describe('DOC form fields', () => {
	it('reads what Word stores', () => {
		const doc = new DocDocument(bytes);
		expect(state(doc)).toStrictEqual([['text', 'Text1', 'HELLO'], ['checkbox', 'Check1', false], ['dropdown', 'Drop1', 2]]);
		const [text, check, drop] = doc.formFields.map((f) => f.details);
		expect(text).toMatchObject({ textType: 'regular', defaultText: 'deflt', maxLength: 20, enabled: true });
		expect(check).toMatchObject({ defaultChecked: true, sizePt: 14, calculateOnExit: true });
		expect(drop).toMatchObject({ entries: ['one', 'two', 'three'], defaultSelected: 1, helpText: 'helpme', statusText: 'stat' });
		expect(doc.formsOnly).toBe(false);
	});

	it('fills in, changes and deletes fields', () => {
		const doc = new DocDocument(bytes), [text, check, drop] = doc.formFields;
		text!.value = 'Longer than it was';
		text!.setFormat({ name: 'Renamed', maxLength: 0, format: 'Uppercase' });
		check!.value = true;
		check!.setFormat({ sizePt: null, helpText: 'Tick' });
		drop!.setFormat({ entries: ['p', 'q'] });
		expect(drop!.value).toBe(1);
		drop!.value = 0;
		const after = reopen(doc);
		expect(state(after)).toStrictEqual([['text', 'Renamed', 'Longer than it was'], ['checkbox', 'Check1', true], ['dropdown', 'Drop1', 0]]);
		expect(after.formFields[1]!.details).toMatchObject({ sizePt: undefined, helpText: 'Tick', defaultChecked: true, calculateOnExit: true });
		expect(after.bookmarks.map((b) => b.name).sort()).toStrictEqual(['Check1', 'Drop1', 'Renamed']);
		check!.remove();
		text!.remove();
		expect(state(reopen(doc))).toStrictEqual([['dropdown', 'Drop1', 0]]);
		expect(doc.bookmarks.map((b) => b.name)).toStrictEqual(['Drop1']);
		expect(doc.paragraphs.slice(0, 2).map((p) => p.text)).toStrictEqual(['Text: ', 'Check: ']);
	});

	it('adds every type, also under a password', () => {
		const doc = createDoc();
		doc.paragraphs[0]!.text = 'A\nB\nC';
		doc.addFormField(1, { type: 'text', name: 'Who', text: 'Ann', maxLength: 5, characterFormat: { bold: true } });
		doc.addFormField(doc.paragraphs[1]!.cpEnd - 1, { type: 'checkbox', defaultChecked: true, sizePt: 12 });
		doc.addFormField(doc.paragraphs[2]!.cpEnd - 1, { type: 'dropdown', entries: ['x', 'y'], defaultSelected: 1 });
		doc.addFormField(0, { type: 'text', textType: 'number', format: '0.00' });
		doc.formsOnly = true;
		const expected = [['text', 'Text1', '\u2002'.repeat(5)], ['text', 'Who', 'Ann'], ['checkbox', 'Check1', true], ['dropdown', 'Dropdown1', 1]];
		expect(state(reopen(doc))).toStrictEqual(expected);
		expect(reopen(doc).formsOnly).toBe(true);
		const locked = parseDoc(doc.serialize({ password: 'secret' }), { password: 'secret' });
		expect(state(locked)).toStrictEqual(expected);
	});

	it('refuses what a form field cannot hold', () => {
		expectRefused(bytes, (d) => d.formFields[0]!.setFormat({ checked: true }), 'invalid-form-field');
		expectRefused(bytes, (d) => { d.formFields[0]!.value = 'x'.repeat(21); }, 'invalid-form-field');
		expectRefused(bytes, (d) => { d.formFields[2]!.value = 3; });
		expectRefused(bytes, (d) => d.formFields[0]!.setFormat({ name: 'Drop1' }), 'duplicate-bookmark');
		expectRefused(bytes, (d) => d.addFormField(0, { type: 'dropdown', entries: Array.from({ length: 26 }, String) }), 'invalid-form-field');
		expectRefused(bytes, (d) => { d.fields[0]!.instruction = 'FORMTEXT x'; }, 'form-field');
	});
});
