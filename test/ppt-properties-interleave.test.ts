import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { PptDocument } from '../src/ppt-document.js';

const load = () => new Uint8Array(readFileSync(new URL('./fixtures/ppt/native-text.ppt', import.meta.url)));

describe('presentation and property edits on one document', () => {
	it('keeps property edits made between slide edits', () => {
		const doc = new PptDocument(load());
		doc.slides[0]!.texts[0]!.text = 'First longer replacement title';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		doc.documentProperties.setCustom('Reviewed', true);
		doc.slides[0]!.texts[0]!.text = 'Second and even longer replacement title';
		const reopened = new PptDocument(doc.serialize());
		expect(reopened.slides[0]!.texts[0]!.text).toBe('Second and even longer replacement title');
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
		expect(JSON.stringify(reopened.documentProperties.custom)).toContain('Reviewed');
	});
	it('keeps slide edits when a property edit follows', () => {
		const doc = new PptDocument(load());
		doc.slides[0]!.texts[0]!.text = 'First longer replacement title';
		doc.documentProperties.setBuiltIn('title', 'Changed title');
		expect(doc.slides[0]!.texts[0]!.text).toBe('First longer replacement title');
		doc.slides[0]!.texts[0]!.formatCharacters(0, 5, { bold: true });
		const reopened = new PptDocument(doc.serialize());
		expect(reopened.slides[0]!.texts[0]!.text).toBe('First longer replacement title');
		expect(reopened.documentProperties.builtIn.title).toBe('Changed title');
	});
});
