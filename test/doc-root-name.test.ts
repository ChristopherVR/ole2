import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument, parseDoc, parseOle2, parseXls, readDocModel } from '../src/index.js';
import { withRootName } from '../src/doc-root-name.js';

const root = (b: Uint8Array) => (new DataView(b.buffer, b.byteOffset).getUint32(0x30, true) + 1) * 512;

/** A document whose root entry is named with a path without the zero at its end, as one program writes it. */
function renamed(): Uint8Array {
	const d = createDoc();
	d.replaceRange(0, 0, 'one\rtwo');
	const b = d.serialize(), at = root(b);
	b.fill(0, at, at + 64);
	[...'Y:\\Desktop\\~'].forEach((c, i) => { b[at + i * 2] = c.charCodeAt(0); });
	b[at + 64] = 22;
	return b;
}

describe('DOC files with an invalid name in the root entry', () => {
	it('opens them, returns them unchanged without an edit and writes a valid name with one', () => {
		const file = renamed();
		for (const open of [(b: Uint8Array) => new DocDocument(b), (b: Uint8Array) => parseDoc(b), (b: Uint8Array) => parseDoc(b, { repair: true })]) {
			const d = open(file);
			expect(d.paragraphs.map((p) => p.text)).toStrictEqual(['one', 'two']);
			expect(d.serialize()).toStrictEqual(file);
			d.paragraphs[1]!.text = 'changed';
			const saved = d.serialize();
			expect(withRootName(saved)).toBe(saved);
			expect(new TextDecoder('utf-16le').decode(saved.subarray(root(saved), root(saved) + 20))).toBe('Root Entry');
			expect(parseDoc(saved).paragraphs.map((p) => p.text)).toStrictEqual(['one', 'changed']);
		}
		expect(parseOle2(file).kind).toBe('doc');
		expect(readDocModel(file)).toBeDefined();
	});

	it('leaves the container reader and the other formats strict', () => {
		expect(() => parseOle2(renamed(), { expect: 'cfb' })).toThrow('Invalid root directory entry');
		expect(() => parseXls(renamed())).toThrow('Invalid root directory entry');
		const damaged = renamed();
		damaged[root(damaged) + 66] = 1;
		expect(withRootName(damaged)).toBe(damaged);
		expect(() => new DocDocument(damaged)).toThrow('Invalid root directory entry');
	});
});
