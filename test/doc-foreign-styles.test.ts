import { describe, expect, it } from 'vitest';
import { openEditSource, writeEdit } from '../src/doc-edit-source.js';
import { withIdentifier } from '../src/doc-edit-styles.js';
import { createDoc, DocDocument } from '../src/index.js';

/** A document whose styles got other names, as those of Word in another language have. */
function renamed(names: Readonly<Record<string, string>>): DocDocument {
	const d = createDoc({ builtInStyles: true });
	d.replaceRange(0, 0, 'text');
	const s = openEditSource(d.getBytes()), { fc, lcb } = s.ctx.pair(1);
	const sheet = s.ctx.table.slice(fc, fc + lcb);
	const wide = (t: string) => Uint8Array.from([...t].flatMap((c) => [c.charCodeAt(0) & 0xff, c.charCodeAt(0) >> 8]));
	for (const [from, to] of Object.entries(names)) {
		const old = [from.length, 0, ...wide(from), 0, 0];
		const at = sheet.findIndex((_, i) => old.every((b, k) => sheet[i + k] === b));
		expect([at > 0, to.length]).toEqual([true, from.length]);
		sheet.set(wide(to), at + 2);
	}
	return new DocDocument(writeEdit(s, { tables: new Map([[1, sheet]]) }));
}

describe('built-in styles in files of other languages and versions', () => {
	it('does not add a style twice that has another name or a second one', () => {
		// Word 16 does not open a file with two styles of one kind or name.
		const d = renamed({ 'Heading 3': 'Titre 3,h', Title: 'Titre' });
		const sti = () => openEditSource(d.getBytes()).formatting.styles.flatMap((s) => (s ? [s.sti] : [])).filter((x) => x < 0xffe);
		d.addBuiltInStyles();
		expect(new Set(sti()).size).toBe(sti().length);
		expect(d.styles.filter((s) => s.name === 'Title')).toHaveLength(0);
		for (const name of ['Heading 3', 'Title', 'H', 'titre 3']) expect(() => d.addStyle({ name }), name).toThrow('style-exists');
	});

	it('leaves the list of kinds alone in a file of Word 2003', () => {
		// Measured: Word 16 takes a style with a later identifier there, but no longer list.
		const sheet = (end: number) => {
			const out = new Uint8Array(2 + 22 + end * 4), v = new DataView(out.buffer);
			v.setUint16(0, 22 + end * 4, true);
			v.setUint16(8, end, true);
			v.setUint16(22, 4, true);
			return out;
		};
		expect(withIdentifier(sheet(156), 200)).toEqual(sheet(156));
		expect(withIdentifier(sheet(267), 300)).toHaveLength(2 + 22 + 376 * 4);
	});
});
