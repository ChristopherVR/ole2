import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { createDoc, DocDocument } from '../src/index.js';
import { openEditSource } from '../src/doc-edit-source.js';
import { described, describedParts } from './doc-described.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`fixtures/doc/${name}.doc`, import.meta.url)));
const include = (r: { source: string }) => ({ document: fixture(r.source.replace('.doc', '')) });
const updated = (bytes: Uint8Array) => {
	const d = new DocDocument(bytes);
	return { updates: d.updateFields({ include }), bytes: d.getBytes() };
};

/** The document that Word 16 makes of the target, and ours. */
function compare(kind: string) {
	const { updates, bytes } = updated(fixture(`include-${kind}-target`));
	expect(new Set(updates.filter((u) => /INCLUDETEXT/u.test(u.instruction)).map((u) => u.status))).toEqual(new Set(['updated']));
	const word = fixture(`include-${kind}-result`), main = (b: Uint8Array) => {
		const { length } = openEditSource(b).ctx.extents.main;
		return described(b).paragraphs.slice(0, openEditSource(b).paragraphs.filter((p) => p.cpStart < length).length);
	};
	expect(main(bytes)).toEqual(main(word));
	expect(described(bytes).bookmarks).toEqual(described(word).bookmarks);
	const parts = describedParts(bytes);
	expect(parts).toEqual(describedParts(word));
	return { bytes, parts };
}

const PLAIN = (() => {
	const d = createDoc();
	d.replaceRange(0, 0, 'words');
	return d.getBytes();
})();
const target = (code: string) => {
	const d = createDoc();
	d.replaceRange(0, 0, 'before after\rlast');
	d.addField(7, code, 'old');
	return d;
};

/** After the content of a kind has come and other text has taken its place, nothing of it is left. */
function replaced(kind: string) {
	const d = target(`INCLUDETEXT "include-${kind}-source.doc"`);
	const before = describedParts(d.getBytes());
	d.updateFields({ include });
	expect(describedParts(d.getBytes())).not.toEqual(before);
	expect(d.updateFields({ include: () => ({ document: PLAIN }) })[0]).toMatchObject({ status: 'updated' });
	const direct = target('INCLUDETEXT "x.doc"');
	direct.updateFields({ include: () => ({ document: PLAIN }) });
	const word = (b: Uint8Array) => openEditSource(b).ctx.text.slice(0, openEditSource(b).ctx.extents.main.length).replace(/\u0013[^\u0014]*/u, '');
	expect(word(d.getBytes())).toBe(word(direct.getBytes()));
	return describedParts(d.getBytes());
}

describe('INCLUDETEXT brings along what Word 16 brings along', () => {
	it('footnotes and endnotes', () => {
		expect(compare('notes').parts.notes).toHaveLength(7);
		expect(replaced('notes').notes).toEqual([]);
	});

	it('comments whose text begins in the range, with their answers', () => {
		const { parts } = compare('comments');
		// Two more fields take the mark of a comment, but not the beginning of the text it is about.
		expect(parts.comments.map((c) => c.at(-1))).toEqual(['\u0005own a|', '\u0005about alpha|', '\u0005about more|two lines|', '\u0005an answer|', '\u0005own e|']);
		expect(replaced('comments').comments).toEqual([]);
	});

	it('floating pictures, shapes, groups and linked text boxes', () => {
		const { parts } = compare('drawings');
		expect(parts.shapes).toHaveLength(8);
		expect(replaced('drawings')).toMatchObject({ shapes: [], texts: [] });
	});

	it('embedded objects and controls', () => {
		const { bytes, parts } = compare('objects');
		expect(parts.objects.map((o) => o[1])).toEqual(['Word.Document.8', 'Forms.CheckBox.1']);
		const streams = (b: Uint8Array) => openEditSource(b).objects.oleObjects.map((o) => o.streams.filter((x) => x !== '\u0003PRINT').length);
		expect(streams(bytes)).toEqual(streams(fixture('include-objects-source')));
		expect(replaced('objects').objects).toEqual([]);
	});

	it('section breaks with their page setup, headers and footers', () => {
		const { parts } = compare('sections');
		expect(parts.sections).toHaveLength(4);
		// The section after the breaks takes over the headers when it has none of its own.
		const { sections } = replaced('sections');
		expect(sections).toHaveLength(1);
		expect(sections[0]!.at(-1)).toContain('foot two||');
	});

	it('leaves the field alone where Word gives an error or breaks the document', () => {
		const reason = (kind: string, change: (d: DocDocument) => number, code = '') => {
			const d = createDoc();
			d.replaceRange(0, 0, 'before after\rlast');
			d.addField(change(d as DocDocument), `INCLUDETEXT "include-${kind}-source.doc"${code}`, 'old');
			return d.updateFields({ include })[0]!;
		};
		const note = (d: DocDocument) => {
			d.addFootnote(3, 'note text');
			return openEditSource(d.getBytes()).structure.footnotes[0]!.range.cpStart + 4;
		};
		expect(reason('notes', note)).toMatchObject({ status: 'skipped', reason: 'note-outside-main-text', result: 'old' });
		expect(reason('drawings', note)).toMatchObject({ reason: 'drawing-outside-main-text' });
		// Comments stay behind there, and a section break is a character without a section.
		expect(reason('comments', note)).toMatchObject({ status: 'updated' });
		expect(reason('sections', note)).toMatchObject({ status: 'updated' });
		expect(reason('sections', (d) => {
			d.paragraphs[1]!.insertTableBefore({ rows: 1, columns: 1 });
			return openEditSource(d.getBytes()).structure.tables[0]!.start;
		})).toMatchObject({ reason: 'section-in-table' });
		expect(reason('notes', () => 7, ' \\* MERGEFORMAT')).toMatchObject({ reason: 'unsupported-format' });
	});
});
