import { readdirSync, readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	buildCompoundFile, createDoc, decryptOfficeDocument, DocDocument, listCompoundFile, openStoryContext, parseDoc, readDocModel, readDocObjects,
} from '../src/index.js';
import { expectRefused } from './doc-edit-assert.js';

const folder = new URL('./fixtures/doc/', import.meta.url);
const load = (name: string) => new Uint8Array(readFileSync(new URL(name, folder)));
const png = load('objects-input-a.png'), jpg = load('objects-input-b.jpg');
/** Whether the file holds a text in 8 or 16 bit characters. */
const holds = (bytes: Uint8Array, text: string) => {
	const all = Buffer.from(bytes);
	return all.includes(Buffer.from(text, 'latin1')) || all.includes(Buffer.from(text, 'utf16le'));
};
const holdsData = (bytes: Uint8Array, data: Uint8Array) => Buffer.from(bytes).includes(Buffer.from(data.subarray(60, 200)));

/** The model without places in the file and numbers of stored pictures, with neighbouring runs of equal formatting joined. */
function shape(bytes: Uint8Array): unknown {
	const { styles, sections } = readDocModel(bytes)!;
	const { fields, bookmarks, inlinePictures, floatingShapes, oleObjects } = readDocObjects(bytes)!;
	const seen = JSON.stringify([fields, bookmarks, inlinePictures, floatingShapes, oleObjects, styles, sections.map((s) => s.section)],
		(key, value: unknown) => (['dataOffset', 'blipIndex'].includes(key) ? undefined : key === 'blip' && value ? { ...value, index: undefined } : value instanceof Uint8Array ? Buffer.from(value).toString('base64') : value));
	const document = new DocDocument(bytes);
	const runs = document.stories.flatMap((s) => s.paragraphs).map((p) => {
		const out: [string, string][] = [];
		for (const r of p.runs) {
			const format = JSON.stringify(r.format), last = out.at(-1);
			if (last?.[1] === format) last[0] += r.text;
			else out.push([r.text, format]);
		}
		return [p.styleIndex, p.format, p.markFormat, out];
	});
	return [seen, runs, document.autoText.map((e) => [e.name, e.text])];
}

describe('compact', () => {
	it('leaves nothing of replaced and deleted content in the file', { timeout: 30_000 }, () => {
		const document = parseDoc(createDoc().serialize());
		const [first] = document.paragraphs;
		first!.text = 'SecretBody ünd Ωmega\nKeep\nLast';
		const secrets = ['SecretBody'];
		const add = (name: string) => { secrets.push(name); return name; };
		document.paragraphs[1]!.insertTableAfter({ rows: 2, columns: 2, texts: [[add('SecretCell'), 'b'], ['c', 'd']] });
		document.documentProperties.setBuiltIn('title', 'SecretTitle');
		const picture = document.addPicture(2, png), object = document.addObject(3, { data: new TextEncoder().encode(add('SecretObject').repeat(300)), fileName: add('SecretFile.bin') });
		const drawing = document.addFloatingPicture(1, jpg), art = document.addShape(1, { wordArt: { text: add('SecretArt'), font: 'Impact' } });
		const box = document.addTextBox(1, add('SecretBox')), comment = document.addComment(0, 3, add('SecretComment'));
		const note = document.addFootnote(1, add('SecretNote')), chart = document.addChart(1, { type: 'column', title: add('SecretChart'), categories: ['A'], series: [{ name: add('SecretSeries'), values: [1] }] });
		document.addBookmark(add('SecretMark'), 0, 1);
		document.setVariable(add('SecretName'), add('SecretValue'));
		const field = document.addFormField(1, { type: 'text', name: 'Form1', defaultText: add('SecretDefault') });
		document.formatRange(0, 5, { font: add('SecretFont') });
		const before = document.serialize();
		for (const text of secrets) expect([text, holds(before, text)]).toStrictEqual([text, true]);
		expect([holdsData(before, png), holdsData(before, jpg)]).toStrictEqual([true, true]);

		for (const item of [chart, field, note, comment, box, art, drawing, object, picture]) item.remove();
		document.tables[0]!.remove();
		document.bookmarks.forEach((b) => b.remove());
		document.setVariable('SecretName', undefined);
		document.documentProperties.setBuiltIn('title', 'Public');
		secrets.push('SecretTitle');
		document.paragraphs[0]!.text = 'Public';
		const edited = document.serialize();
		expect(secrets.some((text) => holds(edited, text))).toBe(true);
		const kept = shape(edited);
		document.compact();
		const bytes = document.serialize();
		// Names in the lists of fonts and authors stay.
		expect(secrets.filter((text) => holds(bytes, text))).toStrictEqual(['SecretFont']);
		expect([holdsData(bytes, png), holdsData(bytes, jpg)]).toStrictEqual([false, false]);
		expect(shape(bytes)).toStrictEqual(kept);
		expect(listCompoundFile(bytes).nodes.filter((n) => n.path[0] === 'ObjectPool' && n.path.length > 1)).toStrictEqual([]);
		// Later edits build on the compact file.
		document.paragraphs[0]!.text = 'Public again';
		expect(document.paragraphs.map((p) => p.text)).toStrictEqual(['Public again', 'Keep', 'Last']);
		expect(holds(document.serialize(), 'SecretBody')).toBe(false);
	});

	it('keeps content, formatting, objects and AutoText of every fixture', { timeout: 30_000 }, () => {
		for (const name of readdirSync(folder).filter((f) => /\.do[ct]$/u.test(f))) {
			const bytes = load(name), document = new DocDocument(bytes), kept = shape(bytes);
			document.compact();
			const once = document.serialize();
			expect(shape(once), name).toStrictEqual(kept);
			expect(readDocModel(once).warnings, name).toStrictEqual(readDocModel(bytes).warnings);
			document.compact();
			expect(Buffer.compare(document.serialize(), once), name).toBe(0);
		}
	});

	it('moves used pictures, form fields, large formatting and entries of a template', () => {
		const document = new DocDocument(load('template-autotext.dot'));
		document.paragraphs[0]!.text = 'Gone\nPicture\nTable';
		document.addPicture(1, jpg).remove();
		document.addPicture(1, png);
		document.addFloatingPicture(1, jpg).remove();
		document.addFloatingPicture(1, png);
		document.addFormField(2, { type: 'checkbox', checked: true });
		document.paragraphs[2]!.insertTableAfter({ rows: 1, columns: 30 });
		document.addAutoText('extra', { text: 'SecretEntry' }).remove();
		document.addAutoText('kept', { text: 'Kept Ω' });
		document.paragraphs[0]!.text = document.paragraphs[0]!.text.replace('Gone', 'Here');
		const kept = shape(document.serialize());
		document.compact();
		const bytes = document.serialize();
		expect(shape(bytes)).toStrictEqual(kept);
		expect([holds(bytes, 'SecretEntry'), holds(bytes, 'Gone'), holdsData(bytes, jpg)]).toStrictEqual([false, false, false]);
		expect([document.autoText.length, document.formFields[0]!.value]).toStrictEqual([4, true]);
	});

	it('stores large row formatting without a style of its own', () => {
		// With a sprmPIstd 0 in front of them Word gave the columns of such a table other widths.
		const document = createDoc();
		document.paragraphs[0]!.insertTableAfter({ rows: 2, columns: 40 });
		document.compact();
		const bytes = document.serialize();
		const data = Buffer.from(listCompoundFile(bytes).nodes.find((n) => n.path.join('/') === 'Data')!.data!);
		expect(data.length).toBeGreaterThan(800);
		expect(data.includes(Uint8Array.of(0x00, 0x46, 0, 0))).toBe(false);
		expect(new DocDocument(bytes).tables[0]!.rows[1]!.cells).toHaveLength(40);
	});

	it('compacts a document that is saved with a password', () => {
		const document = parseDoc(new DocDocument(load('objects.doc')).serialize({ password: 'pw' }), { password: 'pw' });
		const last = document.paragraphs.at(-1)!;
		last.text = 'SecretText';
		last.text = 'Public';
		document.compact();
		const kept = shape(document.getBytes());
		const saved = document.serialize({ password: 'pw' });
		expect(shape(parseDoc(saved, { password: 'pw' }).getBytes())).toStrictEqual(kept);
		expect(holds(decryptOfficeDocument(saved, 'pw'), 'SecretText')).toBe(false);
	});

	/** `rich-runs.doc` with a table for FIB pair `pair`, and `tail` after the document stream. */
	const withTable = (pair: number, make: (tailAt: number) => Uint8Array, tail = new Uint8Array(0)) => {
		const input = load('rich-runs.doc'), { word, table } = openStoryContext(input);
		const own = make(word.length);
		const newWord = new Uint8Array(Buffer.concat([word, tail]));
		const view = new DataView(newWord.buffer);
		view.setUint32(154 + pair * 8, table.length, true);
		view.setUint32(158 + pair * 8, own.length, true);
		const { nodes, options } = listCompoundFile(input);
		return buildCompoundFile(nodes.map((n) => (n.path[0] === 'WordDocument' ? { ...n, data: newWord } : /Table$/u.test(n.path[0]!) ? { ...n, data: new Uint8Array(Buffer.concat([table, own])) } : n)), options);
	};
	const fontTable = (place: number) => {
		const own = Buffer.alloc(22);
		own.writeUInt16LE(1, 2);
		own.writeUInt32LE(place, 10);
		return new Uint8Array(own);
	};

	it('moves embedded fonts', () => {
		const font = new Uint8Array(Buffer.concat([Buffer.from([40, 0, 0, 0]), Buffer.from('embedded font data, 36 characters   ')]));
		const document = new DocDocument(withTable(61, fontTable, font));
		document.compact();
		const { word, table, pair } = openStoryContext(document.serialize());
		const { fc, lcb } = pair(61);
		const place = new DataView(table.buffer, table.byteOffset + fc, lcb).getUint32(10, true);
		expect(Buffer.from(word.subarray(place, place + 40)).equals(Buffer.from(font))).toBe(true);
	});

	it('refuses what it cannot move and leaves the document as it is', () => {
		expectRefused(withTable(61, () => fontTable(0x7ffffff0)), (d) => d.compact(), 'invalid-table-61');
		expectRefused(withTable(10, () => new Uint8Array(4)), (d) => d.compact(), 'unknown-table-10');
	});

	it('leaves out what is stored where [MS-DOC] reserves a table', () => {
		const plain = new DocDocument(load('rich-runs.doc')), document = new DocDocument(withTable(25, () => new Uint8Array(4)));
		plain.compact();
		document.compact();
		expect(document.serialize()).toStrictEqual(plain.serialize());
	});

	/** A document in which the table for FIB pair `pair` lies outside the stream or holds other bytes. */
	const withDamage = (input: Uint8Array, pair: number, kind: 'outside' | 'cut' | 'filled' | 'random') => {
		const ctx = openStoryContext(input), { fc, lcb } = ctx.pair(pair), word = ctx.word.slice(), table = ctx.table.slice();
		const view = new DataView(word.buffer);
		if (kind === 'outside') view.setUint32(154 + pair * 8, 0x7fffff00, true);
		if (kind === 'cut') view.setUint32(158 + pair * 8, lcb - 1, true);
		if (kind === 'filled') table.fill(255, fc, fc + lcb);
		for (let i = 0, seed = pair; kind === 'random' && i < lcb; i++) table[fc + i] = (seed = (seed * 1103515245 + 12345) & 0x7fffffff) >> 16;
		const { nodes, options } = listCompoundFile(input);
		return buildCompoundFile(nodes.map((n) => (n.path.length > 1 ? n : n.path[0] === 'WordDocument' ? { ...n, data: word } : n.path[0] === ctx.fib.tableStreamName ? { ...n, data: table } : n)), options);
	};

	it('leaves out damaged tables on request that the text does not need', () => {
		// Word 16 opened every such file with the same text; see docs/limitations.md.
		const lines = (d: DocDocument) => d.stories.map((s) => s.paragraphs.map((p) => [p.text, p.format, p.runs.map((r) => [r.text, r.format])]));
		const tagged = new DocDocument(load('structure-notes.doc'));
		tagged.addSmartTag(0, 3, { namespace: 'urn:x', name: 'city', attributes: [{ name: 'a', value: 'b' }] });
		tagged.addComment(0, 5, 'range');
		tagged.setVariable('one', '1');
		const input = tagged.serialize();
		tagged.compact();
		const groups: Record<string, number[]> = {
			'comment-ranges': [37, 42, 43], 'smart-tags': [114, 115, 117, 118], commands: [24], variables: [60], 'associated-strings': [32], 'comment-dates': [112], 'revision-ids': [113],
		};
		const { pair } = openStoryContext(input);
		for (const [what, tables] of Object.entries(groups)) {
			for (const table of tables) {
				expect(pair(table).lcb, `${table}`).toBeGreaterThan(0);
				for (const kind of ['outside', 'cut', 'filled', 'random'] as const) {
					// Any bytes between its first and last are a table of commands.
					if (what === 'commands' && kind === 'random') continue;
					const document = new DocDocument(withDamage(input, table, kind));
					expect(document.compact({ dropDamaged: true }), `${table} ${kind}`).toEqual([{ what, tables }]);
					expect(lines(document)).toStrictEqual(lines(tagged));
					expect(document.comments).toHaveLength(tagged.comments.length);
					const after = openStoryContext(document.serialize());
					expect(tables.map((i) => after.pair(i).lcb)).toStrictEqual(tables.map(() => 0));
					expect(new DocDocument(document.serialize()).compact({ dropDamaged: true })).toStrictEqual([]);
				}
				expectRefused(withDamage(input, table, 'outside'), (d) => d.compact(), `invalid-table-${table}`);
			}
		}
		const marked = new DocDocument(load('field-results.doc'));
		const one = new DocDocument(withDamage(marked.serialize(), 22, 'cut'));
		expect([marked.bookmarks.length > 0, one.compact({ dropDamaged: true }), one.bookmarks.length]).toEqual([true, [{ what: 'bookmarks', tables: [21, 22, 23] }], 0]);
		const checked = new DocDocument(withDamage(load('field-chapters.doc'), 55, 'random'));
		expect(checked.compact({ dropDamaged: true })).toEqual([{ what: 'spelling', tables: [55] }]);
		const other = new DocDocument(withTable(10, () => new Uint8Array(4)));
		expect(other.compact({ dropDamaged: true })).toEqual([{ what: 'unknown', tables: [10] }]);
		// Styles, fonts, notes, fields and the like still refuse.
		for (const table of [1, 2, 3, 4, 6, 15, 31]) expectRefused(withDamage(input, table, 'outside'), (d) => d.compact({ dropDamaged: true }), `invalid-table-${table}`);
	});

	it('finds nothing damaged in the fixtures', { timeout: 30_000 }, () => {
		for (const name of readdirSync(folder).filter((f) => /\.do[ct]$/u.test(f))) {
			const plain = new DocDocument(load(name)), document = new DocDocument(load(name));
			plain.compact();
			expect(document.compact({ dropDamaged: true }), name).toStrictEqual([]);
			expect(Buffer.compare(document.serialize(), plain.serialize()), name).toBe(0);
		}
	});

	it('leaves out damaged pictures on request', () => {
		const input = new DocDocument(load('objects.doc'));
		const pictures = input.pictures.length;
		const noData = (bytes: Uint8Array) => {
			const { nodes, options } = listCompoundFile(bytes);
			return buildCompoundFile(nodes.map((n) => (n.path[0] === 'Data' ? { ...n, data: n.data!.subarray(0, 100) } : n)), options);
		};
		const cut = noData(input.serialize());
		const text = new DocDocument(cut).paragraphs.map((p) => p.text);
		expectRefused(cut, (d) => d.compact(), 'invalid-picture');
		const document = new DocDocument(cut);
		const [loss] = document.compact({ dropDamaged: true });
		expect([loss!.what, loss!.tables, loss!.count! > 0, pictures > 0]).toEqual(['picture', [], true, true]);
		expect(document.paragraphs.map((p) => p.text)).toStrictEqual(text);
		expect(document.compact()).toStrictEqual([]);
		const form = new DocDocument(noData(load('form-fields.doc')));
		expect(form.compact({ dropDamaged: true })).toEqual([{ what: 'form-data', tables: [], count: 3 }]);
	});

	it('compacts when it saves, on request', () => {
		const document = createDoc();
		document.paragraphs[0]!.text = 'SecretText';
		const paragraph = document.paragraphs[0]!;
		paragraph.text = 'Public';
		expect(holds(document.serialize(), 'SecretText')).toBe(true);
		const saved = document.serialize({ compact: true });
		expect([holds(saved, 'SecretText'), holds(saved, 'Public')]).toEqual([false, true]);
		paragraph.text = 'Public again';
		expect(new DocDocument(document.serialize({ compact: { dropUnused: true } })).paragraphs[0]!.text).toBe('Public again');
		const locked = document.serialize({ compact: true, password: 'pw' });
		expect(parseDoc(locked, { password: 'pw' }).paragraphs[0]!.text).toBe('Public again');
		expect(() => new DocDocument(withTable(10, () => new Uint8Array(4))).serialize({ compact: true })).toThrow('unknown-table-10');
	});

	it('drops unused styles, fonts and names on request', () => {
		const document = createDoc({ builtInStyles: true });
		const base = document.addStyle({ name: 'Base of used', character: { font: 'Georgia' } });
		const used = document.addStyle({ name: 'Used', basedOn: base.istd });
		document.addStyle({ name: 'Secret project', character: { font: 'Verdana' } });
		const last = document.addStyle({ name: 'Letters', type: 'character', character: { font: 'Consolas' } });
		document.replaceRange(0, 0, 'one two three');
		document.paragraphs[0]!.setFormat({ styleId: used.istd });
		document.formatRange(0, 3, { styleId: last.istd });
		for (const author of ['First Author', 'Former Author', 'Last Author', 'Second Former Author']) {
			document.recordChanges = { author };
			document.replaceRange(4, 4, `${author} `);
			document.addComment(0, 3, 'note', { author: `${author} C` });
		}
		document.recordChanges = undefined;
		for (const r of [...document.revisions]) if (r.author?.includes('Former')) r.accept();
		for (const c of [...document.comments]) if (c.author?.includes('Former')) c.remove();
		const people = (d: DocDocument) => [d.revisions.map((r) => r.author), d.comments.map((c) => c.author)];
		const before = people(document);
		const names = (d: DocDocument) => d.styles.map((s) => s.name);
		const kept = new DocDocument(document.serialize());
		kept.compact();
		expect(names(kept)).toContain('Secret project');
		const look = kept.paragraphs.map((p) => p.runs.map((r) => [r.text, r.format]));
		kept.compact({ dropUnused: true });
		const small = new DocDocument(kept.serialize());
		expect(names(small)).toEqual(expect.arrayContaining(['Normal', 'Base of used', 'Used', 'Letters']));
		expect(names(small).some((n) => ['Secret project', 'Title', 'Table Grid'].includes(n))).toBe(false);
		expect(small.paragraphs.map((p) => p.runs.map((r) => [r.text, r.format]))).toEqual(look);
		const { fonts } = readDocModel(small.serialize())!;
		expect(fonts.map((f) => f.name)).toEqual(expect.arrayContaining(['Calibri', 'Georgia', 'Consolas']));
		expect(fonts.map((f) => f.name)).not.toContain('Verdana');
		expect(people(small)).toEqual(before);
		expect(before).toEqual([['Last Author', 'First Author'], ['Last Author C', 'First Author C']]);
		expect(holds(kept.serialize(), 'Former Author C')).toBe(false);
		// The text itself still says so once.
		expect(Buffer.from(kept.serialize()).toString('latin1').split('Former Author').length - 1).toBe(2);
		// A place that became free takes a new style again.
		expect(small.addStyle({ name: 'Title' }).name).toBe('Title');
	});
});
