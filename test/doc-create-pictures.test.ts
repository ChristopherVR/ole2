import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { DocDocument, openStoryContext, readDocModel, readDocObjects } from '../src/index.js';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { expectRefused } from './doc-edit-assert.js';
import { emf, wmf } from './doc-metafiles.js';
import pictures from './fixtures/pictures/pictures.json' with { type: 'json' };

const file = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/doc/${name}`, import.meta.url)));
const load = (name: string) => file(`${name}.doc`);
const open = (name: string) => new DocDocument(load(name));
const png = file('objects-input-a.png'), jpg = file('objects-input-b.jpg');
const list = (doc: DocDocument) => new DocDocument(doc.serialize()).pictures.map((p) => [p.details.story, p.details.blip?.format, p.widthTwips, p.heightTwips, p.alt]);

describe('DOC inline pictures', () => {
	it('adds every picture format to a file without a Data stream', () => {
		const doc = open('rich-runs'), text = openStoryContext(doc.serialize()).text;
		expect(readCompoundFileStream(doc.serialize(), ['Data'])).toBeUndefined();
		const first = doc.addPicture(5, png, { alt: 'A picture' });
		const added = [first, doc.addPicture(6, jpg, { widthTwips: 3000 }), doc.addPicture(7, emf(500, 300)), doc.addPicture(8, wmf(400, 200), { widthTwips: 100, heightTwips: 900 })];
		expect(list(doc)).toStrictEqual([
			['main', 'png', 960, 720, 'A picture'], ['main', 'jpeg', 3000, 1500, ''], ['main', 'emf', 2835, 1701, ''], ['main', 'wmf', 100, 900, ''],
		]);
		expect(Buffer.compare(first.details.blip!.data, png)).toBe(0);
		expect(Buffer.compare(added[2]!.details.blip!.data, emf(500, 300))).toBe(0);
		expect(readDocModel(doc.serialize()).warnings).toStrictEqual([]);
		expect(doc.serialize().length).toBeGreaterThan(0);
		expect(openStoryContext(doc.serialize()).fib.flags1 & 8).toBe(8);
		for (const p of added) p.remove();
		expect(openStoryContext(doc.serialize()).text).toBe(text);
		expect(() => first.widthTwips).toThrow('stale-picture');
	});

	it('resizes, replaces and describes pictures without touching the others', () => {
		const doc = open('objects'), before = readDocObjects(doc.serialize())!;
		const [a, b, ...rest] = doc.pictures, others = rest.map((p) => p.details);
		a!.resize({ widthTwips: 2880 });
		a!.alt = 'Größe';
		b!.replace(png, { alt: 'was a JPEG' });
		doc.paragraphs[0]!.insertBefore('Moves them all');
		expect(list(doc).slice(0, 2)).toStrictEqual([['main', 'png', 2880, 2160, 'Größe'], ['main', 'png', 1200, 600, 'was a JPEG']]);
		const after = readDocObjects(doc.serialize())!;
		expect(after.inlinePictures.slice(2).map(({ cp: _, ...p }) => p)).toStrictEqual(others.map(({ cp: _, ...p }) => p));
		expect(after.oleObjects).toHaveLength(before.oleObjects.length);
		expect(after.floatingShapes.map((s) => s.spid)).toStrictEqual(before.floatingShapes.map((s) => s.spid));
		a!.alt = '';
		b!.replace(jpg, { heightTwips: 300 });
		expect(list(doc).slice(0, 2)).toStrictEqual([['main', 'png', 2880, 2160, ''], ['main', 'jpeg', 600, 300, 'was a JPEG']]);
	});

	it('adds pictures to notes, headers and cells, and keeps them through other edits', () => {
		const doc = open('structure-notes');
		doc.addPicture(doc.footnotes[0]!.cpEnd - 1, png);
		doc.headersFooters[1]!.text = 'Header';
		doc.addPicture(doc.headersFooters[1]!.cpStart, jpg);
		doc.paragraphs[0]!.insertAfter('More');
		expect(list(doc).map((p) => p.slice(0, 2))).toStrictEqual([['footnotes', 'png'], ['headers', 'jpeg']]);
		const table = open('structure-table-simple');
		table.addPicture(table.tables[0]!.rows[0]!.cells[0]!.cpStart, png, { heightTwips: 300 });
		expect(list(table)).toStrictEqual([['main', 'png', 400, 300, '']]);
		expect(table.tables[0]!.rows[0]!.cells[0]!.text).toBe('\u0001R1C1');
	});

	it('stores GIF and TIFF files as PNG, as Word does', () => {
		const doc = open('rich-runs');
		for (const name of ['gif', 'tiff-group4', 'tiff-rgb-lzw'] as const) doc.addPicture(0, Uint8Array.from(Buffer.from(pictures[name].file, 'base64')));
		doc.addFloatingPicture(0, Uint8Array.from(Buffer.from(pictures.gif.file, 'base64')));
		expect(list(doc).slice(0, 3)).toStrictEqual(Array.from({ length: 3 }, () => ['main', 'png', 43 * 15, 29 * 15, '']));
	});

	it('stores SVG files as EMF of the same size, and says why it cannot', () => {
		const svg = (body: string) => new TextEncoder().encode(`<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48">${body}</svg>`);
		const doc = open('rich-runs');
		doc.addPicture(0, svg('<circle cx="20" cy="20" r="15"/>'));
		expect(list(doc)).toStrictEqual([['main', 'emf', 1440, 720, '']]);
		expectRefused(load('rich-runs'), (d) => d.addPicture(0, svg('<g filter="url(#a)"/>')), 'unsupported-picture: the SVG file has a filter');
	});

	it('refuses other files, impossible sizes and positions inside a field code', () => {
		const bytes = load('rich-runs');
		expectRefused(bytes, (d) => d.addPicture(0, new Uint8Array([1, 2, 3])), 'unsupported-picture');
		expectRefused(bytes, (d) => d.addPicture(0, png.subarray(0, 12)), 'unsupported-picture');
		expectRefused(bytes, (d) => d.addPicture(0, png, { widthTwips: 0 }));
		expectRefused(bytes, (d) => d.addPicture(0, png, { widthTwips: 40000 }));
		expectRefused(load('main-field'), (d) => d.addPicture(d.fields[0]!.details.cpBegin + 2, png), 'field-structure');
	});
});
