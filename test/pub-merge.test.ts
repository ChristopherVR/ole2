import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubMergeRecord, type PubPage } from '../src/index.js';

const load = (name: string): PubDocument => parsePub(new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url))));
const reopened = (document: PubDocument): PubDocument => parsePub(document.serialize());
/** The picture Publisher read from the list, taken from its own result. */
const picture = load('mail-merged.pub').pages[0]!.shapes[2]!.picture!.data;
const records: PubMergeRecord[] = [1, 2, 3, 4, 5].map((i) => ({ Item: `Item ${i}`, Price: String(i * 2), Note: i % 2 ? `note ${i}` : null, First: `Name ${i}` }));
const seen = (page: PubPage): unknown[] =>
	page.shapes
		.map((shape) => ({
			type: shape.type,
			frame: Object.values(shape.frame).map((side) => Math.round(side * 10) / 10),
			text: shape.text?.text,
			...(shape.type === 'picture' ? { format: shape.picture?.format, crop: Object.values(shape.crop).map((side) => Math.round(side * 1000)) } : {}),
		}))
		.sort((a, b) => JSON.stringify(a.frame).localeCompare(JSON.stringify(b.frame)));

describe('the merge list of a publication', () => {
	it('is read as Publisher saved it', () => {
		const { mailMerge, pages } = load('mail.pub');
		expect(mailMerge).toMatchObject({
			kind: 'mail',
			table: 'Goods',
			columns: [{ name: 'Item', type: 'text' }, { name: 'Price', type: 'text' }, { name: 'Note', type: 'text' }, { name: 'First', type: 'text' }, { name: 'Photo', type: 'picture' }],
			contactFields: { 'First Name': 'First' },
			filters: [{ column: 'Item', comparison: 'notEqual', conjunction: 'and', value: 'Item 9' }, { column: 'Price', comparison: 'greaterThan', conjunction: 'or', value: '1' }],
			sort: [{ column: 'Price', descending: true }, { column: 'Item', descending: false }],
			suppressBlankLines: true,
		});
		expect(mailMerge!.path).toMatch(/goods\.mdb$/u);
		const [text, , photo] = pages[0]!.shapes;
		expect(text!.text!.fields).toEqual([
			{ kind: 'merge', start: 5, end: 12, name: 'First' },
			{ kind: 'merge', start: 13, end: 19, name: 'Note' },
			{ kind: 'merge', start: 26, end: 33, name: 'Price' },
			{ kind: 'merge', start: 38, end: 44, name: 'Item' },
		]);
		expect(photo!.mergeColumn).toBe('Photo');
		expect(load('publication.pub').mailMerge).toBeUndefined();
	});
	it('is created and changed, and fields follow their columns', () => {
		const document = createPub();
		expect(() => document.pages[0]!.addMergePicture('Photo', { x: 0, y: 0, width: 10, height: 10 })).toThrow(UnsupportedOle2EditError);
		document.setMailMerge({ path: 'C:\\lists\\people.mdb', table: 'People', columns: ['First', 'Last', { name: 'Photo', type: 'picture' }] });
		const text = document.pages[0]!.addTextBox({ x: 40, y: 40, width: 200, height: 40 }, 'Dear ').text!;
		text.insertField(5, { kind: 'merge', name: 'last' });
		text.insertField(5, { kind: 'merge', name: 'First' });
		const photo = document.pages[0]!.addMergePicture('Photo', { x: 40, y: 100, width: 60, height: 60 });
		expect(text.text).toBe('Dear «First»«Last»');
		document.setMailMerge({ columns: ['Photo2', { name: 'Photo', type: 'picture' }, 'Last', 'Title', 'First'], sort: [{ column: 'Title' }], filters: [{ column: 'Last', comparison: 'isNotBlank' }] });
		let next = reopened(document);
		expect(next.shape(photo.id)!.mergeColumn).toBe('Photo');
		expect(next.pages[0]!.shapes[0]!.text!.fields.map((field) => field.name)).toEqual(['First', 'Last']);
		expect(next.mailMerge).toMatchObject({ table: 'People', sort: [{ column: 'Title', descending: false }], filters: [{ column: 'Last', comparison: 'isNotBlank', value: '' }] });
		document.setMailMerge({ columns: ['First', 'Last', { name: 'Photo', type: 'picture' }], sort: [], filters: [], table: null, suppressBlankLines: false });
		next = reopened(document);
		expect(next.mailMerge).toMatchObject({ sort: [], filters: [], suppressBlankLines: false });
		expect(next.mailMerge!.table).toBeUndefined();
		expect(() => document.setMailMerge({ columns: ['First'] })).toThrow(/still shows the merge column/u);
		expect(() => document.setMailMerge(null)).toThrow(UnsupportedOle2EditError);
		text.removeField(text.fields[0]!);
		text.removeField(text.fields[0]!, { keepText: true });
		photo.mergeColumn = undefined;
		expect(text.text).toBe('Dear «Last»');
		expect(text.fields).toEqual([]);
		document.setMailMerge(null);
		expect(reopened(document).mailMerge).toBeUndefined();
	});
	it('replaces a field by another one with the same look', () => {
		const document = load('mail.pub');
		const text = document.pages[0]!.shapes[0]!.text!;
		text.format({ bold: true }, text.fields[0]);
		text.replaceField(text.fields[0]!, { kind: 'merge', name: 'Item' });
		const saved = reopened(document).pages[0]!.shapes[0]!.text!;
		expect(saved.fields[0]).toEqual({ kind: 'merge', start: 5, end: 11, name: 'Item' });
		expect(saved.runs.find((run) => run.direct.bold)).toMatchObject({ start: 5, end: 11, text: '«Item»' });
		text.replaceField(text.fields[1]!, { kind: 'pageNumber' });
		expect(reopened(document).pages[0]!.shapes[0]!.text!.fields[1]).toMatchObject({ kind: 'pageNumber', page: 'current' });
	});
	it('refuses what Publisher could not use', () => {
		const document = createPub();
		for (const change of [
			{ columns: ['A'] },
			{ path: 'x', columns: [] },
			{ path: 'x', columns: ['A', 'a'] },
			{ path: 'x', columns: ['A'], sort: [{ column: 'B' }] },
			{ path: 'x', columns: ['A'], filters: [{ column: 'A', comparison: 'like' as 'equal' }] },
			{ path: 'x', columns: ['A'], kind: 'fax' as 'mail' },
			{ path: 'x'.repeat(2000), columns: ['A'] },
		])
			expect(() => document.setMailMerge(change)).toThrow(UnsupportedOle2EditError);
		expect(document.mailMerge).toBeUndefined();
		expect(() => document.merge(records)).toThrow(UnsupportedOle2EditError);
		document.setMailMerge({ path: 'x', columns: ['A'] });
		const text = document.pages[0]!.addTextBox({ x: 40, y: 40, width: 200, height: 40 }, 'a').text!;
		expect(() => text.insertField(0, { kind: 'merge', name: 'B' })).toThrow(UnsupportedOle2EditError);
		expect(() => document.merge([])).toThrow(UnsupportedOle2EditError);
		expect(() => document.merge([{ A: new Uint8Array(3) }])).toThrow(UnsupportedOle2EditError);
	});
});

describe('merging', () => {
	it('fills in a copy of the pages for each record, as Publisher does', () => {
		const document = load('mail.pub');
		const merged = reopened(document.merge(records.map((record) => ({ ...record, Photo: picture }))));
		const theirs = load('mail-merged.pub');
		expect(merged.pages.map(seen)).toEqual(theirs.pages.map(seen));
		expect(merged.mailMerge).toBeUndefined();
		// The publication itself stays as it was.
		expect(document.pages).toHaveLength(1);
		expect(document.pages[0]!.shapes[0]!.text!.fields).toHaveLength(4);
	});
	it('repeats the area of a catalogue up to the margins, as Publisher does', () => {
		const document = load('catalog.pub');
		const area = document.pages[1]!.shapes[0]!;
		expect(area.type).toBe('mergeArea');
		expect(area.mergeArea).toMatchObject({ columns: 2, rows: 2 });
		expect(area.mergeArea!.items.map((item) => item.type)).toEqual(['textBox', 'shape']);
		expect(reopened(document.merge(records)).pages.map(seen)).toEqual(load('catalog-merged.pub').pages.map(seen));
	});
	it('leaves a plain group for the area on a copied page, as Publisher does', () => {
		const document = load('catalog.pub');
		const copy = document.pages[1]!.duplicate();
		const pages = reopened(document).pages;
		expect(pages.map((page) => page.shapes.map((shape) => shape.type))).toEqual([['textBox'], ['mergeArea', 'textBox'], ['group', 'textBox']]);
		expect(pages[2]!.shapes[0]!.children.map((shape) => shape.text?.fields.length ?? 0)).toEqual([0, 1, 0]);
		expect(copy.shapes[0]!.ungroup()).toHaveLength(3);
		expect(() => copy.addMergeArea({ x: 10, y: 10, width: 50, height: 50 })).toThrow(/already has a merge area/);
	});
	it('keeps blank lines when it is told to, and text that flows over pages', () => {
		const document = createPub();
		document.setMailMerge({ path: 'x', columns: ['A', 'B'], suppressBlankLines: false });
		const next = document.addPage();
		const first = document.pages[0]!.addTextBox({ x: 40, y: 40, width: 100, height: 40 }, 'x\r\ry');
		first.linkTo(next.addTextBox({ x: 40, y: 40, width: 100, height: 400 }));
		first.text!.insertField(2, { kind: 'merge', name: 'A' });
		const merged = (suppress: boolean): PubDocument => {
			document.setMailMerge({ suppressBlankLines: suppress });
			return reopened(document.merge([{ A: '1' }, { B: 'unused' }]));
		};
		expect(merged(false).pages.map((page) => page.shapes[0]!.text!.text)).toEqual(['x\r1\ry', 'x\r1\ry', 'x\r\ry', 'x\r\ry']);
		const last = merged(true).pages.slice(2);
		expect(last.map((page) => page.shapes[0]!.text!.text)).toEqual(['x\ry', 'x\ry']);
		expect(last[0]!.shapes[0]!.linkedShapeIds).toEqual(last.map((page) => page.shapes[0]!.id));
	});
});

describe('merge areas', () => {
	it('are created, filled and removed', () => {
		const document = createPub();
		const page = document.pages[0]!;
		const frame = { x: 80, y: 100, width: 200, height: 150 };
		expect(() => page.addMergeArea(frame)).toThrow(UnsupportedOle2EditError);
		document.setMailMerge({ kind: 'catalog', path: 'x', columns: ['A'] });
		const area = page.addMergeArea(frame);
		expect(() => page.addMergeArea(frame)).toThrow(UnsupportedOle2EditError);
		expect(area).toMatchObject({ type: 'mergeArea', frame });
		const box = page.addTextBox({ x: 90, y: 110, width: 100, height: 40 }, 'in');
		const other = page.addShape('ellipse', { x: 200, y: 200, width: 40, height: 40 });
		const outside = page.addShape('ellipse', { x: 260, y: 200, width: 40, height: 40 });
		area.addToMergeArea(box);
		area.addToMergeArea(other);
		expect(() => area.addToMergeArea(outside)).toThrow(/beyond/u);
		let saved = reopened(document).shape(area.id)!;
		expect(saved.frame).toEqual(frame);
		expect(saved.mergeArea!.items.map((item) => [item.id, item.frame])).toEqual([[box.id, { x: 90, y: 110, width: 100, height: 40 }], [other.id, { x: 200, y: 200, width: 40, height: 40 }]]);
		area.removeFromMergeArea(other);
		other.delete();
		box.delete();
		saved = reopened(document).shape(area.id)!;
		expect([saved.mergeArea!.items, saved.frame]).toEqual([[], frame]);
		area.addToMergeArea(outsideMoved());
		const left = area.removeMergeArea();
		expect(left.map((shape) => [shape.id, shape.pageId])).toEqual([[outside.id, page.id]]);
		expect(reopened(document).pages[0]!.shapes.map((shape) => shape.id)).toEqual([outside.id]);
		function outsideMoved(): typeof outside {
			outside.setFrame({ x: 100 });
			return outside;
		}
	});
});
