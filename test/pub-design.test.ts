import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { createPub, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';
import { objectOwner, objectType, PO } from '../src/pub/contents.js';
import { putObjects, setFields } from '../src/pub/edit-shapes.js';
import { viewOf, longField, structField, textField, FT, fieldOf, numberOf, childrenOf } from '../src/pub/fields.js';
import { encodeQuill } from '../src/pub/quill.js';
import { PubSession } from '../src/pub/session.js';
import { BAR_SET, SHAPE } from '../src/pub/shape-fields.js';

const load = (name: string): PubDocument => parsePub(new Uint8Array(readFileSync(new URL(`./fixtures/pub/${name}`, import.meta.url))));
const reopened = (document: PubDocument): PubDocument => parsePub(document.serialize());
const logo = (): { document: PubDocument; group: PubShape } => {
	const document = createPub();
	const [page] = document.pages;
	const parts = [page!.addShape('rectangle', { x: 50, y: 50, width: 120, height: 60 }), page!.addTextBox({ x: 60, y: 60, width: 90, height: 30 }, 'Organization'), page!.addShape('ellipse', { x: 60, y: 90, width: 9, height: 9 })];
	parts[0]!.setDesignPart({ tag: 1 });
	parts[1]!.setDesignPart({ tag: 523, instance: 2 });
	const group = page!.group(parts);
	group.setDesignObject({ wizardId: 4 });
	return { document, group };
};
const wizards = (document: PubDocument): number[] => [...new PubSession(document.serialize()).contents.objects.values()].map((object) => objectType(object)!).filter((type) => [PO.wizard, PO.wizardOptions, PO.wizardMonths].includes(type as never));

describe('groups from the Design Gallery', () => {
	it('are read with their wizard, options and parts', () => {
		const calendar = load('design.pub').pages[0]!.shapes[0]!;
		expect(calendar.designObject).toEqual({ wizardId: 35, options: [{ id: 0, value: 1 }, { id: 22, value: 13 }], months: { first: { year: 2026, month: 12 }, last: { year: 2026, month: 12 } } });
		expect(calendar.children.map((part) => part.designPart)).toEqual([{ tag: 1, instance: 0 }, { tag: 1891, instance: 1650 }, { tag: 1062, instance: 1650 }, { tag: 1063, instance: 1650 }]);
	});
	it('are created, changed and made plain again', () => {
		const { document, group } = logo();
		const [stored] = reopened(document).pages[0]!.shapes;
		expect(stored!.designObject).toEqual({ wizardId: 4, options: [{ id: 0, value: 1 }] });
		expect(stored!.children.map((part) => part.designPart)).toEqual([{ tag: 1, instance: 0 }, { tag: 523, instance: 2 }, undefined]);
		const months = { first: { year: 2026, month: 12 }, last: { year: 2027, month: 1 } };
		group.setDesignObject({ wizardId: 35, options: [{ id: 22, value: 13 }, { id: 0, value: 1 }], months });
		expect(reopened(document).pages[0]!.shapes[0]!.designObject).toEqual({ wizardId: 35, options: [{ id: 0, value: 1 }, { id: 22, value: 13 }], months });
		expect(wizards(document)).toHaveLength(3);
		group.setDesignObject(null);
		expect(wizards(document)).toEqual([]);
		expect(reopened(document).pages[0]!.shapes[0]!.designObject).toBeUndefined();
	});
	it('are ungrouped, and lose parts', () => {
		const document = load('design.pub');
		const [calendar] = document.pages[0]!.shapes;
		const parts = calendar!.children.length;
		calendar!.children[parts - 1]!.delete();
		expect(reopened(document).pages[0]!.shapes[0]!.designObject?.wizardId).toBe(35);
		expect(calendar!.ungroup()).toHaveLength(parts - 1);
		expect(wizards(document)).toEqual([]);
	});
	it('refuse what is no design', () => {
		const { document, group } = logo();
		const [page] = document.pages;
		for (const value of [{ wizardId: 0 }, { wizardId: 35 }, { wizardId: 4, options: [{ id: 1, value: 1 }, { id: 1, value: 2 }] }, { wizardId: 4, options: [{ id: 1024, value: 1 }] }])
			expect(() => group.setDesignObject(value)).toThrow(UnsupportedOle2EditError);
		expect(() => page!.addShape('ellipse', { x: 1, y: 1, width: 9, height: 9 }).setDesignObject({ wizardId: 4 })).toThrow(UnsupportedOle2EditError);
		expect(() => group.setDesignPart({ tag: 0 })).toThrow(UnsupportedOle2EditError);
	});
});

describe('lists that only mention shapes', () => {
	it('let go of a deleted shape that text runs around', () => {
		const { document } = logo();
		const [page] = document.pages;
		const box = page!.addTextBox({ x: 50, y: 200, width: 100, height: 50 }, 'text');
		const inside = page!.addShape('ellipse', { x: 60, y: 210, width: 20, height: 20 });
		const session = new PubSession(document.serialize());
		setFields(session, box.id, (fields) => [...fields.filter((field) => field.id < SHAPE.wrapped), { id: SHAPE.wrapped, type: FT.array, fields: [longField(0, inside.id, FT.link)] }, ...fields.filter((field) => field.id > SHAPE.wrapped)]);
		const next = parsePub(session.encode());
		next.pages[0]!.shapes.find((shape) => shape.id === inside.id)!.delete();
		expect(fieldOf(new PubSession(next.serialize()).fields(box.id), SHAPE.wrapped)).toBeUndefined();
	});
	it('let go of a navigation bar', () => {
		const { document, group } = logo();
		const session = new PubSession(document.serialize());
		const { objects } = session.contents;
		const owner = [...objects.values()].find((object) => objectType(object) === PO.document)!.handle;
		const handle = Math.max(...objects.keys()) + 1;
		const template = objects.get(group.id)!;
		const set = structField(1, [textField(BAR_SET.name, 'Pages\0'), longField(BAR_SET.count, 1), structField(BAR_SET.bars, [longField(0, group.id, FT.link)])]);
		putObjects(session, [{ handle, entry: template.entry.map((field) => (field.id === 2 ? { ...field, data: new Uint8Array([PO.navigationSet, 0]) } : field.id === 5 ? longField(5, owner, FT.link) : field)), fields: [set] }]);
		const next = parsePub(session.encode());
		expect(objectOwner(new PubSession(next.serialize()).object(handle))).toBe(owner);
		const [bar] = next.pages[0]!.shapes;
		expect(bar!.navigationBar).toBe('Pages');
		bar!.delete();
		const [left] = new PubSession(next.serialize()).object(handle).fields!;
		expect([numberOf(left!.fields, BAR_SET.count), childrenOf(left!.fields, BAR_SET.bars)]).toEqual([0, []]);
	});
});

describe('the directory of the text stream', () => {
	// Publisher 16 cannot open a file with 20 entries in the first directory, or without the list behind a field table.
	const chunks = (data: Uint8Array): { counts: number[]; list: { name: string; start: number; end: number }[] } => {
		const view = viewOf(data);
		const counts: number[] = [];
		const list: { name: string; start: number; end: number }[] = [];
		for (let at = 24; at !== 0xffffffff; at = view.getUint32(at + 4, true)) {
			counts.push(view.getUint16(at + 2, true));
			for (let entry = at + 8; entry < at + 8 + counts.at(-1)! * 24; entry += 24) {
				const start = view.getUint32(entry + 16, true);
				list.push({ name: String.fromCharCode(...data.subarray(entry + 2, entry + 6)), start, end: start + view.getUint32(entry + 20, true) });
			}
		}
		return { counts, list };
	};
	it('has 19 entries first and up to 20 in the others', () => {
		const document = createPub();
		for (let i = 0; i < 45; i++) document.pages[0]!.addTextBox({ x: 10, y: 10, width: 50, height: 20 }, 'page').text!.insertField(0, { kind: 'pageNumber' });
		const { counts, list } = chunks(encodeQuill(new PubSession(document.serialize()).quill));
		expect(counts[0]).toBe(19);
		expect(counts.slice(1, -1).every((count) => count === 20)).toBe(true);
		expect(counts.reduce((sum, count) => sum + count, 0)).toBe(list.length);
	});
	it('leaves room for the empty list of a field table, and only for that', () => {
		const document = createPub();
		const page = document.pages[0]!;
		page.addTextBox({ x: 10, y: 10, width: 50, height: 20 }, 'page').text!.insertField(0, { kind: 'pageNumber' });
		page.addTextBox({ x: 10, y: 40, width: 50, height: 20 }, 'link').text!.addLink({ start: 0, end: 3 }, { url: 'http://a.example/' });
		const { list } = chunks(encodeQuill(new PubSession(document.serialize()).quill));
		const gaps = list.flatMap((chunk, i) => (chunk.name === 'TOKN' ? [list[i + 1]!.start - chunk.end] : []));
		expect(gaps).toEqual([20, 0]);
	});
	it('gives a new page nothing of the page it is like', () => {
		const document = load('design.pub');
		const session = new PubSession(document.serialize());
		const [page] = document.pages;
		const wizard = Math.max(...session.contents.objects.keys()) + 1;
		const like = session.object(page!.id);
		const options = { handle: wizard, entry: like.entry.map((field) => (field.id === 2 ? { ...field, data: new Uint8Array([PO.wizardOptions, 0]) } : field.id === 5 ? longField(5, page!.id, FT.link) : field)), fields: [longField(0, 1)] };
		putObjects(session, [options]);
		setFields(session, page!.id, (fields) => [...fields.filter((field) => field.id < 8), longField(8, wizard, FT.own), ...fields.filter((field) => field.id > 8)]);
		const next = parsePub(session.encode());
		const added = next.addPage();
		expect(fieldOf(new PubSession(next.serialize()).fields(added.id), 8)).toBeUndefined();
	});
});
