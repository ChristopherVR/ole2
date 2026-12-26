import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError, VsdDocument, type VsdPage } from '../src/index';
import { vsdChunkData } from '../src/vsd-cells';
import { readVsdNameEntries } from '../src/vsd-edit';
import { readVsdDrawing } from '../src/vsd-reader';
import { VsdFormats } from '../src/vsd-format';
import { VsdPageChunks } from '../src/vsd-structure';

const NAMES = 0xc9;
const read = (name: string): VsdDocument =>
	new VsdDocument(new Uint8Array(readFileSync(new URL(`./fixtures/vsd/native-rows-${name}.vsd`, import.meta.url))));
const page = (doc: VsdDocument, name: string): VsdPage => doc.pages.find((item) => item.name === name)!;
const master = (doc: VsdDocument, name: string): number => doc.masters.find((item) => item.name === name)!.id;

/** Lists of rows with names as they are stored: type of the list, names, and the rows that are the shape's own. */
function lists(doc: VsdDocument, pageId: number, shapeId: number) {
	const drawing = readVsdDrawing(doc.getBytes());
	const formats = new VsdFormats(drawing);
	const chunks = new VsdPageChunks(drawing.pages.find(({ id }) => id === pageId)!);
	const own = chunks.own(chunks.header(chunks.page.shapes.find(({ id }) => id === shapeId)!));
	return own.flatMap((list) => {
		const names = chunks.below(list).find(({ type }) => type === NAMES);
		if (!names) return [];
		const entries = readVsdNameEntries(vsdChunkData(chunks.bytes, names));
		return [
			{
				type: list.type,
				names: entries.map(({ name, owner, flag }) => [formats.string(name), owner, flag]),
				rows: chunks.below(list).flatMap(({ type, id }) => (type === NAMES ? [] : [[type, id]])),
			},
		];
	});
}

describe('rows with names that instances take from their master', () => {
	it('names them in a new instance, without which Visio shows none', () => {
		const doc = read('before');
		const sheet = page(doc, 'Rows');
		const shape = sheet.addMasterInstance(master(doc, 'Rows'), { x: 7, y: 7 });
		const mine = lists(doc, sheet.id, shape.id);
		expect(mine).toEqual(lists(doc, sheet.id, sheet.shapes[0]!.id));
		expect(mine.map(({ type }) => type)).toEqual([0x67, 0x6d, 0x6e, 0x72, 0x70, 0x73]);
		// A row of its own goes into the list.
		shape.setUserRow('More', { value: 2 });
		expect(new VsdDocument(doc.getBytes()).pages[0]!.shape(shape.id).userRows.map(({ name }) => name))
			.toEqual(['Alpha', 'Beta', 'More']);
	});

	it('follows the rows of the master in every instance, as Visio does', () => {
		const doc = read('before');
		const [shape] = doc.master(master(doc, 'Rows')).shapes;
		shape!.setUserRow('Gamma', { value: 5 });
		shape!.deleteUserRow('Beta');
		shape!.setProperty('Extra', { value: 'y' });
		shape!.deleteAction('Act');
		const after = read('after');
		const sheet = page(doc, 'Rows');
		for (const { id } of page(after, 'Rows').shapes) {
			const visio = lists(after, page(after, 'Rows').id, id);
			const mine = lists(doc, sheet.id, id);
			expect(mine.map(({ type, names }) => [type, names.map(([name]) => name)]))
				.toEqual(visio.map(({ type, names }) => [type, names.map(([name]) => name)]));
			const values = (from: VsdDocument) => page(from, 'Rows').shape(id).userRows.map(({ name, value }) => [name, value]);
			expect(values(doc)).toEqual(values(after));
		}
	});
});

describe('containers from a master', () => {
	it.each([1, 0, 2])('puts one with heading style %i around shapes, as Visio does', (style) => {
		const doc = read('before');
		const sheet = page(doc, 'Free');
		const box = sheet.addContainer([1, 2], {
			masterId: master(doc, 'Box'),
			heading: 'Team',
			...(style === 1 ? {} : { headingStyle: style }),
		});
		const visio = page(doc, `Heading ${style}`);
		const places = (from: VsdPage) =>
			from.shapes.map((shape) => [shape.id, shape.parentId, shape.text, shape.masterShapeId, shape.transform]);
		expect(places(sheet)).toEqual(places(visio));
		// Visio puts it behind the shapes only for masters that ask for it; here it is always there.
		expect(sheet.topLevelShapeIds).toEqual([3, 1, 2]);
		expect(box.containerMembers).toEqual(visio.shape(3).containerMembers);
		const [head, native] = [sheet.shapes.at(-1)!, visio.shapes.at(-1)!];
		for (const cell of ['Geometry1.NoShow', 'HideText']) expect(head.cell(cell).value).toEqual(native.cell(cell).value);
		sheet.shape(1).delete();
		expect(box.containerMembers).toEqual([2]);
	});

	it('takes such a master from another drawing', () => {
		const source = read('before');
		const doc = read('before');
		const taken = doc.addMasterFrom(source, master(source, 'Box'), 'Taken');
		const sheet = page(doc, 'Free');
		const box = sheet.addContainer([1, 2], { masterId: taken.id, margin: 0.5, resize: 'fit' });
		expect(box.isContainer).toBe(true);
		expect(box.transform).toMatchObject({ width: 4.5, height: 3.5 });
		expect(box.cell('User.msvSDContainerResize').value).toBe(2);
	});

	it('refuses what is not a container, and options that its master decides', () => {
		const doc = read('before');
		const sheet = page(doc, 'Free');
		const before = doc.getBytes();
		const refuse = (run: () => unknown, reason: string): void => {
			expect(run).toThrow(UnsupportedOle2EditError);
			expect(run).toThrow(reason);
			expect(doc.getBytes()).toEqual(before);
		};
		refuse(() => sheet.addContainer([1], { masterId: master(doc, 'Rows') }), 'not-a-container');
		refuse(() => sheet.addContainer([1], { masterId: master(doc, 'Box'), headingHeight: 1 }), 'invalid-container');
		refuse(() => sheet.addContainer([1], { headingStyle: 2 }), 'invalid-container');
		refuse(() => sheet.addContainer([], { masterId: master(doc, 'Box') }), 'invalid-container');
	});

	it('lets an instance take its connection points along when its size changes', () => {
		const doc = read('before');
		const sheet = page(doc, 'Free');
		const box = sheet.addMasterInstance(master(doc, 'Box'), { x: 6, y: 6 });
		box.transform = { ...box.transform!, width: 5, height: 4 };
		expect(box.connectionPoints.map(({ x, y }) => [x, y])).toEqual([[2.5, 0], [0, 2]]);
	});
});
