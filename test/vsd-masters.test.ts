import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { VsdDocument, type VsdMaster } from '../src/index.js';
import { vsdBlockData } from '../src/vsd-edit.js';
import { readVsdDrawing } from '../src/vsd-reader.js';

const open = (name: string): VsdDocument =>
	new VsdDocument(new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}`, import.meta.url))));
const again = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.serialize());
const rich = (): VsdDocument => open('native-rich.vsd');

function expectRefusal(doc: VsdDocument, edit: () => unknown, reason: string): void {
	const { revision } = doc;
	const before = doc.serialize();
	expect(edit).toThrow(expect.objectContaining({ reason }));
	expect(doc.revision).toBe(revision);
	expect(doc.serialize()).toEqual(before);
}

describe('VSD masters', () => {
	it('adds a master, draws in it and places it on a page', () => {
		const doc = open('native-visio16-v11.vsd');
		const master = doc.addMaster('Valve');
		expect([master.width, master.height]).toEqual([1, 1]);
		master.prompt = 'A valve';
		master.keywords = 'pipe,flow';
		master.setSize({ width: 3, height: 2 });
		const shape = master.addShape({ kind: 'rectangle', pinX: 1.5, pinY: 1, width: 2, height: 1, text: 'V1' });
		doc.documentProperties.setBuiltIn('title', 'Valves');
		const instance = doc.pages[0]!.addMasterInstance(master.id, { x: 4, y: 4 });
		expect(instance.effectiveText).toBe('V1\n');

		shape.setFormula('Width', '2.5 in');
		shape.setFill({ foreground: { red: 1, green: 2, blue: 3 } });
		const read = again(doc);
		const copy = read.master(master.id);
		expect([copy.name, copy.prompt, copy.keywords, copy.width]).toEqual(['Valve', 'A valve', 'pipe,flow', 3]);
		expect(read.documentProperties.builtIn.title).toBe('Valves');
		const placed = read.pages[0]!.shape(instance.id);
		expect(placed.cell('Width').value).toBe(2.5);
		expect(placed.fill?.foreground).toMatchObject({ red: 1, green: 2, blue: 3 });
	});

	it('changes instances only in what they inherit', () => {
		const doc = rich();
		const page = doc.page(4);
		page.shape(4).delete();
		const [shape] = doc.master(2).shapes;
		shape!.text = 'Changed\n';
		const read = again(doc).page(4);
		expect(read.shape(2).effectiveText).toBe('Changed\n');
		expect(read.shape(3).effectiveText).toBe('Local text\n');
	});

	it('makes a master from a shape, copies and renames it', () => {
		const doc = rich();
		const page = doc.pages[0]!;
		const before = page.shapes.length;
		const master = doc.addMaster('Taken', { pageId: page.id, shapeId: page.shapes[0]!.id });
		expect(page.shapes).toHaveLength(before);
		const copy = master.duplicate('Second');
		copy.name = 'Third';
		expectRefusal(doc, () => (copy.name = 'taken'), 'duplicate-name');
		expectRefusal(doc, () => doc.addMaster(''), 'invalid-name');
		expect(again(doc).masters.map(({ name }) => name)).toEqual([
			'Owned master',
			'Dynamic connector',
			'Taken',
			'Third',
		]);
	});

	it('deletes a master and keeps its instances', () => {
		const doc = rich();
		const shape = doc.page(4).shape(2);
		const before = [shape.effectiveText, shape.cell('Width').value, shape.fill, shape.line];
		const master = doc.master(2);
		master.delete();
		expect([shape.effectiveText, shape.cell('Width').value, shape.fill, shape.line].map((x) => JSON.stringify(x))).toEqual(
			before.map((x) => JSON.stringify(x)),
		);
		expect(doc.masters.map(({ id }) => id)).toEqual([5]);
		expect(() => master.width).toThrow('stale-master');
		shape.text = 'Free\n';
		expect(again(doc).page(4).shape(2).text).toBe('Free\n');
	});

	it('copies masters from another drawing with their styles, fonts and names', () => {
		const source = rich();
		const style = source.addStyle('Mine', { line: 3, fill: 3, text: 3 });
		const shape = source.pages[0]!.addShape({ kind: 'rectangle', pinX: 2, pinY: 2, width: 2, height: 1, text: 'Sent' });
		shape.setStyles({ line: style, fill: style, text: style });
		shape.setFill({ foreground: { red: 11, green: 22, blue: 33 } });
		shape.setCharacterFormat({ fontId: source.addFont('Georgia') });
		shape.setProperty('Cost', { label: 'Cost', formula: 'Width*2' });
		shape.setUserRow('Mine', { formula: 'Prop.Cost+1' });
		const from = source.addMaster('Sent', { pageId: source.pages[0]!.id, shapeId: shape.id });
		const sent = source.serialize();

		const doc = open('native-visio16-v11.vsd');
		const master = doc.addMasterFrom(source, from.id);
		expect(source.serialize()).toEqual(sent);
		const check = (item: VsdMaster, owner: VsdDocument): void => {
			const [copy] = item.shapes;
			expect(copy!.text).toBe('Sent\n');
			expect(copy!.fill?.foreground).toMatchObject({ red: 11, green: 22, blue: 33 });
			expect(copy!.characterRuns[0]!.fontName).toBe('Georgia');
			expect(copy!.properties[0]).toMatchObject({ name: 'Cost' });
			expect(copy!.cell('User.Mine')).toMatchObject({ formula: 'Prop.Cost+1', value: 5 });
			expect(owner.styles.find(({ id }) => id === copy!.styleIds.fill)?.name).toBe('Mine');
		};
		check(master, doc);
		const read = again(doc);
		check(read.master(master.id), read);
		master.shapes[0]!.setProperty('Cost', { formula: 'Width*3' });
		expect(master.shapes[0]!.cell('User.Mine').value).toBe(7);
		expectRefusal(doc, () => doc.addMasterFrom(source, from.id), 'duplicate-name');
		expectRefusal(doc, () => doc.addMasterFrom(source, 999), 'missing-master');
	});

	it('adds the connector master when a drawing has none', () => {
		const doc = open('native-visio16-v11.vsd');
		const page = doc.addPage({ name: 'Flow' });
		const add = (pinX: number, pinY = 9): number =>
			page.addShape({ kind: 'rectangle', pinX, pinY, width: 1, height: 1 }).id;
		const connector = page.addConnector(add(1), add(5));
		page.addConnector(add(1, 6), add(5, 6));
		const read = again(doc);
		expect(read.masters.map(({ name }) => name)).toEqual(['Dynamic connector']);
		expect(read.page(page.id).shape(connector.id).cell('Width')).toMatchObject({ formula: 'GUARD(EndX-BeginX)', value: 3 });
		expect(read.styles.at(-1)?.name).toBe('Connector');
	});

	it('draws the icon of a master', () => {
		const doc = open('native-visio16-v11.vsd');
		const { id } = doc.addMaster('Striped');
		// Visio 16 shows this one with a stripe of each colour in its upper half.
		doc.master(id).setIcon((x, y) => (y < 16 ? x >> 1 : undefined));
		const icon = readVsdDrawing(doc.getBytes()).blocks.find((block) => block.type === 0x23)!;
		const data = vsdBlockData(icon).subarray(14);
		const plain: number[] = [];
		for (let at = 0; at < data.length; ) {
			const count = data[at]! & 0x7f;
			const repeated = data[at]! > 0x7f;
			for (let i = 1; i <= count; i++) plain.push(data[at + (repeated ? 1 : i)]!);
			at += repeated ? 2 : count + 1;
		}
		// Rows from the bottom up: first the mask, which hides the lower half, then the colours.
		const stripes = [0x00, 0x11, 0x22, 0x33, 0x44, 0x55, 0x66, 0x77, 0x88, 0x99, 0xaa, 0xbb, 0xcc, 0xdd, 0xee, 0xff];
		const rows = <T>(row: readonly T[]): T[] => Array.from({ length: 16 }, () => row).flat();
		expect(plain).toEqual([...new Array(64).fill(255), ...new Array(64).fill(0), ...new Array(256).fill(255), ...rows(stripes)]);
		expect(() => doc.master(id).setIcon(() => 16)).toThrow('invalid-master-icon');
		expect(() => doc.master(id).setIcon(undefined as any)).toThrow('invalid-master-icon');
	});

	describe('with instances and layers', () => {
		const open = (): VsdDocument =>
			new VsdDocument(new Uint8Array(readFileSync(new URL('./fixtures/vsd/native-masters.vsd', import.meta.url))));
		const named = (doc: VsdDocument, name: string): number => doc.masters.find((item) => item.name === name)!.id;

		it('deletes a shape of a master in its instances too', () => {
			const doc = open();
			const master = doc.master(named(doc, 'Trio'));
			const [, ...members] = master.shapes;
			expect(members.length).toBeGreaterThan(1);
			const page = doc.pages[0]!;
			const reader = page.shapes.find(({ name }) => name === 'Reader')!;
			expect(reader.cell('Width').formula).toContain('!Width*2');
			const before = page.shapes.length;
			// Visio does this also where an instance has a text and a colour of its own.
			members[1]!.delete();
			expect(master.shapes).toHaveLength(3);
			const saved = new VsdDocument(doc.getBytes()).pages[0]!;
			expect(saved.shapes).toHaveLength(before - 2);
			expect(saved.shapes.some(({ text }) => text === 'Own\n')).toBe(false);
			expect(saved.shape(reader.id).cell('Width')).toMatchObject({ formula: '2 in', value: 2 });
			const roots = saved.shapes.filter(({ parentId, name }) => !parentId && !['Reader', 'Before', 'After'].includes(name ?? ''));
			expect(roots.map((shape) => shape.cell('Width').value)).toEqual([5, 3]);
		});

		it('leaves an empty group where the outer shape of a master goes, as Visio does', () => {
			const read = (name: string): VsdDocument =>
				new VsdDocument(new Uint8Array(readFileSync(new URL(`./fixtures/vsd/native-emptied-${name}.vsd`, import.meta.url))));
			const cells = ['PinX', 'PinY', 'Width', 'Height', 'LocPinX', 'LocPinY', 'Angle', 'FlipX'];
			const show = (doc: VsdDocument) =>
				doc.pages.map((page) => ({
					order: page.topLevelShapeIds,
					shapes: page.shapes.map((shape) => ({
						...{ id: shape.id, parent: shape.parentId, master: shape.masterPageId, source: shape.masterShapeId },
						...{ kind: shape.kind, name: shape.name, text: shape.text, connections: shape.connections },
						paths: shape.geometrySections.length,
						cells: cells.map((name) => shape.cell(name)).map(({ formula, value }) => [formula, Number(value).toFixed(6)]),
					})),
				}));
			const doc = read('before');
			for (const id of ['Single', 'Group', 'Line'].map((name) => named(doc, name))) {
				const { shapes } = doc.master(id);
				const ids = new Set(shapes.map((shape) => shape.id));
				shapes.find(({ parentId }) => !ids.has(parentId ?? 0))!.delete();
				expect(doc.master(id).shapes).toEqual([]);
			}
			const saved = new VsdDocument(doc.getBytes());
			expect(show(saved)).toEqual(show(read('after')));
			// The groups forget a master that goes.
			saved.master(named(saved, 'Group')).delete();
			expect(saved.masters).toHaveLength(3);
			expect(saved.pages[1]!.shapes.filter(({ masterShapeId }) => masterShapeId === 0)).toEqual([]);
			expect(saved.pages[0]!.shapes.filter(({ masterShapeId }) => masterShapeId === 0)).toHaveLength(4);
			saved.pages[1]!.shapes[0]!.setStyles({ fill: 0 });
		});

		it('puts a field into a text with fields that comes from the master, as Visio does', () => {
			const doc = open();
			const page = doc.pages[0]!;
			const [mine, visio] = ['Before', 'After'].map((name) => page.shapes.find((shape) => shape.name === name)!);
			mine!.insertField(0, 'PinY', 2);
			expect(mine!.text).toBe(visio!.text);
			expect(mine!.fields).toEqual(visio!.fields);
			const fresh = doc.addPage({ name: 'Fresh' }).addMasterInstance(named(doc, 'Fielded'), { x: 6, y: 1 });
			fresh.insertField(0, 'PinY', 2);
			expect(fresh.fields.map(({ position, formula, format }) => [position, formula, format]))
				.toEqual(visio!.fields.map(({ position, formula, format }) => [position, formula, format]));
			// The master keeps its own.
			expect(doc.master(named(doc, 'Fielded')).shapes[0]!.fields).toHaveLength(2);
		});

		it('puts instances on the layers of their master, by name', () => {
			const doc = open();
			const page = doc.pages.find(({ name }) => name === 'Layers')!;
			const placed = page.addMasterInstance(named(doc, 'Layered'), { x: 3, y: 3 });
			expect(placed.cell('LayerMember').formula).toBe('"2;1"');
			expect(page.layers.map(({ name }) => name)).toEqual(['Zero', 'BETA', 'Alpha']);
			expect(page.layers[1]!.visible).toBe(true);
			const bare = doc.addPage({ name: 'Bare' });
			const trio = bare.addMasterInstance(named(doc, 'Trio'), { x: 3, y: 3 });
			expect(bare.layers.map(({ name, visible }) => [name, visible])).toEqual([['Alpha', true], ['Beta', false]]);
			expect(bare.shapes.filter(({ parentId }) => parentId === trio.id).map((shape) => shape.layerIndexes))
				.toEqual([[0], [1], [0]]);
			const other = bare.addShape({ kind: 'rectangle', pinX: 8, pinY: 3, width: 1, height: 1 });
			const third = bare.addShape({ kind: 'rectangle', pinX: 8, pinY: 6, width: 1, height: 1 });
			const connector = bare.addConnector(other.id, third.id);
			expect(connector.layerIndexes).toEqual([2]);
			expect(bare.layers[2]!.name).toBe('Connector');
		});
	});
});
