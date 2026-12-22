import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { VsdDocument } from '../src/index.js';

const rich = new Uint8Array(
	readFileSync(new URL('./fixtures/vsd/native-rich.vsd', import.meta.url)),
);
const open = (): VsdDocument => new VsdDocument(new Uint8Array(rich));
const reopen = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.getBytes());

function expectRefusal(doc: VsdDocument, reason: string, edit: () => void): void {
	const before = doc.getBytes();
	const { revision } = doc;
	expect(edit).toThrow(reason);
	expect(Buffer.compare(doc.getBytes(), before)).toBe(0);
	expect(doc.revision).toBe(revision);
}

describe('VSD layers', () => {
	it('adds, renames and deletes layers and keeps the other indexes', () => {
		const doc = open();
		const page = doc.page(0);
		expect(page.layers.map(({ name }) => name)).toEqual(['Layer A', 'Layer B']);
		const index = page.addLayer('Layer C');
		expect(index).toBe(2);
		page.shape(5).setLayerIndexes([2, 0, 2]);
		page.renameLayer(1, 'Second');
		page.deleteLayer(0);
		const saved = reopen(doc).page(0);
		expect(saved.layers).toEqual([
			expect.objectContaining({ index: 1, name: 'Second', visible: false }),
			{ index: 2, name: 'Layer C', visible: true, printable: true, locked: false },
		]);
		expect(saved.shape(2).layerIndexes).toEqual([1]);
		expect(saved.shape(5).layerIndexes).toEqual([2]);
		page.shape(5).setLayerIndexes([]);
		expect(reopen(doc).page(0).shape(5).layerIndexes).toEqual([]);
	});

	it('starts the layers of a page that has none', () => {
		const doc = open();
		const page = doc.addPage({ name: 'Fresh' });
		const shape = page.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1 });
		shape.setLayerIndexes([page.addLayer('Only')]);
		page.setLayer(0, { locked: true });
		const saved = reopen(doc).page(page.id);
		expect(saved.layers).toEqual([expect.objectContaining({ name: 'Only', locked: true })]);
		expect(saved.shape(shape.id).layerIndexes).toEqual([0]);
	});

	it('refuses taken names and missing layers', () => {
		const doc = open();
		const page = doc.page(0);
		expectRefusal(doc, 'duplicate-name', () => page.addLayer('layer a'));
		expectRefusal(doc, 'duplicate-name', () => page.renameLayer(0, 'Layer B'));
		expectRefusal(doc, 'missing-layer', () => page.deleteLayer(9));
		expectRefusal(doc, 'missing-layer', () => page.shape(2).setLayerIndexes([0, 9]));
		page.deleteLayer(0);
		expectRefusal(doc, 'missing-layer', () => page.deleteLayer(0));
		expect(page.addLayer('Layer A')).toBe(2);
	});
});

describe('VSD styles', () => {
	it('lists styles and gives them to shapes', () => {
		const doc = open();
		expect(doc.styles.map(({ id, name }) => [id, name])).toEqual([
			[0, 'No Style'],
			[1, 'Text Only'],
			[2, 'None'],
			[3, 'Normal'],
			[4, 'Guide'],
			[6, 'Theme'],
			[7, 'Owned accent'],
			[8, 'Connector'],
		]);
		const accent = doc.styles.find(({ name }) => name === 'Owned accent')!;
		expect(accent.basedOn).toEqual({ line: 3, fill: 3, text: 3 });
		const page = doc.page(0);
		const reference = page.shape(3);
		expect(reference.styleIds).toEqual({ line: 7, fill: 7, text: 7 });
		const box = page.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1 });
		const plain = box.line;
		box.setStyles({ line: accent.id });
		expect(box.styleIds).toEqual({ line: 7, fill: 3, text: 3 });
		expect(box.line).not.toEqual(plain);
		box.setLine({ pattern: 5 });
		const styled = box.line!;
		box.setStyles({ line: 3 });
		const saved = reopen(doc).page(0).shape(box.id);
		expect(saved.line).toEqual({ ...plain, pattern: 5 });
		expect(styled.pattern).toBe(5);
	});

	it('adds and deletes styles', () => {
		const doc = open();
		const id = doc.addStyle('Fresh', { line: 7, fill: 3, text: 3 });
		const box = doc.page(0).shape(2);
		box.setStyles({ line: id });
		expect(reopen(doc).styles.at(-1)).toEqual({
			id,
			name: 'Fresh',
			basedOn: { line: 7, fill: 3, text: 3 },
		});
		expectRefusal(doc, 'style-in-use', () => doc.deleteStyle(id));
		box.setStyles({ line: 3 });
		doc.deleteStyle(id);
		expect(reopen(doc).styles).toEqual(open().styles);
		expectRefusal(doc, 'style-in-use', () => doc.deleteStyle(3));
		expectRefusal(doc, 'style-in-use', () => doc.deleteStyle(0));
		expectRefusal(doc, 'missing-style', () => doc.deleteStyle(id));
		expectRefusal(doc, 'missing-style', () => box.setStyles({ fill: 99 }));
		expectRefusal(doc, 'missing-style', () => doc.addStyle('Other', { line: 99 }));
		expectRefusal(doc, 'duplicate-name', () => doc.addStyle('normal'));
		expectRefusal(doc, 'duplicate-name', () => doc.addStyle('Owned Accent'));
		expectRefusal(doc, 'master-instance', () => doc.page(4).shape(2).setStyles({ line: 3 }));
	});
});

describe('VSD fonts', () => {
	it('adds, uses and deletes fonts', () => {
		const doc = open();
		const id = doc.addFont('Georgia');
		expect(doc.addFont('georgia')).toBe(id);
		const box = doc.page(0).shape(2);
		const before = box.characterRuns[0]!.fontId;
		box.setCharacterFormat({ fontId: id });
		const saved = reopen(doc);
		expect(saved.fonts.at(-1)).toEqual({ id, name: 'Georgia' });
		expect(saved.page(0).shape(2).characterRuns[0]).toMatchObject({ fontName: 'Georgia' });
		expectRefusal(doc, 'font-in-use', () => doc.deleteFont(id));
		box.setCharacterFormat({ fontId: before });
		doc.deleteFont(id);
		expect(reopen(doc).fonts).toEqual(open().fonts);
		expectRefusal(doc, 'missing-font', () => doc.deleteFont(id));
		expectRefusal(doc, 'unknown-font', () => box.setCharacterFormat({ fontId: id }));
		expectRefusal(doc, 'invalid-name', () => doc.addFont('x'.repeat(32)));
	});
});

describe('VSD pictures', () => {
	const png = Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3);
	const gif = Uint8Array.from('GIF89a--', (c) => c.charCodeAt(0));

	it('inserts, replaces and deletes', () => {
		const doc = open();
		const page = doc.page(0);
		const box = { pinX: 3, pinY: 2, width: 2, height: 1 };
		const picture = page.addShape({ kind: 'picture', data: png, ...box });
		expect(picture.kind).toBe('foreign');
		expect(picture.transform).toMatchObject(box);
		expect(reopen(doc).page(0).shape(picture.id).picture).toEqual({
			kind: 'bitmap',
			contentType: 'image/png',
			data: png,
		});
		picture.setPicture(gif);
		page.shape(10).setPicture(gif);
		const saved = reopen(doc).page(0);
		for (const id of [picture.id, 10]) {
			expect(saved.shape(id).picture).toEqual({
				kind: 'bitmap',
				contentType: 'image/gif',
				data: gif,
			});
		}
		picture.delete();
		expect(page.shapes.some(({ id }) => id === picture.id)).toBe(false);
	});

	it('copies the bytes of the caller', () => {
		const doc = open();
		const input = Buffer.from(png);
		const picture = doc
			.page(0)
			.addShape({ kind: 'picture', data: input, pinX: 1, pinY: 1, width: 1, height: 1 });
		input.fill(0);
		expect(picture.picture!.data).toEqual(png);
	});

	it('refuses other data and other shapes', () => {
		const doc = open();
		const page = doc.page(0);
		const box = { pinX: 1, pinY: 1, width: 1, height: 1 };
		expectRefusal(doc, 'unsupported-picture-format', () =>
			page.addShape({ kind: 'picture', data: Uint8Array.of(1, 2, 3), ...box }),
		);
		expectRefusal(doc, 'invalid-shape', () =>
			page.addShape({ kind: 'picture', data: png, ...box, width: 0 }),
		);
		expectRefusal(doc, 'missing-picture', () => page.shape(2).setPicture(png));
		expectRefusal(doc, 'unsupported-picture-format', () =>
			page.shape(10).setPicture(new Uint8Array(4)),
		);
	});
});
