import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { UnsupportedOle2EditError, VsdDocument } from '../src/index.js';
import { dataView } from '../src/vsd-chunks.js';
import { readVsdDrawing, type VsdBlock } from '../src/vsd-reader.js';
import { rewriteVsdBlocks } from '../src/vsd-rebuild.js';
import { addVsdShape } from '../src/vsd-structure.js';

const read = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(new URL(`./fixtures/vsd/${name}.vsd`, import.meta.url)));
const rich = read('native-rich');
const open = (): VsdDocument => new VsdDocument(new Uint8Array(rich));
const reopen = (doc: VsdDocument): VsdDocument => new VsdDocument(doc.getBytes());

/** Everything a shape reads, to compare shapes across an edit. */
const describeShape = (doc: VsdDocument, pageId: number, id: number) => {
	const { name, kind, text, transform, endpoints, geometrySections, line, fill, characterRuns } = doc
		.page(pageId)
		.shape(id);
	return { name, kind, text, transform, endpoints, geometrySections, line, fill, characterRuns };
};

const expectRefusal = (doc: VsdDocument, edit: () => unknown, reason: string): void => {
	const bytes = doc.getBytes();
	const { revision, dirty } = doc;
	const shapes = doc.pages.map((page) => page.shapes);
	expect(edit).toThrow(reason);
	expect(edit).toThrow(UnsupportedOle2EditError);
	expect(Buffer.compare(doc.getBytes(), bytes)).toBe(0);
	expect(doc.revision).toBe(revision);
	expect(doc.dirty).toBe(dirty);
	doc.pages.forEach((page, i) => expect(page.shapes).toBe(shapes[i]));
};

describe('adding VSD shapes', () => {
	it('adds every kind of shape on top and keeps the others', () => {
		const doc = open();
		const page = doc.page(0);
		const before = page.shapes.map(({ id }) => describeShape(doc, 0, id));
		const old = [...page.shapes];
		const order = [...page.topLevelShapeIds!];
		const box = { pinX: 3, pinY: 4, width: 2, height: 1 };
		const added = [
			page.addShape({ kind: 'rectangle', ...box }),
			page.addShape({ kind: 'ellipse', ...box, text: 'Oval' }),
			page.addShape({ kind: 'line', beginX: 1, beginY: 1, endX: 4, endY: 5 }),
			page.addShape({ kind: 'polyline', points: [{ x: 1, y: 1 }, { x: 2, y: 3 }, { x: 4, y: 1 }] }),
			page.addShape({ kind: 'text', ...box, text: 'Two\nlines' }),
		];
		expect(added.map((shape) => shape.id)).toEqual([16, 17, 18, 19, 20]);
		expect(page.topLevelShapeIds).toEqual([...order, 16, 17, 18, 19, 20]);
		const saved = reopen(doc);
		expect(saved.page(0).topLevelShapeIds).toEqual([...order, 16, 17, 18, 19, 20]);
		const [rectangle, ellipse, line, polyline, text] = [16, 17, 18, 19, 20].map((id) =>
			saved.page(0).shape(id),
		);
		expect(rectangle!.transform).toEqual({
			...box,
			localPinX: 1,
			localPinY: 0.5,
			angle: 0,
			flipX: false,
			flipY: false,
		});
		expect(rectangle!.geometry.map(({ kind, x, y }: any) => [kind, x, y])).toEqual([
			['moveTo', 0, 0],
			['lineTo', 2, 0],
			['lineTo', 2, 1],
			['lineTo', 0, 1],
			['lineTo', 0, 0],
		]);
		expect(ellipse!.text).toBe('Oval\n');
		expect(line!.endpoints).toEqual({ beginX: 1, beginY: 1, endX: 4, endY: 5 });
		expect(line!.transform).toMatchObject({ pinX: 2.5, pinY: 3, width: 5, height: 0 });
		expect(polyline!.transform).toMatchObject({ pinX: 2.5, pinY: 2, width: 3, height: 2 });
		expect(text!.text).toBe('Two\nlines\n');
		expect(text!.line!.pattern).toBe(0);
		expect(text!.fill!.pattern).toBe(0);
		old.forEach((shape, i) => {
			expect(page.shape(shape.id)).toBe(shape);
			expect(describeShape(saved, 0, shape.id)).toEqual(before[i]);
		});
	});

	it('gives new shapes formulas that follow a later resize', () => {
		const doc = open();
		const shape = doc.page(0).addShape({ kind: 'rectangle', pinX: 3, pinY: 4, width: 2, height: 1 });
		shape.transform = { ...shape.transform!, width: 6 };
		expect(shape.transform!.localPinX).toBe(3);
		expect(shape.geometry.map((row: any) => row.x)).toEqual([0, 6, 6, 0, 0]);
		const line = doc.page(0).addShape({ kind: 'line', beginX: 0, beginY: 0, endX: 1, endY: 0 });
		line.endpoints = { beginX: 0, beginY: 0, endX: 3, endY: 4 };
		expect(line.transform).toMatchObject({ pinX: 1.5, pinY: 2, width: 5 });
	});

	it('places instances of masters and names the first one after its master', () => {
		const doc = open();
		const master = doc.masters.find(({ name }) => name === 'Owned master')!;
		const shape = doc.page(0).addMasterInstance(master.id, { x: 3, y: 3 });
		expect(shape).toMatchObject({ masterPageId: master.id, name: 'Owned master' });
		expect(shape.transform).toMatchObject({ pinX: 3, pinY: 3 });
		expect(doc.page(0).addMasterInstance(master.id, { x: 5, y: 3 }).name).toBeUndefined();
		const existing = doc.page(4).shapes.find((item) => item.masterPageId === master.id)!;
		expect(shape.effectiveText).toBe(existing.effectiveText);
		expect(reopen(doc).page(0).shape(shape.id).name).toBe('Owned master');
	});

	it('refuses what it cannot build', () => {
		const doc = open();
		const page = doc.page(0);
		const box = { pinX: 1, pinY: 1, width: 1, height: 1 };
		expectRefusal(doc, () => page.addShape({ kind: 'rectangle', ...box, width: -1 }), 'invalid-shape');
		expectRefusal(doc, () => page.addShape({ kind: 'ellipse', ...box, pinX: NaN }), 'invalid-shape');
		expectRefusal(doc, () => page.addShape({ kind: 'text', ...box }), 'missing-text');
		expectRefusal(doc, () => page.addShape({ kind: 'polyline', points: [{ x: 1, y: 1 }] }), 'invalid-shape');
		expectRefusal(doc, () => page.addShape(null as never), 'invalid-shape');
		expectRefusal(doc, () => page.addShape({ ...box, kind: 'star' as never }), 'invalid-shape');
		expectRefusal(doc, () => page.addMasterInstance(99, { x: 1, y: 1 }), 'missing-master');
		const connector = doc.masters.find(({ name }) => name === 'Dynamic connector')!;
		expectRefusal(
			doc,
			() => page.addMasterInstance(connector.id, { x: 1, y: 1 }),
			'one-dimensional-master',
		);
	});
});

describe('copying and deleting VSD shapes', () => {
	it('copies shapes and groups with their formats', () => {
		const doc = open();
		const page = doc.page(0);
		for (const id of [1, 3, 6, 9, 10, 11]) {
			const source = page.shape(id);
			const copy = source.duplicate({ x: 1, y: 2 });
			const { name, transform, ...rest } = describeShape(doc, 0, copy.id);
			const original = describeShape(doc, 0, id);
			expect(name).toBeUndefined();
			expect(rest).toEqual({ ...original, name: undefined, transform: undefined, ...rest });
			expect(rest.geometrySections).toEqual(original.geometrySections);
			expect(rest.characterRuns).toEqual(original.characterRuns);
			expect(transform!.pinX).toBeCloseTo(original.transform!.pinX + 1);
			expect(transform!.pinY).toBeCloseTo(original.transform!.pinY + 2);
			expect(copy.picture).toEqual(source.picture);
		}
		const group = page.shape(14).duplicate();
		expect(group.childShapeIds).toHaveLength(2);
		for (const id of group.childShapeIds!) expect(page.shape(id).parentId).toBe(group.id);
		// The copy's members follow the copy, not the original.
		const [child] = group.childShapeIds!;
		const before = page.shape(12).transform;
		group.transform = { ...group.transform!, width: group.transform!.width * 2 };
		expect(page.shape(12).transform).toEqual(before);
		expect(reopen(doc).page(0).shape(child!).transform).toEqual(page.shape(child!).transform);
	});

	it('deletes a shape, a group with its members and a member of a group', () => {
		const doc = open();
		const page = doc.page(0);
		const box = page.shape(2);
		const runs = describeShape(doc, 0, 1);
		box.delete();
		expect(page.shapes.map(({ id }) => id)).not.toContain(2);
		expect(() => box.text).toThrow('stale-shape');
		page.shape(12).delete();
		expect(page.shape(14).childShapeIds).toEqual([13]);
		page.shape(14).delete();
		expect(page.shapes.map(({ id }) => id)).not.toContain(13);
		expect(describeShape(reopen(doc), 0, 1)).toEqual(runs);
	});

	it('can empty a page and start over without reusing ids', () => {
		const doc = open();
		const page = doc.page(0);
		for (const id of page.topLevelShapeIds!) page.shape(id).delete();
		expect(page.shapes).toEqual([]);
		expect(page.topLevelShapeIds).toEqual([]);
		const shape = page.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1 });
		expect(shape.id).toBe(16);
	});

	it('leaves a connector in place when a glued shape goes', () => {
		const doc = open();
		const page = doc.page(4);
		const connector = describeShape(doc, 4, 4);
		page.shape(2).delete();
		page.shape(3).delete();
		expect(describeShape(doc, 4, 4)).toEqual(connector);
		// Nothing holds it any longer.
		page.shape(4).endpoints = { ...connector.endpoints!, beginX: 1 };
		expect(page.shape(4).endpoints!.beginX).toBe(1);
	});

	it('copies a glued connector as a loose one and frees shapes when it goes', () => {
		const doc = open();
		const page = doc.page(4);
		page.setFormula('RouteStyle', '6');
		const copy = page.shape(4).duplicate({ x: 1, y: 1 });
		expect(copy.endpoints!.beginX).toBe(page.shape(4).endpoints!.beginX + 1);
		expectRefusal(
			doc,
			() => (page.shape(3).transform = { ...page.shape(3).transform!, pinX: 1 }),
			'glued-connector',
		);
		page.shape(4).delete();
		page.shape(3).transform = { ...page.shape(3).transform!, pinX: 1 };
		expect(page.shape(3).transform!.pinX).toBe(1);
	});

	it('copies guides and refuses an offset that is no number', () => {
		const doc = open();
		expect(doc.page(0).shape(15).duplicate().kind).toBe('guide');
		expectRefusal(doc, () => doc.page(0).shape(1).duplicate({ x: NaN, y: 0 }), 'invalid-shape');
	});
});

describe('naming VSD shapes', () => {
	it('names shapes on the page and in groups', () => {
		const doc = open();
		const page = doc.page(0);
		page.shape(2).name = 'Renamed box';
		page.shape(12).name = 'Member';
		const saved = reopen(doc).page(0);
		expect([1, 2, 3, 12, 13].map((id) => saved.shape(id).name)).toEqual([
			'Runs',
			'Renamed box',
			'Styled',
			'Member',
			undefined,
		]);
		expectRefusal(doc, () => (page.shape(1).name = 'RENAMED BOX'), 'duplicate-name');
		for (const name of ['', 'a\nb', 'x'.repeat(256), 5 as never]) {
			expectRefusal(doc, () => (page.shape(1).name = name), 'invalid-name');
		}
	});
});

describe('VSD pages', () => {
	it('adds pages that take shapes', () => {
		const doc = open();
		const page = doc.addPage({ name: 'Third', width: 20, height: 10 });
		expect(page).toMatchObject({ name: 'Third', width: 20, height: 10, scale: 1, background: false });
		expect(page.shapes).toEqual([]);
		expect(page.shapeOrderIssue).toBeUndefined();
		page.addShape({ kind: 'rectangle', pinX: 1, pinY: 1, width: 1, height: 1, text: 'First' });
		const saved = reopen(doc);
		expect(saved.pageOrder).toEqual([0, 4, page.id]);
		expect(saved.page(page.id).shapes.map(({ text }) => text)).toEqual(['First\n']);
	});

	it('copies, moves, renames and deletes pages', () => {
		const doc = open();
		const first = doc.page(0);
		const shapes = first.shapes.map(({ id }) => describeShape(doc, 0, id));
		const copy = first.duplicate('Copy');
		expect(doc.pageOrder).toEqual([0, copy.id, 4]);
		expect(copy.shapes.map(({ id }) => describeShape(doc, copy.id, id))).toEqual(shapes);
		copy.shape(2).delete();
		expect(first.shape(2).id).toBe(2);
		copy.move(2);
		copy.name = 'Last';
		first.delete();
		expect(() => first.width).toThrow('stale-page');
		const saved = reopen(doc);
		expect(saved.pageOrder).toEqual([4, copy.id]);
		expect(saved.pages.map(({ name }) => name)).toEqual(['Masters', 'Last']);
		// Ids are not given out again.
		expect(doc.addPage({ name: 'New' }).id).toBe(copy.id + 1);
	});

	it('changes size and scale', () => {
		const doc = open();
		const page = doc.page(0);
		page.setSize({ width: 14, height: 7 });
		page.setScale(0.5);
		expect(page).toMatchObject({ width: 14, height: 7, scale: 0.5 });
		page.setScale(2);
		expect(reopen(doc).page(0).scale).toBe(2);
	});

	it('shows background pages behind others', () => {
		const doc = open();
		const back = doc.addPage({ name: 'Back', background: true });
		const page = doc.page(0);
		expect(back.background).toBe(true);
		expect(doc.pageOrder).toEqual([0, 4]);
		page.backgroundPageId = back.id;
		expect(reopen(doc).page(0).backgroundPageId).toBe(back.id);
		expectRefusal(doc, () => (page.backgroundPageId = 4), 'foreground-back-page');
		expectRefusal(doc, () => (back.backgroundPageId = back.id), 'back-page-cycle');
		expectRefusal(doc, () => back.move(0), 'background-page-order');
		back.delete();
		expect(page.backgroundPageId).toBeUndefined();
	});

	it('refuses invalid page edits', () => {
		const doc = open();
		const page = doc.page(0);
		expectRefusal(doc, () => doc.addPage({ name: 'masters' }), 'duplicate-name');
		expectRefusal(doc, () => doc.addPage({ name: 'x', width: 0 }), 'invalid-page-size');
		expectRefusal(doc, () => doc.addPage(undefined as never), 'invalid-page');
		expectRefusal(doc, () => page.setSize({ width: Infinity, height: 1 }), 'invalid-page-size');
		expectRefusal(doc, () => page.setScale(0), 'invalid-page-size');
		expectRefusal(doc, () => page.move(2), 'invalid-page-index');
		expectRefusal(doc, () => page.move(0.5), 'invalid-page-index');
		doc.page(4).delete();
		expectRefusal(doc, () => page.delete(), 'last-page');
	});

	it('works on every native drawing', () => {
		for (const name of ['native-hierarchy', 'native-visio16-v11', 'native-formulas']) {
			const doc = new VsdDocument(read(name));
			const [page] = doc.pages as [(typeof doc.pages)[number]];
			const before = page.shapes.map(({ id }) => describeShape(doc, page.id, id));
			const shape = page.addShape({ kind: 'ellipse', pinX: 1, pinY: 1, width: 1, height: 1 });
			const extra = doc.addPage({ name: 'Extra' });
			shape.delete();
			extra.delete();
			const saved = reopen(doc);
			expect(saved.pages.map(({ id }) => id)).toEqual(doc.pages.map(({ id }) => id));
			expect(page.shapes.map(({ id }) => describeShape(saved, page.id, id))).toEqual(before);
		}
	});
});

describe('default styles of new VSD shapes', () => {
	it('uses the text, line and fill styles that the drawing names', () => {
		const drawing = readVsdDrawing(rich);
		const root = drawing.blocks.find((block) => !block.parent)!;
		// Header of the top table: text, line and fill style ids at 24, 28 and 32.
		const bytes = new Uint8Array(rich);
		const edited = rewriteVsdBlocks(bytes, drawing, new Map(), new Map([[root, withStyles(root)]]));
		const { bytes: added, id } = addVsdShape(edited, 0, {
			kind: 'rectangle',
			pinX: 1,
			pinY: 1,
			width: 1,
			height: 1,
		});
		const { headerRecord } = readVsdDrawing(added)
			.pages.find((page) => page.id === 0)!
			.shapes.find((shape) => shape.id === id)!;
		const view = dataView(headerRecord!.block.bytes);
		const style = (offset: number) => view.getUint32(headerRecord!.offset + offset, true);
		expect([style(34), style(42), style(50)]).toEqual([4, 7, 1]);
	});
});

function withStyles(root: VsdBlock): Uint8Array {
	const bytes = new Uint8Array(root.bytes);
	const start = root.format & 2 ? 4 : 0;
	[1, 7, 4].forEach((id, i) => dataView(bytes).setUint32(start + 24 + i * 4, id, true));
	return bytes;
}
