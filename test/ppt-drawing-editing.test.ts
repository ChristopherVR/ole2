import { describe, expect, it } from 'vitest';
import { pptPresetShapes, type PptDocument, type PptSlide } from '../src/ppt-document.js';
import { ByteWriter } from '../src/ppt/writer/byte-writer.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf, viewOf } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { getComplexProp, setComplexProp } from '../src/ppt/edit/shape-props.js';
import { findShape } from '../src/ppt/edit/shape-tree.js';
import { connectorRules } from '../src/ppt/edit/shape-structure.js';
import { PptDocument as Deck } from '../src/ppt-document.js';
import samples from './fixtures/pictures/pictures.json' with { type: 'json' };
import { describeSlide, editing, expectRefusal, reopen } from './ppt-editing-helpers.js';

const PNG = Uint8Array.from(
	Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'),
);
const JPEG = Uint8Array.of(0xff, 0xd8, 0xff, 0xe0, 0, 4, 1, 2, 0xff, 0xd9);
const BMP = (() => {
	const w = new ByteWriter();
	w.ansi('BM').u32(58).u32(0).u32(54).u32(40).i32(1).i32(1).u16(1).u16(24).u32(0).u32(4).bytes(new Uint8Array(16)).u32(255);
	return w.toBytes();
})();
const EMF = (() => {
	const w = new ByteWriter();
	w.u32(1).u32(108).bytes(new Uint8Array(16)).i32(0).i32(0).i32(2540).i32(2540).u32(0x464d4520).bytes(new Uint8Array(64));
	return w.u32(14).u32(20).bytes(new Uint8Array(12)).toBytes();
})();
const WMF = new ByteWriter()
	.u32(0x9ac6cdd7).u16(0).i16(0).i16(0).i16(100).i16(100).u16(1440).u32(0).u16(0)
	.u16(1).u16(9).u16(0x300).u32(12).u16(0).u32(3).u16(0).u32(3).u16(0).toBytes();
const RED = { rgb: 'FF0000' } as const;
const BLUE = { rgb: '0000FF' } as const;
const box = (x: number, y: number, width = 400, height = 300) => ({ x, y, width, height });
const rect = (slide: PptSlide, name: string, x: number, y: number) =>
	slide.addShape({ type: 'rectangle', name, bounds: box(x, y) });
const find = (document: PptDocument, name: string) => document.slides.at(-1)!.shapes.find((shape) => shape.name === name)!;
/** A deck with an empty slide to draw on. */
function canvas() {
	const document = editing();
	return { document, slide: document.addSlide() };
}

describe('PPT picture insertion', () => {
	it.each([
		['png', PNG],
		['jpeg', JPEG],
		['bmp', BMP],
		['emf', EMF],
		['wmf', WMF],
	])('inserts a %s with crop, name and description', (format, data) => {
		const { document, slide } = canvas();
		const before = document.slides.slice(0, 4).map(describeSlide);
		const count = document.pictures.length;
		slide.addPicture({ data, bounds: box(100, 200), name: 'New', description: 'What it shows', crop: { left: 0.25, bottom: 0.5 } });
		const saved = reopen(document);
		const picture = find(saved, 'New');
		expect([picture.kind, picture.bounds, picture.description]).toEqual(['picture', box(100, 200), 'What it shows']);
		expect(picture.crop).toEqual({ left: 0.25, top: 0, right: 0, bottom: 0.5 });
		expect(saved.pictures).toHaveLength(count + 1);
		const stored = saved.pictures[picture.pictureIndex! - 1]!;
		expect([stored.image?.format, stored.references]).toEqual([format, 1]);
		if (format !== 'wmf') expect(stored.image!.data).toEqual(data);
		expect(saved.slides.slice(0, 4).map(describeSlide)).toEqual(before);
	});
	it.each([
		['gif', 'png', new Uint8Array(Buffer.from(samples.gif.file, 'base64'))],
		['tiff', 'png', new Uint8Array(Buffer.from(samples['tiff-rgb-lzw'].file, 'base64'))],
		['svg', 'emf', new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48"><circle cx="20" cy="20" r="15"/></svg>')],
	])('stores a %s as %s when it is added and when it replaces another', (_, format, data) => {
		const { document, slide } = canvas(), picture = slide.addPicture({ data: PNG, bounds: box(0, 0), name: 'Old' });
		slide.addPicture({ data, bounds: box(0, 0), name: 'New' });
		picture.replacePicture(data);
		const saved = reopen(document), formatOf = (name: string) => saved.pictures[find(saved, name).pictureIndex! - 1]!.image?.format;
		expect([formatOf('New'), formatOf('Old')]).toEqual([format, format]);
	});
	it('says why an SVG file cannot be stored', () => {
		const { document, slide } = canvas(), data = new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48"><g filter="url(#a)"/></svg>');
		expectRefusal(document, () => slide.addPicture({ data, bounds: box(0, 0) }), /the SVG file has a filter/);
	});
	it('changes and clears one side of a crop', () => {
		const { document, slide } = canvas();
		const picture = slide.addPicture({ data: PNG, bounds: box(0, 0), crop: { left: 0.1, top: 0.2 } });
		picture.setCrop({ left: 0, right: -0.5 });
		expect(reopen(document).slides.at(-1)!.shapes[0]!.crop).toEqual({ left: 0, top: 0.2, right: -0.5, bottom: 0 });
	});
	it('refuses bad images, crops and targets atomically', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'R', 0, 0);
		const picture = slide.addPicture({ data: PNG, bounds: box(0, 0) });
		expectRefusal(document, () => slide.addPicture({ data: Uint8Array.of(1, 2, 3), bounds: box(0, 0) }), /PNG, JPEG/);
		expectRefusal(document, () => slide.addPicture({ data: PNG, bounds: box(0, 0, 0, 5) }), /positive extents/);
		expectRefusal(document, () => slide.addPicture({ data: PNG, bounds: box(0, 0), name: 'a\0b' }), /null/);
		expectRefusal(document, () => picture.setCrop({ left: 0.5, right: 0.5 }), /nothing of the image/);
		expectRefusal(document, () => shape.setCrop({ left: 0.5 }), /not a picture/);
	});
	it('releases the picture when its shape is deleted', () => {
		const { document, slide } = canvas();
		const picture = slide.addPicture({ data: PNG, bounds: box(0, 0) });
		const index = picture.pictureIndex!;
		picture.delete();
		expect(reopen(document).pictures[index - 1]!.references).toBe(0);
	});
});

describe('PPT preset shapes and lines', () => {
	it('adds every preset by name', () => {
		const { document, slide } = canvas();
		const names = pptPresetShapes();
		expect(names.length).toBeGreaterThan(130);
		for (const name of ['roundedRectangle', 'star5', 'rightArrow', 'flowchartDecision', 'cloudCallout'])
			slide.addShape({ type: name, bounds: box(0, 0) });
		expect(reopen(document).slides.at(-1)!.shapes.map((shape) => [shape.presetType, shape.shapeType])).toEqual([
			['roundedRectangle', 2], ['star5', 12], ['rightArrow', 13], ['flowchartDecision', 110], ['cloudCallout', 106],
		]);
	});
	it('starts a shape with centred text, formatting and adjustments', () => {
		const { document, slide } = canvas();
		slide.addShape({
			type: 'rightArrow', name: 'Go', bounds: box(80, 80), text: 'One\rTwo', adjustments: [undefined, 4000],
			fill: { color: RED }, line: { visible: false },
		});
		const shape = find(reopen(document), 'Go');
		expect([shape.text, shape.fill.color, shape.line.visible, shape.adjustments]).toEqual(['One\rTwo', RED, false, [undefined, 4000]]);
		expect(shape.texts[0]!.paragraphs.map((item) => item.effective.alignment)).toEqual(['center', 'center']);
		find(document, 'Go').setAdjustments([15000]);
		expect(find(reopen(document), 'Go').adjustments).toEqual([15000]);
	});
	it('attaches a connector to connection sites, also of turned shapes', () => {
		const { document, slide } = canvas();
		const from = rect(slide, 'From', 0, 0);
		const to = slide.addShape({ type: 'ellipse', name: 'To', bounds: box(1000, 600) });
		from.rotation = 180;
		const line = slide.addConnector({
			kind: 'elbow', name: 'Link', from: { shapeId: from.shapeId, site: 1 }, to: { shapeId: to.shapeId, site: 0 },
			line: { widthPoints: 2, end: { type: 'triangle', length: 'large' }, start: { type: 'oval' } },
		});
		// Site 1 is the left side, which half a turn moves to the right.
		expect(line.bounds).toEqual({ x: 400, y: 150, width: 800, height: 450 });
		const saved = reopen(document);
		expect(find(saved, 'Link').line).toMatchObject({
			widthPoints: 2, start: { type: 'oval', width: 'medium', length: 'medium' }, end: { type: 'triangle', length: 'large' },
		});
		const [rule] = connectorRules(new PptPackage(saved.serialize()).object(slide.persistId));
		const view = viewOf(rule!.data!);
		expect([4, 8, 12, 16, 20].map((at) => view.getUint32(at, true))).toEqual([from.shapeId, to.shapeId, line.shapeId, 1, 0]);
		line.setLine({ start: null });
		expect(find(reopen(document), 'Link').line.start).toBeUndefined();
		to.delete();
		expect(find(reopen(document), 'Link').bounds).toEqual(line.bounds);
	});
	it('stores the direction of a line in its flips', () => {
		const { document, slide } = canvas();
		slide.addConnector({ kind: 'line', name: 'Up', from: { x: 100, y: 500 }, to: { x: 300, y: 200 } });
		const line = find(reopen(document), 'Up');
		expect([line.kind, line.bounds, line.flipHorizontal, line.flipVertical]).toEqual(['line', { x: 100, y: 200, width: 200, height: 300 }, false, true]);
	});
	it('refuses unknown presets, sites and line kinds atomically', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'R', 0, 0);
		const group = slide.group([rect(slide, 'A', 0, 0), rect(slide, 'B', 0, 0)]);
		const at = { x: 0, y: 0 };
		expectRefusal(document, () => slide.addShape({ type: 'toString', bounds: box(0, 0) }), /Unknown preset/);
		expectRefusal(document, () => slide.addShape({ type: 75, bounds: box(0, 0) }), /Unknown preset/);
		expectRefusal(document, () => slide.addShape({ type: 'cube', bounds: box(0, 0), fill: { opacity: 7 } }), /Opacity/);
		expectRefusal(document, () => slide.addConnector({ from: { shapeId: shape.shapeId, site: 4 }, to: at }), /no such connection site/);
		expectRefusal(document, () => slide.addConnector({ from: { shapeId: group.shapeId, site: 0 }, to: at }), /no known connection sites; use a position/);
		expectRefusal(document, () => slide.addConnector({ kind: 'line', from: { shapeId: shape.shapeId, site: 0 }, to: at }), /Only a connector/);
		expectRefusal(document, () => slide.addConnector({ kind: 'zigzag' as never, from: at, to: at }), /Unknown line kind/);
	});
});

describe('PPT gradient, pattern and picture fills', () => {
	it('writes and reads linear and rectangular gradients', () => {
		const { document, slide } = canvas();
		const middle = { rgb: 'FFFFFF' };
		const stops = [{ position: 1, color: BLUE }, { position: 0.25, color: middle }, { position: 0, color: RED }];
		rect(slide, 'Linear', 0, 0).setFill({ gradient: { angle: 30, stops }, opacity: 0.5 });
		rect(slide, 'Path', 500, 0).setFill({ gradient: { shape: 'rectangular', center: { x: 1, y: 0.5 }, stops: [stops[2]!, stops[0]!] } });
		const saved = reopen(document);
		expect(find(saved, 'Linear').fill).toMatchObject({ type: 'gradient', visible: true, opacity: 0.5, gradient: { shape: 'linear', angle: 30, stops: [...stops].reverse() } });
		for (const shape of ['shape', 'title'] as const) {
			const round = rect(slide, shape, 500, 0);
			round.setFill({ gradient: { shape, center: { x: 0.5, y: 0.5 }, stops } });
			expect(round.fill.gradient).toEqual({ shape, center: { x: 0.5, y: 0.5 }, stops: [...stops].reverse() });
		}
		const fixed = rect(slide, 'Fixed', 500, 0);
		fixed.setFill({ gradient: { angle: 30, scaled: false, stops } });
		expect(fixed.fill.gradient).toEqual({ shape: 'linear', angle: 30, scaled: false, stops: [...stops].reverse() });
		expect(find(saved, 'Path').fill.gradient).toEqual({ shape: 'rectangular', center: { x: 1, y: 0.5 }, stops: [stops[2], stops[0]] });
	});
	it('names preset patterns and keeps their colours apart', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'Pattern', 0, 0);
		shape.setFill({ pattern: 'wave', color: RED, backColor: BLUE });
		expect(find(reopen(document), 'Pattern').fill).toMatchObject({ type: 'pattern', pattern: 'wave', color: RED, backColor: BLUE });
		shape.setFill({ pattern: 'percent70' });
		shape.setFill({ backColor: { rgb: 'FFFFFF' } });
		expect(find(reopen(document), 'Pattern').fill).toMatchObject({ pattern: 'percent70', color: RED, backColor: { rgb: 'FFFFFF' } });
	});
	it('counts fill pictures and releases them when the fill changes', () => {
		const { document, slide } = canvas();
		const shape = slide.addShape({ type: 'heart', name: 'Heart', bounds: box(0, 0), fill: { picture: { data: PNG, tile: true } } });
		const index = shape.fill.pictureIndex!;
		expect([shape.fill.type, document.pictures[index - 1]!.references]).toEqual(['texture', 1]);
		shape.setFill({ picture: { data: BMP } });
		const second = shape.fill.pictureIndex!;
		expect([shape.fill.type, document.pictures[index - 1]!.references, document.pictures[second - 1]!.references]).toEqual(['picture', 0, 1]);
		shape.setFill({ color: RED });
		const saved = reopen(document);
		expect(find(saved, 'Heart').fill).toEqual({ visible: true, type: 'solid', color: RED, opacity: 1 });
		expect(saved.pictures[second - 1]!.references).toBe(0);
	});
	it.each([
		[{ gradient: { stops: [{ position: 0, color: RED }] } }, /2 to 100 stops/],
		[{ gradient: { stops: [{ position: 0, color: RED }, { position: 2, color: RED }] } }, /0 to 1/],
		[{ gradient: { shape: 'rectangular', angle: 5, stops: [{ position: 0, color: RED }, { position: 1, color: RED }] } }, /linear gradient has an angle/],
		[{ pattern: 'constructor' }, /Unknown fill pattern/],
		[{ pattern: 'wave', picture: { data: PNG } }, /only one kind/],
		[{ backColor: RED }, /Only a pattern/],
		[{ picture: { data: PNG }, color: RED }, /Colour belongs/],
	])('refuses fill %j atomically', (change, reason) => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'R', 0, 0);
		expectRefusal(document, () => shape.setFill(change as never), reason);
	});
});

describe('PPT grouping and stacking', () => {
	it('groups shapes in place and ungroups a turned, flipped and stretched group', () => {
		const { document, slide } = canvas();
		const a = rect(slide, 'A', 100, 100);
		const b = slide.addShape({ type: 'triangle', name: 'B', bounds: box(700, 200, 300, 300) });
		const top = rect(slide, 'Top', 0, 0);
		b.rotation = 20;
		const frames = [a.absoluteBounds, b.absoluteBounds];
		const group = slide.group([b, a], 'Pair');
		expect([a.absoluteBounds, b.absoluteBounds]).toEqual(frames);
		expect([group.zOrder, a.zOrder, b.zOrder, top.zOrder]).toEqual([0, 0, 1, 1]);
		expect(a.parentGroupId).toBe(group.shapeId);
		group.rotation = 100;
		group.flipVertical = true;
		group.bounds = { ...group.bounds!, x: 900 };
		const placed = [a, b].map((shape) => [shape.absoluteBounds, shape.absoluteRotation]);
		const members = group.ungroup();
		expect(members.map((shape) => shape.name)).toEqual(['A', 'B']);
		const saved = reopen(document);
		expect(find(saved, 'Pair')).toBeUndefined();
		['A', 'B'].forEach((name, i) => {
			const shape = find(saved, name);
			const [frame, rotation] = placed[i]! as [ReturnType<typeof box>, number];
			for (const key of ['x', 'y', 'width', 'height'] as const) expect(Math.abs(shape.absoluteBounds![key] - frame[key])).toBeLessThanOrEqual(1);
			expect(shape.absoluteRotation).toBeCloseTo(rotation, 3);
			expect(shape.parentGroupId).toBeUndefined();
		});
	});
	it('sets slide coordinates inside turned and flipped groups', () => {
		const { document, slide } = canvas();
		const a = rect(slide, 'A', 100, 100);
		const outer = slide.group([slide.group([a, rect(slide, 'B', 800, 400)], 'Inner'), rect(slide, 'C', 1500, 900)], 'Outer');
		const inner = find(document, 'Inner');
		inner.flipHorizontal = true;
		inner.rotation = 90;
		outer.rotation = 30;
		outer.flipVertical = true;
		const sibling = find(document, 'B').absoluteBounds;
		a.absoluteBounds = box(1200, 700, 300, 200);
		const saved = find(reopen(document), 'A').absoluteBounds!;
		for (const [key, value] of Object.entries(box(1200, 700, 300, 200)))
			expect(Math.abs(saved[key as keyof typeof saved] - value)).toBeLessThanOrEqual(1);
		expect(find(document, 'B').absoluteBounds).toEqual(sibling);
	});
	it('shows the angle of a flipped shape as PowerPoint does', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'A', 100, 100);
		shape.rotation = 30;
		const frame = shape.absoluteBounds;
		shape.flipHorizontal = true;
		expect(shape.rotation).toBe(330);
		shape.rotation = 100;
		const saved = find(reopen(document), 'A');
		expect([saved.rotation, saved.absoluteRotation, saved.absoluteBounds]).toEqual([100, 100, frame]);
	});
	it('restacks shapes', () => {
		const { document, slide } = canvas();
		const [a, b, c] = ['A', 'B', 'C'].map((name, i) => rect(slide, name, i * 500, 0));
		a!.bringToFront();
		c!.sendToBack();
		b!.zOrder = 2;
		expect(reopen(document).slides.at(-1)!.shapes.map((shape) => shape.name)).toEqual(['C', 'A', 'B']);
		expectRefusal(document, () => (a!.zOrder = 3), /out of range/);
	});
	it('refuses groups it cannot form atomically', () => {
		const { document, slide } = canvas();
		const a = rect(slide, 'A', 0, 0);
		const b = rect(slide, 'B', 500, 0);
		const first = document.slides[0]!;
		expectRefusal(document, () => slide.group([a]), /two or more/);
		expectRefusal(document, () => slide.group([a, a]), /two or more/);
		expectRefusal(document, () => slide.group([a, first.shapes[0]!]), /same slide/);
		expectRefusal(document, () => first.group([first.shapes[0]!, first.shapes[1]!]), /Placeholders/);
		expectRefusal(document, () => a.ungroup(), /not a group/);
		slide.group([a, b]);
		expectRefusal(document, () => slide.group([a, slide.shapes[0]!]), /same slide or group/);
	});
});

describe('PPT shape properties', () => {
	it('renames and describes a shape', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'A', 0, 0);
		shape.name = 'Renamed Ω';
		shape.description = 'Alt';
		const saved = find(reopen(document), 'Renamed Ω');
		expect(saved.description).toBe('Alt');
		shape.description = undefined;
		expect(shape.description).toBeUndefined();
	});
	it('edits freeforms whose arrays leave their header out of the declared size', () => {
		const { document, slide } = canvas();
		const shape = rect(slide, 'Free', 0, 0);
		const session = new EditSession(new PptPackage(document.serialize()), false);
		const record = findShape(session.edit(slide.persistId), shape.shapeId).shape;
		const vertices = new ByteWriter().u16(2).u16(2).u16(8).i32(0).i32(0).i32(5).i32(6).toBytes();
		setComplexProp(record, 325, vertices);
		const table = childOf(record, 0xf00b)!;
		const view = viewOf(table.data!);
		for (let i = 0; i < table.instance; i++)
			if ((view.getUint16(i * 6, true) & 0x3fff) === 325) view.setUint32(i * 6 + 2, 16, true);
		const input = session.commit(session.pkg.baseline);
		const reread = new Deck(input);
		const free = find(reread, 'Free');
		free.setFill({ color: RED });
		const saved = find(reopen(reread), 'Free');
		expect(saved.fill.color).toEqual(RED);
		const again = findShape(new PptPackage(reread.serialize()).object(slide.persistId), shape.shapeId).shape;
		expect(getComplexProp(again, 325)).toEqual(vertices);
	});
	it('keeps property edits made between drawing edits', () => {
		const { document, slide } = canvas();
		slide.addPicture({ data: PNG, bounds: box(0, 0), name: 'P' });
		document.documentProperties.setBuiltIn('title', 'Changed title');
		rect(slide, 'After', 0, 0);
		const saved = reopen(document);
		expect(saved.documentProperties.builtIn.title).toBe('Changed title');
		expect(saved.slides.at(-1)!.shapes.map((shape) => shape.name)).toEqual(['P', 'After']);
	});
});
