import { describe, expect, it } from 'vitest';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { PptDocument } from '../src/ppt-document.js';
import { describeSlide, editing, expectRefusal, fixture, reopen, shapeNamed } from './ppt-editing-helpers.js';

const PNG = Uint8Array.from(
	Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==', 'base64'),
);
const uniqueShapeIds = (document: PptDocument) => {
	const ids = document.slides.flatMap((slide) => [...slide.shapes, ...(slide.notes?.shapes ?? [])]).map((shape) => shape.shapeId);
	return new Set(ids).size === ids.length;
};

describe('PPT shape geometry', () => {
	it('moves a group child through slide coordinates and leaves its group alone', () => {
		const document = editing();
		const child = shapeNamed(document, 2, 'GroupA');
		const pair = shapeNamed(document, 2, 'Pair').bounds;
		const sibling = shapeNamed(document, 2, 'GroupB').absoluteBounds;
		child.absoluteBounds = { x: 640, y: 560, width: 400, height: 240 };
		const saved = reopen(document);
		expect(shapeNamed(saved, 2, 'GroupA').absoluteBounds).toEqual({ x: 640, y: 560, width: 400, height: 240 });
		expect(shapeNamed(saved, 2, 'Pair').bounds).toEqual(pair);
		expect(shapeNamed(saved, 2, 'GroupB').absoluteBounds).toEqual(sibling);
	});
	it('moves children with their group', () => {
		const document = editing();
		const before = shapeNamed(document, 2, 'GroupA').absoluteBounds!;
		shapeNamed(document, 2, 'Pair').x += 160;
		expect(shapeNamed(reopen(document), 2, 'GroupA').absoluteBounds).toEqual({ ...before, x: before.x + 160 });
	});
	it('keeps the frame of a shape when its rotation changes the stored axes', () => {
		const document = editing();
		const shape = shapeNamed(document, 2, 'Rotated30');
		const frame = shape.absoluteBounds;
		shape.rotation = 120;
		const saved = shapeNamed(reopen(document), 2, 'Rotated30');
		expect([saved.rotation, saved.absoluteBounds]).toEqual([120, frame]);
		shapeNamed(document, 2, 'Rotated90').absoluteBounds = { x: 2800, y: 600, width: 1000, height: 240 };
		expect(shapeNamed(reopen(document), 2, 'Rotated90').absoluteBounds).toEqual({ x: 2800, y: 600, width: 1000, height: 240 });
	});
	it('changes flips', () => {
		const document = editing();
		const shape = shapeNamed(document, 2, 'Flipped');
		expect([shape.flipHorizontal, shape.flipVertical]).toEqual([true, false]);
		shape.flipHorizontal = false;
		shape.flipVertical = true;
		const saved = shapeNamed(reopen(document), 2, 'Flipped');
		expect([saved.flipHorizontal, saved.flipVertical]).toEqual([false, true]);
	});
	it('refuses invalid geometry atomically', () => {
		const document = editing();
		const shape = shapeNamed(document, 2, 'From');
		expectRefusal(document, () => (shape.rotation = NaN), /Rotation/);
		expectRefusal(document, () => (shape.bounds = { x: 0, y: 0, width: -1, height: 5 }), /positive extents/);
	});
});

describe('PPT fill and line', () => {
	it('writes and reads solid fills and lines', () => {
		const document = editing();
		const other = JSON.stringify([shapeNamed(document, 2, 'Flipped').fill, shapeNamed(document, 2, 'Flipped').line]);
		shapeNamed(document, 2, 'From').setFill({ color: { rgb: 'FFC000' }, opacity: 0.5 });
		shapeNamed(document, 2, 'From').setLine({ color: { scheme: 5 }, widthPoints: 4, dash: 'dash' });
		shapeNamed(document, 2, 'GroupB').setFill({ visible: false });
		const saved = reopen(document);
		const from = shapeNamed(saved, 2, 'From');
		expect(from.fill).toMatchObject({ visible: true, color: { rgb: 'FFC000' } });
		expect(from.fill.opacity).toBeCloseTo(0.5, 3);
		expect(from.line).toMatchObject({ visible: true, color: { scheme: 5 }, widthPoints: 4, dash: 'dash' });
		expect(shapeNamed(saved, 2, 'GroupB').fill.visible).toBe(false);
		expect(JSON.stringify([shapeNamed(saved, 2, 'Flipped').fill, shapeNamed(saved, 2, 'Flipped').line])).toBe(other);
	});
	it.each([[{ opacity: 2 }], [{ color: { rgb: 'x' } }], [{ pattern: 1 }]])('refuses fill %j atomically', (change) => {
		const document = editing();
		expectRefusal(document, () => shapeNamed(document, 2, 'From').setFill(change as never), /Opacity|Colour|Unknown/);
	});
});

describe('PPT shapes', () => {
	it('deletes a shape and detaches the connector that used it', () => {
		const document = editing();
		const names = document.slides[2]!.shapes.map((shape) => shape.name);
		shapeNamed(document, 2, 'To').delete();
		const saved = reopen(document);
		expect(saved.slides[2]!.shapes.map((shape) => shape.name)).toEqual(names.filter((name) => name !== 'To'));
	});
	it('deletes a group with its children, and never the last child', () => {
		const document = editing();
		shapeNamed(document, 2, 'GroupB').delete();
		expectRefusal(document, () => shapeNamed(document, 2, 'GroupA').delete(), /group/);
		shapeNamed(document, 2, 'Pair').delete();
		const names = reopen(document).slides[2]!.shapes.map((shape) => shape.name);
		expect(names).not.toContain('Pair');
		expect(names).not.toContain('GroupA');
	});
	it('adds a text box that can be formatted', () => {
		const document = editing();
		const count = document.slides[2]!.shapes.length;
		const box = document.slides[2]!.addTextBox({ bounds: { x: 3000, y: 3200, width: 2000, height: 500 }, text: 'Added Ω\rsecond', name: 'Added' });
		box.texts[0]!.formatCharacters(0, 5, { bold: true });
		box.setFill({ color: { rgb: 'FFFF00' } });
		const saved = reopen(document);
		const added = shapeNamed(saved, 2, 'Added');
		expect(saved.slides[2]!.shapes).toHaveLength(count + 1);
		expect([added.text, added.bounds, added.fill.color?.rgb]).toEqual(['Added Ω\rsecond', { x: 3000, y: 3200, width: 2000, height: 500 }, 'FFFF00']);
		expect(added.texts[0]!.characterFormatAt(0).direct.bold).toBe(true);
		expect(uniqueShapeIds(saved)).toBe(true);
	});
});

describe('PPT slides', () => {
	it('reorders slides without changing them', () => {
		const document = editing();
		const slides = document.slides.map(describeSlide);
		document.slides[3]!.moveTo(0);
		expect(reopen(document).slides.map(describeSlide)).toEqual([slides[3], slides[0], slides[1], slides[2]]);
		expectRefusal(document, () => document.slides[0]!.moveTo(4), /range/);
	});
	it('deletes a slide, and compaction drops its content', () => {
		const document = editing();
		const slides = document.slides.map(describeSlide);
		const gone = document.slides[0]!;
		gone.delete();
		expect(document.slides.map(describeSlide)).toEqual(slides.slice(1));
		expect(() => gone.duplicate()).toThrow();
		document.compact();
		const saved = reopen(document);
		expect(saved.slides.map(describeSlide)).toEqual(slides.slice(1));
		const stream = Buffer.from(readCompoundFileStream(document.serialize(), ['PowerPoint Document'])!);
		for (const encoding of ['latin1', 'utf16le'] as const) {
			expect(stream.includes(Buffer.from('Outline title', encoding))).toBe(false);
			expect(stream.includes(Buffer.from('Notes for slide one', encoding))).toBe(false);
		}
	});
	it('duplicates a slide with notes, links and shapes that stay independent', () => {
		const document = editing();
		const original = describeSlide(document.slides[0]!);
		const copy = document.slides[0]!.duplicate();
		expect(copy.index).toBe(1);
		copy.shapes.find((shape) => shape.name === 'Title 1')!.text = 'Copied title';
		copy.notes!.texts.find((text) => text.role === 'body')!.text = 'Copied notes';
		document.slides[2]!.duplicate(5);
		document.slides[3]!.duplicate();
		const saved = reopen(document);
		expect(saved.slides).toHaveLength(7);
		expect(describeSlide(saved.slides[0]!)).toEqual(original);
		expect(shapeNamed(saved, 1, 'Title 1').text).toBe('Copied title');
		expect(new Set(saved.slides.map((slide) => slide.persistId)).size).toBe(7);
		expect(new Set(saved.slides.map((slide) => slide.slideId)).size).toBe(7);
		expect(uniqueShapeIds(saved)).toBe(true);
	});
	it('adds a blank slide and notes, with or without a notes master', () => {
		const document = editing();
		const slide = document.addSlide({ index: 1 });
		slide.addTextBox({ bounds: { x: 400, y: 400, width: 3000, height: 400 }, text: 'New' });
		slide.createNotes('Fresh notes\rtwo');
		const saved = reopen(document);
		expect(saved.slides[1]!.texts.map((text) => text.text)).toEqual(['New']);
		expect(saved.slides[1]!.notes!.texts.find((text) => text.role === 'body')!.text).toBe('Fresh notes\rtwo');
		expectRefusal(saved, () => saved.slides[1]!.createNotes('again'), /already has notes/);

		const bare = new PptDocument(fixture('ppt/classic-rectangle.ppt'));
		bare.slides[0]!.createNotes('First notes');
		const notes = reopen(bare).slides[0]!.notes!;
		expect(notes.texts.find((text) => text.role === 'body')!.text).toBe('First notes');
	});
});

describe('PPT masters and pictures', () => {
	it('reads and edits masters', () => {
		const document = editing();
		const master = document.masters.find((item) => item.kind === 'main' && item.texts.length > 0)!;
		const slides = document.slides.map(describeSlide);
		expect(master.colorScheme).toHaveLength(8);
		master.texts[0]!.text = 'Changed prompt';
		const saved = reopen(document);
		expect(saved.masters.find((item) => item.persistId === master.persistId)!.texts[0]!.text).toBe('Changed prompt');
		expect(saved.slides.map(describeSlide)).toEqual(slides);
	});
	it('replaces a stored picture everywhere or for one shape', () => {
		const all = editing();
		expect(all.pictures.map((picture) => [picture.references, picture.image?.format])).toEqual([[2, 'png']]);
		const original = all.pictures[0]!.image!.data;
		all.pictures[0]!.replace(PNG);
		expect(reopen(all).pictures.map((picture) => [picture.references, picture.image!.data])).toEqual([[2, PNG]]);

		const one = editing();
		shapeNamed(one, 3, 'PictureTwo').replacePicture(PNG);
		const saved = reopen(one);
		expect(saved.pictures.map((picture) => [picture.references, picture.image!.data])).toEqual([[1, original], [1, PNG]]);
		expect(shapeNamed(saved, 3, 'PictureTwo').pictureIndex).toBe(2);
		expect(shapeNamed(saved, 3, 'PictureOne').pictureIndex).toBe(1);
	});
	it('refuses unknown picture data', () => {
		const document = editing();
		expectRefusal(document, () => document.pictures[0]!.replace(Uint8Array.of(1, 2, 3)), /PNG, JPEG/);
	});
});

describe('PPT shapes with an OOXML mirror', () => {
	it('refuses by default and edits after an explicit choice', () => {
		const document = new PptDocument(fixture('ppt/native-text.ppt'));
		const shape = document.slides[0]!.shapes.find((item) => item.mirrored)!;
		const { x } = shape;
		expectRefusal(document, () => (shape.x += 8), /mirror/i);
		const others = document.slides[0]!.shapes.filter((item) => item !== shape).map((item) => item.mirrored);
		shape.discardOoxmlMirror();
		shape.x += 8;
		const saved = reopen(document).slides[0]!.shapes;
		expect(saved.find((item) => item.shapeId === shape.shapeId)).toMatchObject({ x: x + 8, mirrored: false });
		expect(saved.filter((item) => item.shapeId !== shape.shapeId).map((item) => item.mirrored)).toEqual(others);
	});
	it('drops mirrors of edited shapes only under the discard policy', () => {
		const document = new PptDocument(fixture('ppt/native-text.ppt'), { ooxmlMirror: 'discard' });
		const shape = document.slides[0]!.shapes.find((item) => item.mirrored)!;
		const { x } = shape;
		shape.x += 8;
		expect([shape.x, shape.mirrored]).toEqual([x + 8, false]);
		expect(reopen(document).ooxmlMirror).toBe('refuse');
	});
});
