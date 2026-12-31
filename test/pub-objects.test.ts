import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { readFileSync } from 'node:fs';
import { createPub, listCompoundFile, parsePub, UnsupportedOle2EditError, type PubDocument, type PubShape } from '../src/index.js';
import { pictureEntries } from '../src/ppt/edit/pictures.js';
import { encodeNode } from '../src/ppt/edit/record-node.js';
import { getProp, getTextProp, PROP } from '../src/ppt/edit/shape-props.js';
import { holdsDrawing, storedDrawing } from '../src/pub/publisher98-drawing.js';
import { PubSession } from '../src/pub/session.js';
import { borderPicture } from '../src/pub/border-picture.js';
import { encodePng } from '../src/utils/png-encoder.js';

const png = new Uint8Array(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'));
/** Header, one rectangle and the end record. */
const wmf = Uint8Array.from([1, 0, 9, 0, 0, 3, 0x13, 0, 0, 0, 0, 0, 7, 0, 0, 0, 0, 0, 7, 0, 0, 0, 0x1b, 4, 9, 0, 9, 0, 0, 0, 0, 0, 3, 0, 0, 0, 0, 0]);
const text = (value: string): Uint8Array => new TextEncoder().encode(value);
const at = (x: number, y: number, width = 80, height = 50) => ({ x, y, width, height });
const reopened = (doc: PubDocument): readonly PubShape[] => parsePub(doc.serialize()).pages[0]!.shapes;
const storages = (doc: PubDocument): string[] => listCompoundFile(doc.serialize()).nodes.filter((node) => node.path[0] === 'Objects' && node.path.length === 2).map((node) => node.path[1]!);
function refuses(doc: PubDocument, edit: () => unknown, reason: RegExp): void {
	const before = doc.serialize();
	expect(edit).toThrow(UnsupportedOle2EditError);
	expect(edit).toThrow(reason);
	expect(doc.serialize()).toEqual(before);
}

describe('WordArt in publications', () => {
	it('creates, changes and deletes it', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const art = page.addWordArt({ ...at(20, 20, 160, 40), text: 'Sale', fontName: 'Georgia', bold: true });
		page.addShape('ellipse', at(300, 300));
		art.setWordArt({ text: 'two\nlines', style: 'wave1', alignment: 'right', spacing: 1.5 });
		art.setFill({ color: { rgb: 'FF0000' } });
		art.setLine({ visible: false });
		const [saved, other] = reopened(doc);
		expect(saved!.type).toBe('wordArt');
		expect(saved!.wordArt).toEqual({ text: 'two\rlines', style: 'wave1', fontName: 'Georgia', fontSize: 36, bold: true, italic: false, alignment: 'right', spacing: 1.5 });
		expect(saved!.frame).toEqual(at(20, 20, 160, 40));
		expect(saved!.fill.color).toEqual({ rgb: 'FF0000' });
		expect(saved!.line.visible).toBe(false);
		refuses(doc, () => art.setWordArt({ style: 'nothing' }), /style/);
		refuses(doc, () => page.shapes[1]!.setWordArt({ text: 'x' }), /not WordArt/);
		art.delete();
		expect(reopened(doc).map((shape) => shape.frame)).toEqual([other!.frame]);
	});
});

describe('embedded and linked files in publications', () => {
	it('inserts, extracts, replaces and deletes them', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const embedded = page.addObject({ ...at(20, 20), data: text('hello'), fileName: 'hello.txt', preview: png });
		page.addObject({ ...at(120, 20), path: 'C:\\Files\\list.txt' });
		let [file, link] = reopened(doc);
		expect([file!.type, link!.type]).toEqual(['object', 'object']);
		expect(file!.object).toMatchObject({ kind: 'embedded', progId: 'Package', file: { type: 'file', name: 'hello.txt', data: text('hello') } });
		expect(file!.picture!.data).toEqual(png);
		expect(link!.object).toEqual({ kind: 'linked', path: 'C:\\Files\\list.txt' });
		// Without a preview of its own the link is shown by an icon.
		expect(link!.picture!.format).toBe('emf');

		embedded.replaceObjectFile(text('changed'), { fileName: 'new.txt' });
		page.shapes[1]!.setObjectPath('C:\\Files\\other.txt');
		[file, link] = reopened(doc);
		expect(file!.object!.file).toMatchObject({ name: 'new.txt', data: text('changed') });
		expect(link!.object!.path).toBe('C:\\Files\\other.txt');
		refuses(doc, () => page.shapes[1]!.replaceObjectFile(text('x')), /linked/);
		refuses(doc, () => embedded.setObjectPath('C:\\x'), /linked/);
		refuses(doc, () => page.addObject(at(0, 0)), /either linked/);
		refuses(doc, () => page.addObject({ ...at(0, 0), data: new Uint8Array() }), /nonempty/);

		embedded.delete();
		expect(storages(doc)).toEqual(['Object 1']);
	});
	it('gives copies of a page files of their own', () => {
		const doc = createPub();
		doc.pages[0]!.addObject({ ...at(20, 20), data: text('one'), fileName: 'a.txt', preview: png });
		const copy = doc.pages[0]!.duplicate();
		copy.shapes[0]!.replaceObjectFile(text('two'));
		const files = parsePub(doc.serialize()).pages.map((page) => page.shapes[0]!.object!.file!.data);
		expect(files).toEqual([text('one'), text('two')]);
		copy.delete();
		expect(storages(doc)).toHaveLength(1);
	});
});

describe('form controls in publications', () => {
	it('creates and changes every kind', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const box = page.addFormControl('checkBox', at(20, 20), { name: 'news', selected: true });
		page.addFormControl('listBox', at(20, 80), { items: [{ text: 'One' }, { text: 'Two', value: '2', selected: true }], multiSelect: true });
		page.addFormControl('button', at(20, 140), { caption: 'Clear', action: 'reset' });
		page.addFormControl('textBox', at(20, 200), { text: 'hi', maximumLength: 20, password: true });
		page.addFormControl('textArea', at(20, 260), { required: true });
		page.addFormControl('optionButton', at(20, 320), { name: 'size', value: 'L' });
		box.setFormControl({ selected: false, value: 'yes' });
		expect(reopened(doc).map((shape) => shape.formControl)).toEqual([
			{ type: 'checkBox', name: 'news', value: 'yes', selected: false },
			{ type: 'listBox', name: 'LIST_BOX_1', multiSelect: true, items: [{ text: 'One', value: 'One', selected: false }, { text: 'Two', value: '2', selected: true }] },
			{ type: 'button', caption: 'Clear', action: 'reset' },
			{ type: 'textBox', name: 'TEXT_1', text: 'hi', maximumLength: 20, required: false, password: true },
			{ type: 'textArea', name: 'TEXT_AREA_1', required: true },
			{ type: 'optionButton', name: 'size', value: 'L', selected: false },
		]);
		refuses(doc, () => box.setFormControl({ caption: 'x' }), /has no caption/);
		refuses(doc, () => box.setFill({ color: { rgb: '000000' } }), /no fill/);
		refuses(doc, () => page.addFormControl('textBox', at(0, 0), { maximumLength: 0 }), /maximum length/);
	});
});

describe('shape effects in publications', () => {
	it('sets shadows, adjustments, wrapping and picture looks', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const shape = page.addShape('roundedRectangle', at(20, 20));
		shape.setShadow({ color: { rgb: '008000' }, offsetX: 5, offsetY: 7, opacity: 0.6 });
		shape.setAdjustments([8640]);
		shape.wrap = 'square';
		shape.wrapSide = 'left';
		shape.wrapDistances = { left: 9, top: 10, right: 11, bottom: 12 };
		const picture = page.addPicture(png, at(120, 20));
		picture.setPictureFormat({ brightness: 0.7, contrast: 0.3, colorMode: 'grayscale', transparentColor: { rgb: '0000FF' } });
		const [first, second] = reopened(doc);
		expect(first!.shadow).toEqual({ type: 'offset', color: { rgb: '008000' }, opacity: 0.6, offsetX: 5, offsetY: 7 });
		expect(first!.adjustments).toEqual([8640]);
		expect(first!.wrapSide).toBe('left');
		expect(first!.wrapDistances).toEqual({ left: 9, top: 10, right: 11, bottom: 12 });
		expect(second!.pictureFormat).toEqual({ brightness: 0.7, contrast: 0.3, colorMode: 'grayscale', transparentColor: { rgb: '0000FF' } });
		shape.setShadow(null);
		shape.wrapDistances = 'automatic';
		expect(reopened(doc)[0]).toMatchObject({ shadow: undefined, wrapDistances: 'automatic' });
		refuses(doc, () => shape.setShadow({ opacity: 2 }), /Opacity/);
		refuses(doc, () => shape.setPictureFormat({ brightness: 0.5 }), /picture/);
	});
	it('gives the sides of a box lines of their own', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const box = page.addTextBox(at(20, 20), 'text');
		const ellipse = page.addShape('ellipse', at(20, 200));
		expect(box.sideLines).toBeUndefined();
		const lines = { left: { widthPoints: 2, color: { rgb: 'FF0000' } }, top: null, right: { widthPoints: 0.5, color: { scheme: 2 } }, bottom: { widthPoints: 6, color: { rgb: '0000FF' } } };
		box.setSideLines(lines);
		const [saved] = reopened(doc);
		expect(saved!.sideLines).toMatchObject({ left: lines.left, top: null, right: { widthPoints: 0.5, color: { scheme: 2 } }, bottom: lines.bottom });
		expect(saved!.line.visible).toBe(false);
		refuses(doc, () => ellipse.setSideLines(lines), /Only the sides/);
		refuses(doc, () => box.setSideLines({ ...lines, top: { widthPoints: -1 } }), /width/);
		box.setLine({ visible: true, widthPoints: 3 });
		expect(reopened(doc)[0]!.sideLines).toBeUndefined();
	});
	it('draws border art from a metafile', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const shape = page.addShape('rectangle', at(20, 20, 200, 100));
		const ellipse = page.addShape('ellipse', at(20, 200));
		doc.addBorderArt('Squares', wmf);
		expect(doc.borderArts).toEqual(['Squares']);
		shape.setBorderArt({ name: 'Squares', widthPoints: 20, color: { rgb: '0000FF' } });
		expect(reopened(doc)[0]!.borderArt).toEqual({ name: 'Squares', widthPoints: 20, color: { rgb: '0000FF' } });
		refuses(doc, () => ellipse.setBorderArt({ name: 'Squares' }), /Only rectangles/);
		refuses(doc, () => shape.setBorderArt({ name: 'Apples' }), /add it first/);
		refuses(doc, () => doc.addBorderArt('Other', text('picture')), /WMF/);
		shape.setBorderArt(null);
		expect(reopened(doc)[0]!.borderArt).toBeUndefined();
	});
	it('stores an SVG picture as EMF, and border art from one as WMF', () => {
		const doc = createPub(), svg = text('<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48"><circle cx="20" cy="20" r="15"/></svg>');
		doc.pages[0]!.addPicture(svg, at(20, 20));
		expect(reopened(doc)[0]!.picture?.format).toBe('emf');
		doc.addBorderArt('A', svg);
		expect(doc.borderArts).toEqual(['A']);
		const cut = text('<svg xmlns="http://www.w3.org/2000/svg" width="96" height="48"><clipPath id="c"><circle cx="20" cy="20" r="15"/></clipPath><path d="M0 20 L96 20" stroke="#000" fill="none" clip-path="url(#c)"/></svg>');
		doc.addBorderArt('B', cut);
		expect(doc.borderArts).toEqual(['A', 'B']);
		refuses(doc, () => doc.addBorderArt('C', new Uint8Array(readFileSync(new URL('./fixtures/emf/shapes.emf', import.meta.url))).slice(0, 300)), /EMF|picture/i);
	});
	it('draws border art from bitmaps', () => {
		// Publisher draws nothing for a bitmap file, so the pixels are in a metafile: 24 bits, bottom row first.
		const art = (picture: Uint8Array): Uint8Array => borderPicture(picture);
		const pixels = (picture: Uint8Array, size: number): number[] => [...art(picture).slice(-6 - size, -6)];
		const half = encodePng(2, 1, Uint8Array.of(255, 0, 0, 255, 0, 0, 255, 0));
		expect(pixels(half, 8)).toEqual([0, 0, 255, 255, 255, 255, 0, 0]);
		const bmp = new Uint8Array(58);
		const view = new DataView(bmp.buffer);
		bmp.set([0x42, 0x4d]);
		for (const [offset, value] of [[2, 58], [10, 54], [14, 40], [18, 1], [22, 1]] as const) view.setUint32(offset, value, true);
		view.setUint16(26, 1, true);
		view.setUint16(28, 24, true);
		bmp.set([1, 2, 3], 54);
		expect(pixels(bmp, 4)).toEqual([1, 2, 3, 0]);
		const doc = createPub();
		doc.addBorderArt('Dots', half);
		doc.pages[0]!.addShape('rectangle', at(20, 20)).setBorderArt({ name: 'Dots' });
		expect(reopened(doc)[0]!.borderArt?.name).toBe('Dots');
		const metafile = art(half);
		const words = new DataView(metafile.buffer, metafile.byteOffset);
		expect(words.getUint32(6, true) * 2).toBe(metafile.length);
		refuses(doc, () => doc.addBorderArt('Dots', half), /already/);
		refuses(doc, () => doc.addBorderArt('A', bmp.subarray(0, 55)), /BMP/);
		refuses(doc, () => doc.addBorderArt('A', half.subarray(0, 40)), /damaged/);
		refuses(doc, () => doc.addBorderArt('A', Uint8Array.of(0xff, 0xd8, 0xff, 0xd9)), /JPEG picture is damaged/);
		refuses(doc, () => doc.addBorderArt('A', new Uint8Array(100)), /WMF, EMF, SVG, PNG/);
	});
	it('stores patterns so that Publisher knows them', () => {
		const doc = createPub();
		const shape = doc.pages[0]!.addShape('rectangle', at(20, 20));
		const stored = () => {
			const session = new PubSession(doc.serialize());
			const properties = session.shape(shape.id).shape;
			const entry = pictureEntries(session.store.document)[(getProp(properties, PROP.fillPicture) ?? 0) - 1];
			return { name: getTextProp(properties, 391), tag: entry && session.pictures[new DataView(entry.data!.buffer, entry.data!.byteOffset).getUint32(28, true) + 24] };
		};
		// Numbers and names from a file in which Publisher drew all of its patterns.
		for (const [pattern, name, tag] of [['horizontalBrick', 'Horizontal brick', 225], ['percent50', ' 50%', 197], ['weave', 'Weave', 233]] as const) {
			shape.setFill({ pattern, color: { rgb: '804000' }, backColor: { rgb: 'FFFFFF' } });
			expect(stored()).toEqual({ name, tag });
			expect(reopened(doc)[0]!.fill).toMatchObject({ type: 'pattern', pattern });
		}
		shape.setFill({ color: { rgb: '00FF00' } });
		expect(stored()).toEqual({ name: undefined, tag: undefined });
	});
	it('leaves nothing behind the last picture, which Publisher does not open', () => {
		const doc = createPub();
		const page = doc.pages[0]!;
		const first = page.addPicture(png, at(20, 20));
		page.addPicture(png, at(120, 20));
		page.addShape('ellipse', at(20, 120)).setFill({ pattern: 'weave', color: { rgb: '804000' } });
		const expectPacked = () => {
			const session = new PubSession(doc.serialize());
			const entries = pictureEntries(session.store.document).map((entry) => new DataView(entry.data!.buffer, entry.data!.byteOffset)).filter((view) => view.getUint32(20, true));
			expect(session.pictures.length).toBe(entries.reduce((sum, view) => sum + view.getUint32(20, true), 0));
		};
		expectPacked();
		first.delete();
		expectPacked();
		doc.compact();
		expectPacked();
		expect(reopened(doc)[0]!.picture!.data).toEqual(png);
	});
	it('reads an arc as a drawn shape', () => {
		const doc = createPub();
		doc.pages[0]!.addShape('arc', at(20, 20));
		doc.pages[0]!.addLine({ x: 0, y: 0 }, { x: 50, y: 50 });
		expect(reopened(doc).map((shape) => shape.type)).toEqual(['shape', 'line']);
	});
	it('draws freeforms and changes their outline', () => {
		const doc = createPub();
		const path = [{ type: 'move', x: 100, y: 100 }, { type: 'line', x: 200, y: 100 }, { type: 'line', x: 200, y: 160 }, { type: 'close' }] as const;
		const shape = doc.pages[0]!.addFreeform(path);
		expect(reopened(doc)[0]).toMatchObject({ type: 'shape', presetType: 'freeform', path, frame: at(100, 100, 100, 60) });
		shape.setPath([{ type: 'move', x: 50, y: 50 }, { type: 'line', x: 90, y: 80 }]);
		expect(reopened(doc)[0]!.frame).toEqual(at(50, 50, 40, 30));
		const preset = doc.pages[0]!.addShape('ellipse', at(0, 0));
		refuses(doc, () => preset.setPath(path), /Only a freeform/);
	});
});

describe('drawings inside the pictures of Publisher 98 files', () => {
	/** The drawing of a shape in a metafile comment, as later versions write it for Publisher 98. */
	function comment(doc: PubDocument, handle: number): Uint8Array {
		const { shape } = new PubSession(doc.serialize()).shape(handle);
		const drawing = encodeNode({ version: 15, instance: 0, type: 0xf002, children: [{ version: 15, instance: 0, type: 0xf003, children: [{ version: 15, instance: 0, type: 0xf004, children: [] }, shape] }] });
		const mark = text('msOAMSOFFICE9.0');
		const size = Buffer.alloc(4);
		size.writeUInt32BE(mark.length - 4 + drawing.length);
		return new Uint8Array(Buffer.concat([Buffer.from([1, 0, 9, 0]), size, mark, drawing, Buffer.alloc(4)]));
	}
	it('finds the form and its properties', () => {
		const doc = createPub();
		const art = doc.pages[0]!.addWordArt({ ...at(20, 20), text: 'Sale', style: 'wave1' });
		const data = comment(doc, art.id);
		expect(holdsDrawing(data)).toBe(true);
		expect(storedDrawing(data)).toMatchObject({ type: 156, flips: 0, pictures: [] });
	});
	it('leaves damaged and plain pictures alone', () => {
		const doc = createPub();
		const data = comment(doc, doc.pages[0]!.addShape('ellipse', at(20, 20)).id);
		expect(storedDrawing(data.subarray(0, data.length - 40))).toBeUndefined();
		expect(storedDrawing(wmf)).toBeUndefined();
	});
});
