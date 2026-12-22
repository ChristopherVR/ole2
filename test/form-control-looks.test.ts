import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
	createDoc, createPpt, createXls, listCompoundFile, parseDoc, parsePpt, parseXls, readDocModel,
	type DocDocument, type PptControlChange,
} from '../src/index.js';
import { changeControl, drawControl, newControl, readControl } from '../src/ppt/edit/form-controls.js';
import { decodePng } from '../src/utils/png-decoder.js';
import { encodePng, encodePngParts } from '../src/utils/png-encoder.js';
import { expectRefused } from './doc-edit-assert.js';
import { bmpImage, emfImage, iconImage, wmfImage } from './helpers/images.js';

const fixture = (name: string) => new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));
const plain = { bold: false, italic: false, underline: false, strikethrough: false };
/** Two pixels: red, and blue that is half transparent. */
const png = encodePng(2, 1, Uint8Array.of(255, 0, 0, 255, 0, 0, 255, 128));

describe('fonts and pictures of Microsoft Forms controls', () => {
	const button = (change: PptControlChange) => newControl('commandButton', 800, 400, change);

	it('keeps the bytes of a control nobody changes', () => {
		const controls = [
			['commandButton', button({ caption: 'a', picture: bmpImage(3, 2), mouseIcon: iconImage(), font: { bold: true } })],
			['scrollBar', newControl('scrollBar', 100, 400, { mouseIcon: iconImage() })],
		] as const;
		for (const [type, data] of controls) {
			expect(changeControl(type, data, {})).toEqual(data);
			expect(changeControl(type, data, { fillColor: undefined })).toEqual(data);
		}
	});

	it('sets, changes and removes the font', () => {
		const data = newControl('textBox', 800, 400, { text: 'x', font: { name: 'Ωmega', size: 9.5, bold: true, underline: true }, textAlign: 'right' });
		expect(readControl('textBox', data)).toMatchObject({ font: { name: 'Ωmega', size: 9.5, bold: true, italic: false, underline: true, strikethrough: false }, textAlign: 'right' });
		const next = changeControl('textBox', data, { font: { bold: false, strikethrough: true }, textAlign: 'center' });
		expect(readControl('textBox', next)).toMatchObject({ text: 'x', font: { name: 'Ωmega', size: 9.5, bold: false, underline: true, strikethrough: true }, textAlign: 'center' });
		const usual = readControl('textBox', changeControl('textBox', next, { font: null }));
		expect([usual.font, usual.textAlign]).toEqual([{ size: 8, ...plain }, 'center']);
	});

	it('stores every kind of picture and gives it back', () => {
		for (const picture of [bmpImage(5, 4), emfImage(), wmfImage(), iconImage(), fixture('doc/objects-input-b.jpg')]) {
			const data = button({ caption: 'Go', picture, picturePosition: 'leftCenter' });
			expect(readControl('commandButton', data)).toMatchObject({ caption: 'Go', picture, picturePosition: 'leftCenter' });
		}
		const both = button({ picture: bmpImage(5, 4), mouseIcon: iconImage() });
		const one = readControl('commandButton', changeControl('commandButton', both, { picture: null }));
		expect([one.picture, one.mouseIcon]).toEqual([undefined, iconImage()]);
		expect(changeControl('commandButton', both, { picture: null, mouseIcon: null })).toEqual(button({}));
		// Check boxes store their mouse icon before the picture.
		const check = newControl('checkBox', 800, 400, { mouseIcon: iconImage(), picture: bmpImage(2, 2) });
		expect(readControl('checkBox', check)).toMatchObject({ mouseIcon: iconImage(), picture: bmpImage(2, 2) });
	});

	it('turns a PNG into a bitmap on the colour of the control', () => {
		const { picture } = readControl('commandButton', button({ picture: png, fillColor: '00FF00' }));
		expect(Array.from(picture!.subarray(54, 60))).toEqual([0, 0, 255, 128, 127, 0]);
	});

	it('fits the picture of an image control', () => {
		const data = newControl('image', 800, 400, { picture: bmpImage(9, 9), pictureSizeMode: 'zoom', pictureAlign: 'topLeft', pictureTiling: true });
		const control = readControl('image', data);
		expect(control).toMatchObject({ pictureSizeMode: 'zoom', pictureAlign: 'topLeft', pictureTiling: true });
		expect(readControl('image', changeControl('image', data, { pictureTiling: false })).pictureTiling).toBeUndefined();
		for (const mode of ['clip', 'zoom', 'stretch'] as const) expect(drawControl({ ...control, pictureSizeMode: mode }, 100, 50).length).toBeGreaterThan(300);
	});

	it('refuses what a control cannot show', () => {
		const refused: [PptControlChange, RegExp][] = [
			[{ picture: Uint8Array.of(1, 2, 3) }, /must be PNG/], [{ mouseIcon: bmpImage(2, 2) }, /ICO or CUR/],
			[{ font: { size: 0 } }, /font size/], [{ font: { name: '' } }, /font name/], [{ textAlign: 'middle' as never }, /textAlign/],
			[{ picturePosition: 'top' as never }, /picturePosition/], [{ pictureSizeMode: 'zoom' }, /has no pictureSizeMode/],
			[{ picture: png.subarray(0, 50) }, /damaged/],
		];
		for (const [change, reason] of refused) expect(() => button(change)).toThrow(reason);
		expect(() => newControl('spinButton', 100, 100, { font: { size: 9 } })).toThrow(/has no font/);
	});

	it('works in presentations and workbooks, also protected ones', () => {
		const looks = { caption: 'Go', font: { name: 'Georgia', size: 12, ...plain, italic: true }, textAlign: 'left', picture: bmpImage(6, 6), mouseIcon: iconImage() } as const;
		const deck = createPpt();
		deck.addSlide().addControl({ type: 'commandButton', bounds: { x: 0, y: 0, width: 800, height: 400 }, ...looks });
		const slide = parsePpt(deck.serialize({ password: 'secret' }), { password: 'secret' }).slides[0]!;
		expect(slide.objects[0]!.control).toMatchObject(looks);
		slide.objects[0]!.setControl({ picture: null });
		expect(slide.objects[0]!.control!.picture).toBeUndefined();
		const book = createXls();
		book.sheets[0]!.insertActiveX('commandButton', { row: 1, col: 1, ...looks });
		const [object] = parseXls(book.serialize({ password: 'secret' }), { password: 'secret' }).sheets[0]!.oleObjects;
		expect(object!.control).toMatchObject(looks);
		object!.setControl({ font: { size: 20 }, mouseIcon: null });
		expect(object!.control).toMatchObject({ font: { ...looks.font, size: 20 }, picture: looks.picture });
		expect(object!.control!.mouseIcon).toBeUndefined();
	});
});

describe('decodePng', () => {
	it('reads palettes, low depths, transparent colours and filters', () => {
		const head = (width: number, height: number, depth: number, type: number) => Uint8Array.of(0, 0, 0, width, 0, 0, 0, height, depth, type, 0, 0, 0);
		expect(decodePng(encodePngParts(head(2, 1, 1, 3), Uint8Array.of(1, 2, 3, 4, 5, 6), Uint8Array.of(0, 0x40)))!.rgba).toEqual(Uint8Array.of(1, 2, 3, 255, 4, 5, 6, 255));
		expect(decodePng(encodePngParts(head(2, 1, 4, 0), undefined, Uint8Array.of(0, 0x0f)))!.rgba).toEqual(Uint8Array.of(0, 0, 0, 255, 255, 255, 255, 255));
		// Sub, up, average and Paeth on grey bytes.
		const raw = Uint8Array.of(1, 10, 5, 2, 1, 1, 3, 1, 1, 4, 1, 1);
		const grey = decodePng(encodePngParts(head(2, 4, 8, 0), undefined, raw))!.rgba.filter((_, i) => i % 4 === 0);
		expect(Array.from(grey)).toEqual([10, 15, 11, 16, 6, 12, 7, 13]);
		expect(decodePng(encodePngParts(head(2, 1, 16, 2), undefined, Uint8Array.of(0, 1, 9, 2, 9, 3, 9, 4, 9, 5, 9, 6, 9)))!.rgba).toEqual(Uint8Array.of(1, 2, 3, 255, 4, 5, 6, 255));
	});
	it('gives up on damaged files', () => {
		expect(decodePng(png.subarray(0, 45))).toBeUndefined();
		expect(decodePng(new Uint8Array(60))).toBeUndefined();
	});
});

describe('ActiveX controls in DOC', () => {
	const again = (document: DocDocument) => parseDoc(document.serialize());
	function form() {
		const document = createDoc();
		document.paragraphs[0]!.text = 'One\nTwo\nThree';
		const check = document.addControl(document.paragraphs[0]!.cpEnd - 1, { type: 'checkBox', caption: 'Agree', checked: true });
		const box = document.addControl(document.paragraphs[1]!.cpEnd - 1, { type: 'textBox', text: 'Typed', name: 'Customer', widthTwips: 3000, heightTwips: 400, font: { size: 10 } });
		return { document, check, box };
	}
	const pool = (document: DocDocument) => listCompoundFile(document.serialize()).nodes.filter(({ path }) => path[0] === 'ObjectPool' && path.length === 2).length;

	it('adds, reads, changes and removes them', () => {
		const { document, check, box } = form();
		expect([check.progId, check.controlName, check.file, check.control]).toMatchObject(['Forms.CheckBox.1', 'CheckBox1', undefined, { caption: 'Agree', checked: true }]);
		expect([box.controlName, box.preview!.widthTwips, box.preview!.heightTwips]).toEqual(['Customer', 3000, 400]);
		expect(document.fields.map((field) => field.instruction)).toEqual(['CONTROL Forms.CheckBox.1 \\s', 'CONTROL Forms.TextBox.1 \\s']);
		check.setControl({ caption: 'A longer caption', picture: bmpImage(4, 4), checked: false });
		box.setControl({ text: 'Ω' });
		const saved = again(document);
		expect(readDocModel(document.serialize()).warnings).toEqual([]);
		expect(saved.objects.map((object) => object.control)).toMatchObject([{ caption: 'A longer caption', checked: false, picture: bmpImage(4, 4) }, { text: 'Ω', font: { size: 10 } }]);
		expect(saved.objects.map((object) => object.controlName)).toEqual(['CheckBox1', 'Customer']);
		expect(saved.objects[1]!.preview!.widthTwips).toBe(3000);
		expect(pool(saved)).toBe(2);
		saved.objects[0]!.remove();
		expect([saved.objects.length, pool(saved), saved.paragraphs[0]!.text]).toEqual([1, 1, 'One']);
	});

	it('names new controls apart and survives a protected save', () => {
		const { document } = form();
		expect(document.addControl(0, { type: 'checkBox' }).controlName).toBe('CheckBox2');
		const opened = parseDoc(document.serialize({ password: 'secret' }), { password: 'secret' });
		expect(opened.objects.map((object) => object.control?.type)).toEqual(['checkBox', 'checkBox', 'textBox']);
	});

	it('refuses other objects and wrong settings', () => {
		const { document } = form();
		const object = document.addObject(0, { data: Uint8Array.of(1), fileName: 'a.bin' });
		expect([object.control, object.controlName]).toEqual([undefined, undefined]);
		const bytes = document.serialize();
		expectRefused(bytes, (doc) => doc.objects[0]!.setControl({ caption: 'x' }), 'not-a-forms-control');
		expectRefused(bytes, (doc) => doc.objects[1]!.setControl({ text: 'x' }), 'invalid-control-settings');
		expectRefused(bytes, (doc) => doc.addControl(0, { type: 'calendar' as never }), 'unknown-control-type');
		expectRefused(bytes, (doc) => doc.addControl(0, { type: 'label', name: '1 a' }), 'invalid-control-name');
		expectRefused(bytes, (doc) => doc.objects[1]!.replace({ data: Uint8Array.of(1), fileName: 'a.bin' }), 'unsupported-object');
	});
});
