import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { CfbDocument } from '../src/cfb-document.js';
import { createPpt, parsePpt, pptControlTypes, pptSlideLayouts, type PptCommentOptions, type PptControlChange } from '../src/index.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf, patched, viewOf, walk, type PptNode } from '../src/ppt/edit/record-node.js';
import { EditSession } from '../src/ppt/edit/session.js';
import { encodePng } from '../src/utils/png-encoder.js';
import { editing, expectRefusal, reopen } from './ppt-editing-helpers.js';

const bounds = { x: 400, y: 400, width: 800, height: 600 };
const nodesOf = (bytes: Uint8Array, type: number): PptNode[] => [...walk(new PptPackage(bytes).document)].map((item) => item.node).filter((node) => node.type === type);

describe('PPT slide layouts', () => {
	it('adds slides with the placeholders of every layout', () => {
		const document = createPpt();
		for (const layout of pptSlideLayouts()) for (const shape of document.addSlide({ layout }).shapes) shape.text = layout;
		const slides = reopen(document).slides;
		expect(slides.map((slide) => slide.layout)).toEqual(pptSlideLayouts());
		expect(slides.map((slide) => slide.shapes.length)).toEqual([0, 2, 1, 2, 2, 3, 3, 3, 3, 3, 3, 4, 4, 4, 5, 1, 2]);
		expect(slides.every((slide) => slide.shapes.every((shape) => shape.text === slide.layout))).toBe(true);
	});
	it('places and formats them like the master', () => {
		const document = editing();
		const [title, body] = document.masters[0]!.shapes;
		const slide = document.addSlide({ layout: 'twoTexts', index: 1 });
		expect(slide.index).toBe(1);
		const [head, first, second] = slide.shapes;
		expect(head!.bounds).toEqual(title!.bounds);
		expect([first!.x, first!.y, second!.x + second!.width]).toEqual([body!.x, body!.y, body!.x + body!.width]);
		expect(first!.x + first!.width).toBeLessThan(second!.x);
		head!.text = 'Heading';
		const sizeOf = (slides: typeof document.slides, index: number) => slides[index]!.shapes[0]!.texts[0]!.characterFormatAt(0).effective.fontSizePoints;
		expect(sizeOf(document.slides, 0)).toBeGreaterThan(0);
		expect(sizeOf(reopen(document).slides, 1)).toBe(sizeOf(document.slides, 0));
		expectRefusal(document, () => document.addSlide({ layout: 'toString' as never }), /Unknown slide layout/);
	});
});

describe('PPT masters', () => {
	it('copies masters, moves slides between them and deletes unused ones', () => {
		const document = createPpt();
		const slide = document.addSlide({ layout: 'titleAndText' });
		const [title, body] = slide.shapes;
		title!.text = 'Title';
		body!.bounds = { ...body!.bounds!, y: 1700 };
		const master = document.masters[0]!.duplicate();
		expect(master.masterId).toBe(document.masters[0]!.masterId + 1);
		const place = { x: 1200, y: 900, width: 2000, height: 500 };
		master.shapes[0]!.bounds = place;
		master.formatTextStyle('title', 0, { character: { fontSizePoints: 21 } });
		const sizes = () => reopen(document).slides.map((item) => item.shapes[0]!.texts[0]!.characterFormatAt(0).effective.fontSizePoints);
		const before = sizes()[0]!;
		slide.duplicate().masterId = master.masterId;
		expect(before).not.toBe(21);
		expect(sizes()).toEqual([before, 21]);
		// The title was where its master put it; the text had been moved.
		const moved = reopen(document).slides[1]!;
		expect([moved.shapes[0]!.bounds, moved.shapes[1]!.bounds]).toEqual([place, body!.bounds]);
		expectRefusal(document, () => master.delete(), /followed by a slide/);
		document.slides[1]!.delete();
		master.delete();
		expect(reopen(document).masters).toHaveLength(1);
		expectRefusal(document, () => document.masters[0]!.delete(), /followed by|needs a main master/);
		expectRefusal(document, () => (slide.masterId = 5), /not part of the presentation/);
	});
	it('works on masters saved by PowerPoint', () => {
		const document = parsePpt(new Uint8Array(readFileSync(new URL('./fixtures/ppt/controls.ppt', import.meta.url))));
		const count = document.masters.length;
		const copy = document.masters.find((master) => master.masterId === document.slides[0]!.masterId)!.duplicate();
		document.slides[0]!.masterId = copy.masterId;
		expect(reopen(document).masters).toHaveLength(count + 1);
		// The first master goes with the layouts that belong to it.
		document.masters[0]!.delete();
		expect(reopen(document).masters.map((master) => master.masterId)).toEqual([copy.masterId]);
	});
});

describe('PPT custom shows', () => {
	it('creates, replaces and removes them', () => {
		const document = editing();
		const [a, b, c] = document.slides;
		document.setCustomShow('Short', [c!, a!, c!]);
		document.setCustomShow('Other', [b!]);
		const read = () => reopen(document).customShows.map((show) => [show.name, ...show.slides.map((slide) => slide.slideId)]);
		expect(read()).toEqual([['Short', c!.slideId, a!.slideId, c!.slideId], ['Other', b!.slideId]]);
		document.setCustomShow('Short', [b!, a!]);
		const [first, second] = [a!.slideId, b!.slideId];
		a!.delete();
		expect(read()).toEqual([['Short', second], ['Other', second]]);
		expect(first).not.toBe(second);
		document.removeCustomShow('Short');
		document.removeCustomShow('Other');
		expect(nodesOf(document.serialize(), 0x0410)).toEqual([]);
		expectRefusal(document, () => document.removeCustomShow('Short'), /no custom show/);
		expectRefusal(document, () => document.setCustomShow('', [b!]), /names have/);
		expectRefusal(document, () => document.setCustomShow('Empty', []), /needs slides/);
		expectRefusal(document, () => document.setCustomShow('Foreign', [createPpt().addSlide()]), /of this presentation/);
	});
});

describe('PPT comments', () => {
	const date = new Date(2003, 4, 20, 14, 30, 5);
	it('adds, changes and removes them and counts by author', () => {
		const document = createPpt();
		const [one, two] = [document.addSlide(), document.addSlide()];
		one.addComment({ author: 'Ann Example', text: 'First\nnote', date, x: 96, y: 112 });
		one.addComment({ author: 'Zoë', initials: 'zz', text: 'Ω', date });
		two.addComment({ author: 'Ann Example', text: 'Third', date });
		expect(reopen(document).slides.map((slide) => slide.comments)).toEqual([
			[
				{ author: 'Ann Example', initials: 'AE', text: 'First\rnote', number: 1, date: '2003-05-20T14:30:05', x: 96, y: 112 },
				{ author: 'Zoë', initials: 'zz', text: 'Ω', number: 1, date: '2003-05-20T14:30:05', x: 0, y: 0 },
			],
			[{ author: 'Ann Example', initials: 'AE', text: 'Third', number: 2, date: '2003-05-20T14:30:05', x: 0, y: 0 }],
		]);
		one.setComment(1, { text: 'Changed', x: 40 });
		one.removeComment(0);
		expect(reopen(document).slides[0]!.comments).toMatchObject([{ text: 'Changed', x: 40, y: 0, number: 1 }]);
	});
	it('keeps animations next to comments, in copies and in protected files', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addAnimation(slide.addShape({ type: 'rectangle', bounds }), { effect: 'fade' });
		slide.addComment({ author: 'Ann', text: 'Look', date });
		slide.addAnimation(slide.shapes[0]!, { effect: 'spin' });
		slide.duplicate();
		const slides = parsePpt(document.serialize({ password: 'secret' }), { password: 'secret' }).slides;
		expect(slides.map((item) => [item.comments[0]?.text, item.animations.map((effect) => effect.effect)])).toEqual([['Look', ['fade', 'spin']], ['Look', ['fade', 'spin']]]);
	}, 30_000);
	it('refuses invalid comments atomically', () => {
		const document = editing();
		const slide = document.slides[0]!;
		const refuse = (change: Partial<PptCommentOptions>, reason: RegExp) => expectRefusal(document, () => slide.addComment({ author: 'A', text: 'b', ...change }), reason);
		refuse({ author: '' }, /author/);
		refuse({ text: 'a\u0000' }, /Comment text/);
		refuse({ initials: 'x'.repeat(60) }, /initials/);
		refuse({ date: new Date(NaN) }, /date/);
		refuse({ x: 0.5 }, /integer master units/);
		expectRefusal(document, () => slide.setComment(0, { text: 'x' }), /no such comment/);
	});
});

describe('PPT slides with controls and linked objects', () => {
	it('copies ActiveX controls saved by PowerPoint', () => {
		const document = parsePpt(new Uint8Array(readFileSync(new URL('./fixtures/ppt/controls.ppt', import.meta.url))));
		const source = document.slides[0]!;
		const copy = source.duplicate();
		const saved = reopen(document).slides;
		expect(saved[copy.index]!.objects.map((object) => [object.kind, object.progId])).toEqual([['control', 'Forms.CommandButton.1'], ['control', 'Forms.TextBox.1']]);
		const controls = nodesOf(document.serialize(), 0x0fee);
		// Every control names its slide and keeps its state in a storage of its own.
		expect(controls.map((node) => viewOf(childOf(node, 0x0ffb)!.data!).getUint32(0, true))).toEqual([source.slideId, source.slideId, copy.slideId, copy.slideId]);
		expect(new Set(controls.map((node) => viewOf(childOf(node, 0x0fc3)!.data!).getUint32(16, true))).size).toBe(4);
		copy.delete();
		expect(nodesOf(document.serialize(), 0x0fee)).toHaveLength(2);
	});
	const preview = encodePng(2, 2, new Uint8Array(16).fill(200));
	it('links to files, moves the links and copies them', () => {
		const document = createPpt();
		const slide = document.addSlide();
		slide.addObject({ path: 'C:\\data\\Zoë.xlsx', preview, bounds });
		slide.addObject({ path: 'notes.txt', preview, bounds, autoUpdate: true });
		slide.objects[0]!.path = '\\\\server\\share\\new.xlsx';
		const copy = slide.duplicate();
		copy.objects[1]!.path = 'copy.txt';
		const saved = reopen(document).slides.map((item) => item.objects.map((object) => [object.kind, object.progId, object.path, object.file]));
		expect(saved).toEqual([
			[['linked', 'Excel.Sheet.12', '\\\\server\\share\\new.xlsx', undefined], ['linked', 'Package', 'notes.txt', undefined]],
			[['linked', 'Excel.Sheet.12', '\\\\server\\share\\new.xlsx', undefined], ['linked', 'Package', 'copy.txt', undefined]],
		]);
		expectRefusal(document, () => slide.addObject({ path: 'a.txt', data: new Uint8Array(4), preview, bounds }), /either linked/);
		expectRefusal(document, () => (slide.objects[0]!.path = ''), /path/);
	});
	it('names the new slide in a copied link that names its slide', () => {
		const made = createPpt();
		made.addSlide().addObject({ path: 'a.docx', preview, bounds });
		const pkg = new PptPackage(made.serialize());
		const session = new EditSession(pkg, false);
		patched([...walk(session.editDocument())].find(({ node }) => node.type === 0x0fd1)!.node, (view) => view.setUint32(0, 256, true));
		const document = parsePpt(session.commit(pkg.baseline));
		const copy = document.slides[0]!.duplicate();
		expect(nodesOf(document.serialize(), 0x0fd1).map((node) => viewOf(node.data!).getUint32(0, true))).toEqual([256, copy.slideId]);
	});
});

describe('PPT form controls', () => {
	const native = () => parsePpt(new Uint8Array(readFileSync(new URL('./fixtures/ppt/controls.ppt', import.meta.url))));
	const font = { name: 'Arial', size: 14, bold: false, italic: false, underline: false, strikethrough: false };
	it('reads and changes controls saved by PowerPoint', () => {
		const document = native();
		const [button, box] = document.slides[0]!.objects;
		expect([button!.control, box!.control]).toEqual([
			{ type: 'commandButton', caption: 'CommandButton1', enabled: true, locked: false, font, textAlign: 'center' },
			{ type: 'textBox', text: '', enabled: true, locked: false, multiLine: false, font, textAlign: 'left' },
		]);
		const before = button!.shape.pictureIndex;
		button!.setControl({ caption: 'Ωk', textColor: '102030', enabled: false });
		box!.setControl({ text: 'one\r\ntwo', multiLine: true, maxLength: 20 });
		const reopened = parsePpt(document.serialize({ password: 'secret' }), { password: 'secret' });
		const saved = reopened.slides[0]!.objects;
		expect(saved.map((object) => object.control)).toEqual([
			{ type: 'commandButton', caption: 'Ωk', textColor: '102030', enabled: false, locked: false, font, textAlign: 'center' },
			{ type: 'textBox', text: 'one\r\ntwo', enabled: true, locked: false, multiLine: true, maxLength: 20, font, textAlign: 'left' },
		]);
		const index = saved[0]!.shape.pictureIndex!;
		expect(index).not.toBe(before);
		expect(reopened.pictures[index - 1]!.image?.format).toBe('emf');
	}, 30_000);
	it('adds every type with every property it has', () => {
		const all: PptControlChange = { caption: 'Zoë & Ω', text: 'Hello', checked: true, min: -2, max: 50, value: 7, enabled: false, locked: true, multiLine: true, maxLength: 12, groupName: 'grp', textColor: 'FF0000', fillColor: 'DDFFDD', font: { ...font, italic: true }, textAlign: 'right' };
		const own: Record<string, string> = {
			commandButton: 'caption enabled locked textColor fillColor',
			label: 'caption enabled textColor fillColor font textAlign',
			textBox: 'text enabled locked multiLine maxLength textColor fillColor',
			checkBox: 'caption checked enabled locked groupName textColor fillColor',
			optionButton: 'caption checked enabled locked groupName textColor fillColor',
			toggleButton: 'caption checked enabled locked textColor fillColor',
			comboBox: 'text enabled locked maxLength textColor fillColor',
			listBox: 'enabled locked textColor fillColor',
			spinButton: 'min max value enabled textColor fillColor',
			scrollBar: 'min max value enabled textColor fillColor',
			image: 'enabled fillColor',
		};
		expect(pptControlTypes()).toEqual(Object.keys(own));
		const document = createPpt();
		const slide = document.addSlide();
		const expected = pptControlTypes().map((type) => {
			const change = Object.fromEntries(own[type]!.split(' ').map((name) => [name, all[name as keyof PptControlChange]]));
			slide.addControl({ type, name: type, bounds, ...change });
			const text = !['spinButton', 'scrollBar', 'image'].includes(type);
			return { type, ...(text ? { font, textAlign: type === 'commandButton' || type === 'toggleButton' ? 'center' : 'left' } : {}), ...change };
		});
		const saved = reopen(document).slides[0]!;
		expect(saved.objects.map((object) => object.control)).toEqual(expected);
		expect(saved.shapes.map((shape) => shape.name)).toEqual(pptControlTypes());
		// PowerPoint rejects a disabled spin button or scroll bar whose arrows are still on.
		const spin = saved.objects[8]!;
		const contents = () => Buffer.from(new CfbDocument(spin.file!.data).stream(['contents']).bytes).toString('hex');
		const disabled = contents();
		spin.setControl({ enabled: true });
		spin.setControl({ enabled: false });
		expect(contents()).toBe(disabled);
		expect(disabled).toContain('0000000000000000ffffffff');
	});
	it('adds, reads and changes controls of other libraries from their state', () => {
		const document = createPpt();
		const slide = document.addSlide();
		const preview = encodePng(2, 2, new Uint8Array(16));
		const player = { classId: '{6BF52A52-394A-11D3-B153-00C04F79FAA6}', progId: 'WMPlayer.OCX.7', preview, bounds };
		slide.addControl({ ...player, name: 'Player', typeName: 'Windows Media Player', state: Uint8Array.of(1, 2, 3) });
		slide.addControl({ ...player, state: { f: Uint8Array.of(1), o: new Uint8Array() } });
		const saved = reopen(document);
		const [first, second] = saved.slides[0]!.objects;
		expect(first).toMatchObject({ kind: 'control', progId: 'WMPlayer.OCX.7', typeName: 'Windows Media Player', control: undefined });
		expect(first!.shape.name).toBe('Player');
		expect(first!.controlState).toEqual({ classId: player.classId, streams: { Contents: Uint8Array.of(1, 2, 3) } });
		expect(second!.typeName).toBe('WMPlayer.OCX.7');
		first!.setControlState(Uint8Array.of(9));
		second!.setControlState({ F: Uint8Array.of(7), extra: Uint8Array.of(8) }, { preview });
		const again = reopen(saved).slides[0]!.objects;
		expect(again.map((object) => object.controlState!.streams)).toEqual([{ Contents: Uint8Array.of(9) }, { f: Uint8Array.of(7), o: new Uint8Array(), extra: Uint8Array.of(8) }]);
		const state = Uint8Array.of(1);
		for (const [change, reason] of [
			[{ classId: 'x' }, /Class identifier/],
			[{ progId: '1 bad' }, /Program identifier/],
			[{ progId: 'Forms.TextBox.1' }, /Use a control type/],
			[{ classId: '{8BD21D10-EC42-11CE-9E0D-00AA006002F3}' }, /Use a control type/],
			[{ typeName: '' }, /Type name/],
			[{ preview: undefined as never }, /preview/],
			[{ state: {} }, /1 to 64 streams/],
			[{ state: { 'a/b': state } }, /Stream name/],
			[{ state: { '\u0001CompObj': state } }, /written by the library/],
			[{ state: { a: state, A: state } }, /given twice/],
			[{ state: { a: 'x' as never } }, /must be bytes/],
		] as const)
			expectRefusal(document, () => slide.addControl({ ...player, state, ...change }), reason);
		slide.addControl({ type: 'textBox', bounds });
		expect(slide.objects[2]!.controlState!.classId).toBe('{8BD21D10-EC42-11CE-9E0D-00AA006002F3}');
		expectRefusal(document, () => slide.objects[2]!.setControlState(state), /Use setControl/);
	});
	it('refuses what a control cannot hold', () => {
		const document = native();
		const slide = document.slides[0]!;
		const [button, box] = slide.objects;
		expectRefusal(document, () => button!.setControl({ text: 'x' }), /has no text/);
		expectRefusal(document, () => box!.setControl({ text: 'long', maxLength: 2 }), /longer than maxLength/);
		expectRefusal(document, () => button!.setControl({ caption: 'a\u0000' }), /control characters/);
		expectRefusal(document, () => button!.setControl({ fillColor: 'red' }), /RRGGBB/);
		expectRefusal(document, () => slide.addControl({ type: 'spinButton', bounds, value: 200 }), /between min and max/);
		expectRefusal(document, () => slide.addControl({ type: 'toString' as never, bounds }), /Unknown control type/);
		const plain = createPpt();
		plain.addSlide().addObject({ path: 'a.txt', preview: encodePng(2, 2, new Uint8Array(16)), bounds });
		expect(plain.slides[0]!.objects[0]!.control).toBeUndefined();
		expectRefusal(plain, () => plain.slides[0]!.objects[0]!.setControl({ caption: 'x' }), /not a control/);
	});
});
