import { describe, expect, it } from 'vitest';
import type { PptLinkChange, PptText } from '../src/ppt-document.js';
import { PptPackage } from '../src/ppt/edit/persist-package.js';
import { childOf, childrenOf } from '../src/ppt/edit/record-node.js';
import { readTag } from '../src/ppt/edit/prog-tags.js';
import { describeSlide, editing, expectRefusal, outlineDeck, fixture, reopen, shapeNamed } from './ppt-editing-helpers.js';
import { PptDocument } from '../src/ppt-document.js';

const BOUNDS = { x: 100, y: 100, width: 3000, height: 300 };
function textBox(content = 'one two three four') {
	const document = editing();
	const slide = document.addSlide();
	const shape = slide.addTextBox({ bounds: BOUNDS, text: content, name: 'T' });
	return { document, slide, shape, text: shape.texts[0]! };
}
const savedText = (document: PptDocument) => reopen(document).slides.at(-1)!.shapes.find((shape) => shape.name === 'T')!.texts[0]!;
/** External hyperlinks and tooltips stored in the document. */
function stored(document: PptDocument) {
	const root = new PptPackage(document.serialize()).document;
	const list = childOf(root, 0x0409);
	return {
		links: list ? childrenOf(list, 0x0fd7).length : 0,
		tooltips: (readTag(childOf(root, 0x07d0), '___PPT9') ?? []).filter((node) => node.type === 0x0fe4).length,
	};
}

describe('PPT hyperlinks', () => {
	const targets: PptLinkChange[] = [
		{ type: 'url', url: 'https://example.com/a?b=c#part', tooltip: 'Tip Ω' },
		{ type: 'email', address: 'someone@example.com', subject: 'Hi & bye' },
		{ type: 'file', path: 'C:\\Temp\\file.txt', location: 'Sheet1' },
		{ type: 'slide', slideId: 257 },
		{ type: 'action', action: 'endShow' },
		{ type: 'program', path: 'notepad.exe' },
		{ type: 'macro', name: 'DoIt' },
		{ type: 'customShow', name: 'Short' },
	];
	it.each(targets)('links text and shapes: $type', (target) => {
		const { document, slide, text } = textBox();
		const before = describeSlide(document.slides[1]!);
		text.setLink(4, 7, target);
		const shape = slide.addShape({ type: 'rectangle', name: 'S', bounds: BOUNDS });
		shape.setLink(target);
		shape.setLink({ type: 'action', action: 'nextSlide' }, 'hover');
		const saved = reopen(document);
		expect(savedText(document).links).toEqual([{ start: 4, end: 7, trigger: 'click', ...target }]);
		const linked = saved.slides.at(-1)!.shapes.find((item) => item.name === 'S')!;
		expect([linked.link, linked.hoverLink]).toEqual([target, { type: 'action', action: 'nextSlide' }]);
		expect(describeSlide(saved.slides[1]!)).toEqual(before);
	});
	it('replaces and cuts existing links and drops the ones nothing uses', () => {
		const { document, text } = textBox();
		const base = stored(document);
		text.setLink(0, 18, { type: 'url', url: 'https://example.com/long', tooltip: 'Long' });
		text.setLink(4, 7, { type: 'url', url: 'https://example.com/two' });
		expect(savedText(document).links.map((link) => [link.start, link.end, 'url' in link && link.url])).toEqual([
			[0, 4, 'https://example.com/long'],
			[4, 7, 'https://example.com/two'],
			[7, 18, 'https://example.com/long'],
		]);
		expect(stored(document)).toEqual({ links: base.links + 2, tooltips: base.tooltips + 1 });
		text.setLink(0, 6, undefined);
		text.setLink(7, 18, undefined);
		expect(savedText(document).links.map((link) => [link.start, link.end])).toEqual([[6, 7]]);
		expect(stored(document)).toEqual({ links: base.links + 1, tooltips: base.tooltips });
		text.replaceText(5, 8, '', { removeAnchors: true });
		expect(stored(document)).toEqual(base);
	});
	it('moves link ranges with later text edits', () => {
		const { document, text } = textBox();
		text.setLink(4, 7, { type: 'slide', slideId: 256 });
		text.replaceText(0, 3, 'eleven');
		expect(savedText(document).links).toMatchObject([{ start: 7, end: 10 }]);
	});
	it('keeps a shared hyperlink until its last user is gone', () => {
		const { document, slide, shape } = textBox();
		const base = stored(document).links;
		shape.setLink({ type: 'url', url: 'https://example.com/' });
		const copy = slide.duplicate();
		shape.delete();
		expect(stored(document).links).toBe(base + 1);
		expect(copy.shapes[0]!.link).toEqual({ type: 'url', url: 'https://example.com/' });
		copy.delete();
		expect(stored(document).links).toBe(base);
	});
	it('reads and changes a link written by PowerPoint', () => {
		const document = editing();
		const text = shapeNamed(document, 1, 'LinkText').texts[0]!;
		const [link] = text.links;
		expect(link).toMatchObject({ type: 'url', trigger: 'click' });
		text.setLink(link!.start, link!.end, { type: 'url', url: 'https://example.org/new' });
		expect(shapeNamed(reopen(document), 1, 'LinkText').texts[0]!.links).toEqual([{ ...link, url: 'https://example.org/new' }]);
	});
	it('links outline text', () => {
		const document = new PptDocument(outlineDeck(fixture('ppt/editing.ppt')), { ooxmlMirror: 'discard' });
		const text = document.slides[0]!.texts[0]!;
		text.setLink(0, 3, { type: 'action', action: 'lastSlide' });
		expect(reopen(document).slides[0]!.texts[0]!.links).toEqual([{ start: 0, end: 3, trigger: 'click', type: 'action', action: 'lastSlide' }]);
	});
	it('refuses bad targets and ranges atomically', () => {
		const { document, slide, text, shape } = textBox();
		const url = { type: 'url', url: 'https://example.com' } as const;
		expectRefusal(document, () => text.setLink(3, 3, url), /nonempty range/);
		expectRefusal(document, () => text.setLink(0, 99, url), /nonempty range/);
		expectRefusal(document, () => text.setLink(0, 3, { type: 'url', url: 'a\nb' }), /control characters/);
		expectRefusal(document, () => shape.setLink({ type: 'slide', slideId: 9999 }), /not part of the presentation/);
		expectRefusal(document, () => shape.setLink({ type: 'action', action: 'jump' as never }), /Unknown slide show action/);
		expectRefusal(document, () => shape.setLink({ type: 'macro', name: 'M', tooltip: 'x' }), /no tooltip/);
		const group = slide.group([shape, slide.addTextBox({ bounds: BOUNDS })]);
		expectRefusal(document, () => group.setLink(url), /link its members/);
	});
});

describe('PPT text fields', () => {
	it('inserts, replaces and removes fields and keeps the others in place', () => {
		const { document, text } = textBox('Page  of ');
		text.insertField(9, { kind: 'date', format: 2 });
		text.insertField(5, { kind: 'slideNumber' });
		expect(text.text).toBe('Page * of *');
		expect(savedText(document).fields).toEqual([{ position: 5, kind: 'slideNumber' }, { position: 10, kind: 'date', format: 2 }]);
		text.replaceField(10, { kind: 'formattedDate', pattern: 'yyyy-MM-dd' });
		text.removeField(5);
		expect(savedText(document).text).toBe('Page  of *');
		expect(savedText(document).fields).toEqual([{ position: 9, kind: 'formattedDate', pattern: 'yyyy-MM-dd' }]);
	});
	it.each(['header', 'footer', 'placeholderDate'] as const)('writes a %s field', (kind) => {
		const { document, text } = textBox();
		text.insertField(0, { kind });
		expect(savedText(document).fields).toEqual([{ position: 0, kind }]);
	});
	it('refuses unknown fields and positions atomically', () => {
		const { document, text } = textBox();
		expectRefusal(document, () => text.insertField(0, { kind: 'toString' as never }), /Unknown field/);
		expectRefusal(document, () => text.insertField(99, { kind: 'slideNumber' }), /outside the text/);
		expectRefusal(document, () => text.insertField(0, { kind: 'date', format: 14 }), /0 to 13/);
		expectRefusal(document, () => text.insertField(0, { kind: 'slideNumber', format: 1 }), /Only a date/);
		expectRefusal(document, () => text.removeField(0), /no field/);
		expectRefusal(document, () => text.replaceField(0, { kind: 'slideNumber' }), /no field/);
	});
});

describe('PPT slide header and footer', () => {
	it('turns items on and off, creating the footer from the master', () => {
		const document = editing();
		const slide = document.addSlide();
		const count = document.slides[0]!.shapes.length;
		expect(slide.headerFooter).toEqual({ slideNumber: false });
		slide.setHeaderFooter({ slideNumber: true, footer: 'Internal', date: { format: 3 } });
		expect(reopen(document).slides.at(-1)!.headerFooter).toEqual({ slideNumber: true, footer: 'Internal', date: { format: 3 } });
		expect(slide.shapes.map((shape) => [shape.kind, shape.text])).toEqual([['text-box', 'Internal']]);
		slide.setHeaderFooter({ footer: 'Changed Ω', date: { text: 'Today' } });
		expect(reopen(document).slides.at(-1)!.headerFooter).toEqual({ slideNumber: true, footer: 'Changed Ω', date: { text: 'Today' } });
		slide.setHeaderFooter({ footer: null, slideNumber: false, date: null });
		const saved = reopen(document);
		expect(saved.slides.at(-1)!.headerFooter).toEqual({ slideNumber: false });
		expect([saved.slides.at(-1)!.shapes.length, saved.slides[0]!.shapes.length]).toEqual([0, count]);
	});
	it('refuses invalid values atomically', () => {
		const document = editing();
		expectRefusal(document, () => document.slides[0]!.setHeaderFooter({ footer: 'a\rb' }), /Footer must be/);
		expectRefusal(document, () => document.slides[0]!.setHeaderFooter({ date: { format: 99 } }), /0 to 13/);
	});
});

describe('text edits over links and fields', () => {
	/** Links as <...>, fields as {}. The text starts as 'one <LINK> two {} three'. */
	const after = (change: (text: PptText) => void): string => {
		const { document, text } = textBox();
		text.replaceText(0, text.text.length, 'one LINK two  three');
		text.setLink(4, 8, { type: 'url', url: 'https://example.com/' });
		text.insertField(13, { kind: 'slideNumber' });
		change(text);
		const saved = savedText(document);
		return [...saved.text].map((letter, i) => (saved.links.some((link) => link.start === i) ? '<' : '') + (saved.fields.some((field) => field.position === i) ? '{}' : letter) + (saved.links.some((link) => link.end === i + 1) ? '>' : '')).join('');
	};
	it('do what PowerPoint does where a part stays', () => {
		// TextRange.Characters(start + 1, length).Text in PowerPoint 16.
		for (const [start, end, text, expected] of [
			[4, 6, 'XYZ', 'one <XYZNK> two {} three'],
			[6, 8, 'XYZ', 'one <LI>XYZ two {} three'],
			[5, 7, 'XYZ', 'one <LXYZK> two {} three'],
			[2, 6, 'XYZ', 'onXYZ<NK> two {} three'],
			[6, 10, 'XYZ', 'one <LI>XYZwo {} three'],
			[4, 6, '', 'one <NK> two {} three'],
			[4, 4, 'AA', 'one AA<LINK> two {} three'],
			[8, 8, 'BB', 'one <LINK>BB two {} three'],
			[6, 6, 'EE', 'one <LIEENK> two {} three'],
			[13, 13, 'AA', 'one <LINK> two AA{} three'],
			[14, 14, 'AA', 'one <LINK> two {}AA three'],
		] as const) expect(after((item) => item.replaceText(start, end, text)), `${start}-${end}`).toBe(expected);
		for (const [start, end, text, expected] of [
			[3, 9, 'XYZ', 'oneXYZtwo {} three'],
			[11, 15, 'XYZ', 'one <LINK> twXYZthree'],
			[4, 8, '', 'one  two {} three'],
		] as const) {
			expect(() => after((item) => item.replaceText(start, end, text))).toThrow(/removeAnchors/);
			expect(after((item) => item.replaceText(start, end, text, { removeAnchors: true })), `${start}-${end}`).toBe(expected);
		}
	});
	it('keep the anchors of the words that stay', () => {
		expect(after((item) => { item.text = 'Now one new LINK, then two and * at last'; })).toBe('Now one new <LINK>, then two and {} at last');
		expect(after((item) => { item.text = 'LINK * end'; })).toBe('<LINK> {} end');
		expect(after((item) => item.replaceText(4, 8, 'OTHER'))).toBe('one <OTHER> two {} three');
		expect(() => after((item) => { item.text = 'Nothing of it'; })).toThrow(/removeAnchors/);
	});
});
