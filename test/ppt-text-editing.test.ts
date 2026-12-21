import { describe, expect, it } from 'vitest';
import { readCompoundFileStream } from '../src/ole2-stream-edit.js';
import { PptDocument } from '../src/ppt-document.js';
import {
	describeSlide,
	editing,
	expectRefusal,
	fixture,
	outlineDeck,
	reopen,
	shapeNamed,
} from './ppt-editing-helpers.js';

const native = () => new PptDocument(fixture('ppt/native-text.ppt'), { ooxmlMirror: 'discard' });
const streamLength = (document: PptDocument) =>
	readCompoundFileStream(document.serialize(), ['PowerPoint Document'])!.length;

describe('variable-length PPT text', () => {
	it.each(['', 'x', 'Two\rparagraphs', 'A much longer title than before', 'Ω wide 😀 text'])(
		'replaces a slide text with %j and keeps everything else',
		(value) => {
			const document = native();
			const other = describeSlide(document.slides[1]!);
			const body = describeSlide(document.slides[0]!).texts[1];
			document.slides[0]!.texts[0]!.text = value;
			const saved = reopen(document);
			expect(saved.slides[0]!.texts[0]!.text).toBe(value);
			expect(shapeNamed(saved, 0, 'FixtureTitle').text).toBe(value);
			expect(describeSlide(saved.slides[0]!).texts[1]).toEqual(body);
			expect(describeSlide(saved.slides[1]!)).toEqual(other);
		},
	);
	it('keeps the formatting of runs around an insertion', () => {
		const document = editing();
		const text = shapeNamed(document, 1, 'RichText').texts[0]!;
		const bold = text.runs.find((run) => run.text === 'bold')!;
		text.replaceText(bold.end, bold.end, 'er');
		const runs = shapeNamed(reopen(document), 1, 'RichText').texts[0]!.runs;
		expect(runs.find((run) => run.effective.bold)!.text).toBe('bolder');
		expect(runs.find((run) => run.effective.italic)!.text).toBe('italic');
		expect(runs.find((run) => run.effective.underline)!.text.trim()).toBe('underlined');
	});
	it('moves hyperlink ranges and refuses to drop one silently', () => {
		const document = editing();
		const text = shapeNamed(document, 1, 'LinkText').texts[0]!;
		const from = text.text.indexOf('example');
		expectRefusal(document, () => text.replaceText(from, text.text.length, ''), /link|anchor/i);
		text.replaceText(0, 5, 'Please visit');
		expect(text.text).toBe('Please visit the example site today');
		expectRefusal(document, () => text.replaceText(from + 7, text.text.length, ''), /link|anchor/i);
		text.replaceText(from + 7, text.text.length, 'nothing', { removeAnchors: true });
		expect(shapeNamed(reopen(document), 1, 'LinkText').text).toBe('Please visit the nothing');
	});
	it('replaces notes text of any length without touching its field shapes', () => {
		const document = native();
		const slide = document.slides[0]!;
		const others = slide.notes!.texts.filter((text) => text.role !== 'body').map((text) => text.text);
		slide.notes!.texts.find((text) => text.role === 'body')!.text = 'Longer notes Ω\rsecond line';
		const notes = reopen(document).slides[0]!.notes!;
		expect(notes.texts.find((text) => text.role === 'body')!.text).toBe('Longer notes Ω\rsecond line');
		expect(notes.texts.filter((text) => text.role !== 'body').map((text) => text.text)).toEqual(others);
	});
	it('fills an empty shape', () => {
		const document = editing();
		shapeNamed(document, 1, 'EmptyBox').text = 'Now filled';
		expect(shapeNamed(reopen(document), 1, 'EmptyBox').text).toBe('Now filled');
	});
	it('does not let repeated edits pile up, and compacts superseded text away', () => {
		const document = native();
		const text = document.slides[0]!.texts[0]!;
		text.text = 'First replacement value';
		const once = streamLength(document);
		for (let i = 0; i < 5; i++) text.text = `Replacement value no. ${i}`;
		expect(streamLength(document)).toBe(once);
		const model = document.slides.map(describeSlide);
		document.compact();
		expect(streamLength(document)).toBeLessThan(once);
		expect(document.slides.map(describeSlide)).toEqual(model);
		const bytes = Buffer.from(document.serialize());
		expect(bytes.includes(Buffer.from('Native title fixture', 'latin1'))).toBe(false);
	});
	it('leaves the document clean when nothing changes', () => {
		const document = editing();
		const shape = shapeNamed(document, 1, 'RichText');
		shape.text = shape.text!;
		shape.bounds = shape.bounds!;
		shape.texts[0]!.formatCharacters(0, 0, {});
		expect([document.dirty, document.revision]).toEqual([false, 0]);
		expect(document.serialize()).toEqual(fixture('ppt/editing.ppt'));
	});
});

describe('PPT outline text', () => {
	const deck = outlineDeck(fixture('ppt/editing.ppt'));
	it('resolves outline references to their shapes', () => {
		const document = new PptDocument(deck);
		const title = shapeNamed(document, 0, 'Title 1');
		expect([title.textReference, title.text]).toEqual(['outline', 'Outline title']);
		expect(describeSlide(document.slides[0]!).texts).toEqual(describeSlide(editing().slides[0]!).texts);
	});
	it('edits and formats outline text through the shape or the slide', () => {
		const document = new PptDocument(deck);
		const others = document.slides.slice(1).map(describeSlide);
		shapeNamed(document, 0, 'Title 1').text = 'A longer outline title Ω';
		const body = shapeNamed(document, 0, 'Text Placeholder 2').texts[0]!;
		body.replaceText(body.text.length, body.text.length, '\rAppended');
		body.formatCharacters(0, 5, { fontSizePoints: 32, color: { rgb: 'FF0000' } });
		body.paragraphs[3]!.format({ alignment: 'right' });
		const saved = reopen(document);
		expect(saved.slides[0]!.texts.map((text) => text.text)).toEqual([
			'A longer outline title Ω',
			'First level\rSecond level\rCentered line\rAppended',
		]);
		const text = shapeNamed(saved, 0, 'Text Placeholder 2').texts[0]!;
		expect(text.characterFormatAt(0).direct).toMatchObject({ fontSizePoints: 32, color: { rgb: 'FF0000' } });
		expect(text.paragraphs[3]!.effective.alignment).toBe('right');
		expect(saved.slides.slice(1).map(describeSlide)).toEqual(others);
	});
	it('renumbers the outline when a shape is deleted or a slide duplicated', () => {
		const document = new PptDocument(deck);
		document.slides[0]!.duplicate();
		shapeNamed(document, 0, 'Title 1').delete();
		const saved = reopen(document);
		expect(shapeNamed(saved, 0, 'Text Placeholder 2').text).toContain('First level');
		expect(shapeNamed(saved, 1, 'Title 1').text).toBe('Outline title');
		expect(saved.slides[0]!.texts).toHaveLength(1);
	});
});
