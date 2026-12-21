import { describe, expect, it } from 'vitest';
import { PptDocument } from '../src/ppt-document.js';
import { editing, expectRefusal, fixture, outlineDeck, reopen, shapeNamed } from './ppt-editing-helpers.js';

const text = (document: PptDocument, slide: number, name: string) =>
	shapeNamed(document, slide, name).texts[0]!;

describe('PPT character formatting', () => {
	it('separates direct from inherited values', () => {
		// The effective values equal what PowerPoint 16 reports for this file.
		const document = editing();
		const title = text(document, 0, 'Title 1').characterFormatAt(0);
		expect(title.direct.fontName).toBeUndefined();
		expect(title.effective).toMatchObject({ fontName: 'Aptos Display', bold: false, color: { rgb: '000000' } });
		const rich = text(document, 1, 'RichText');
		expect(rich.runs.find((run) => run.text === 'bold')!.direct.bold).toBe(true);
		expect(rich.runs[0]!.effective.fontSizePoints).toBe(18);
	});
	it('splits runs, adds a font once and keeps other formatting', () => {
		const document = editing();
		const title = text(document, 0, 'Title 1');
		title.formatCharacters(0, 7, { bold: true, underline: true, fontName: 'Fixture Sans', fontSizePoints: 44 });
		title.formatCharacters(3, 10, { italic: true, color: { scheme: 5 }, baselinePercent: 30 });
		text(document, 1, 'RichText').runs[0]!.format({ fontName: 'Fixture Sans' });
		const saved = reopen(document);
		const runs = text(saved, 0, 'Title 1').runs;
		expect(runs.map((run) => run.text)).toEqual(['Out', 'line', ' ti', 'tle']);
		expect(runs[0]!.direct).toMatchObject({ bold: true, underline: true, fontName: 'Fixture Sans', fontSizePoints: 44 });
		expect(runs[1]!.direct).toMatchObject({ bold: true, italic: true, baselinePercent: 30, color: { scheme: 5 } });
		expect(runs[2]!.direct.bold).toBeUndefined();
		expect(runs[2]!.direct.italic).toBe(true);
		expect(saved.fonts.filter((font) => font === 'Fixture Sans')).toHaveLength(1);
		expect(text(saved, 0, 'Text Placeholder 2').text).toBe(text(editing(), 0, 'Text Placeholder 2').text);
	});
	it('clears a direct value back to the inherited one', () => {
		const document = editing();
		const run = text(document, 1, 'RichText').runs.find((item) => item.text === 'bold')!;
		run.format({ bold: null });
		const format = text(reopen(document), 1, 'RichText').characterFormatAt(7);
		expect(format.direct.bold).toBeUndefined();
		expect(format.effective.bold).toBe(false);
	});
	it('formats notes text', () => {
		const document = editing();
		const notes = document.slides[0]!.notes!.texts.find((item) => item.role === 'body')!;
		notes.formatCharacters(0, 5, { bold: true, fontSizePoints: 20 });
		notes.formatParagraphs(0, 0, { alignment: 'center' });
		const saved = reopen(document).slides[0]!.notes!.texts.find((item) => item.role === 'body')!;
		expect(saved.runs[0]).toMatchObject({ text: 'Notes', direct: { bold: true, fontSizePoints: 20 } });
		expect(saved.paragraphs[0]!.effective.alignment).toBe('center');
	});
	it.each([
		[{ fontSizePoints: 0 }, /font size/],
		[{ color: { rgb: 'red' } }, /Colour/],
		[{ color: { scheme: 9 } }, /Scheme colour/],
		[{ fontName: '' }, /Font name/],
		[{ bold: 1 }, /bold/],
		[{ weight: 7 }, /Unknown/],
	])('refuses %j atomically', (change, reason) => {
		const document = editing();
		expectRefusal(document, () => text(document, 0, 'Title 1').formatCharacters(0, 3, change as never), reason);
	});
	it('refuses a range outside the text', () => {
		const document = editing();
		expectRefusal(document, () => text(document, 0, 'Title 1').formatCharacters(0, 99, { bold: true }), /range/i);
	});
});

describe('PPT paragraph formatting', () => {
	it('writes alignment, spacing, level, margins, bullets and numbering', () => {
		const document = editing();
		const body = text(document, 0, 'Text Placeholder 2');
		body.paragraphs[0]!.format({ alignment: 'right', lineSpacing: { percent: 200 }, spaceBefore: { points: 12 }, spaceAfter: { points: 6 } });
		body.paragraphs[1]!.format({ level: 3, bullet: { character: '–', fontName: 'Arial', color: { rgb: '00B050' }, size: { percent: 150 } } });
		body.paragraphs[2]!.format({ bullet: { numbering: { scheme: 3, startAt: 4 } } });
		const rich = text(document, 1, 'RichText');
		rich.paragraphs[3]!.format({ leftMarginPoints: 36, firstLinePoints: 18 });
		const saved = reopen(document);
		const [first, second, third] = text(saved, 0, 'Text Placeholder 2').paragraphs;
		expect(first!.effective).toMatchObject({ alignment: 'right', lineSpacing: { percent: 200 }, spaceBefore: { points: 12 }, spaceAfter: { points: 6 } });
		expect(second!.level).toBe(3);
		expect(second!.effective.bullet).toMatchObject({ visible: true, character: '–', fontName: 'Arial', color: { rgb: '00B050' }, size: { percent: 150 } });
		expect(third!.effective.bullet!.numbering).toEqual({ scheme: 3, startAt: 4 });
		expect(text(saved, 1, 'RichText').paragraphs[3]!.effective).toMatchObject({ leftMarginPoints: 36, firstLinePoints: 18 });
	});
	it('removes numbering and keeps the numbering of other paragraphs', () => {
		const document = editing();
		const body = text(document, 0, 'Text Placeholder 2');
		body.formatParagraphs(0, body.text.length, { bullet: { numbering: { scheme: 3, startAt: 1 } } });
		body.paragraphs[1]!.format({ bullet: { numbering: null } });
		const saved = text(reopen(document), 0, 'Text Placeholder 2').paragraphs;
		expect(saved.map((paragraph) => paragraph.effective.bullet?.numbering?.scheme)).toEqual([3, undefined, 3]);
	});
	it('numbers outline text', () => {
		const document = new PptDocument(outlineDeck(fixture('ppt/editing.ppt')));
		text(document, 0, 'Text Placeholder 2').paragraphs[1]!.format({ bullet: { numbering: { scheme: 3, startAt: 2 } } });
		const saved = text(reopen(document), 0, 'Text Placeholder 2').paragraphs;
		expect(saved.map((paragraph) => paragraph.effective.bullet?.numbering?.startAt)).toEqual([undefined, 2, undefined]);
	});
	it.each([
		[{ level: 5 }, /level/],
		[{ alignment: 'middle' }, /alignment/],
		[{ bullet: { character: 'ab' } }, /Bullet/],
	])('refuses %j atomically', (change, reason) => {
		const document = editing();
		expectRefusal(document, () => text(document, 0, 'Title 1').formatParagraphs(0, 0, change as never), reason);
	});
});

describe('PPT master text styles', () => {
	const main = (document: PptDocument) => {
		const id = document.slides[0]!.masterId;
		return document.masters.find((master) => master.kind === 'main' && master.masterId === id) ?? document.masters.find((master) => master.kind === 'main')!;
	};
	it('changes one level for every slide that inherits it', () => {
		const document = editing();
		for (const master of document.masters.filter((item) => item.kind === 'main')) {
			master.formatTextStyle('title', 0, { character: { fontSizePoints: 50, color: { rgb: '7030A0' } }, paragraph: { alignment: 'center' } });
			master.formatTextStyle('body', 1, { character: { fontSizePoints: 9 } });
		}
		const saved = reopen(document);
		expect(main(saved).textStyle('title')[0]!.character.fontSizePoints).toBe(50);
		const title = text(saved, 0, 'Title 1');
		expect(title.characterFormatAt(0).direct.fontSizePoints).toBeUndefined();
		expect(title.characterFormatAt(0).effective).toMatchObject({ fontSizePoints: 50, color: { rgb: '7030A0' } });
		expect(title.paragraphs[0]!.effective.alignment).toBe('center');
		const body = text(saved, 0, 'Text Placeholder 2');
		expect(body.characterFormatAt(body.paragraphs[1]!.start).effective.fontSizePoints).toBe(9);
		expect(body.characterFormatAt(0).effective.fontSizePoints).toBe(21);
	});
	it('refuses by default when the master keeps an OOXML copy, and on other masters', () => {
		const document = editing({});
		expectRefusal(document, () => main(document).formatTextStyle('title', 0, { character: { bold: true } }), /OOXML mirror/);
		const notes = document.masters.find((master) => master.kind === 'notes')!;
		expect(notes.textStyle('body')).toEqual([]);
		expectRefusal(document, () => notes.formatTextStyle('body', 0, {}), /main masters/);
	});
});
