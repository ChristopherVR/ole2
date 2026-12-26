import { describe, expect, it } from 'vitest';
import { editPptSlideText, readPptSlideTexts, replacePptSlideText } from '../src/index.js';
import { fixture } from './ppt-editing-helpers.js';

describe('replacePptSlideText', () => {
	const input = fixture('sample-deck.ppt');
	const texts = (bytes: Uint8Array): string[][] => readPptSlideTexts(bytes).slides.map((slide) => slide.texts.map((text) => text.text));
	it('writes texts of any length at the same places as editPptSlideText', () => {
		texts(input).forEach((slide, slideIndex) =>
			slide.forEach((expectedText, textIndex) => {
				const edit = { slideIndex, textIndex, expectedText, text: `${expectedText} and Ωmore` };
				expect(editPptSlideText(input, edit).status).toBe('unsupported');
				const result = replacePptSlideText(input, edit, { ooxmlMirror: 'update' });
				expect(result.status).toBe('edited');
				const expected = texts(input);
				expected[slideIndex]![textIndex] = edit.text;
				expect(texts(result.bytes)).toEqual(expected);
			}),
		);
	});
	it('gives the input back when nothing can be edited', () => {
		const [text] = texts(input)[0]!;
		expect(replacePptSlideText(input, { slideIndex: 0, textIndex: 0, expectedText: 'other', text: 'x' })).toMatchObject({ status: 'unsupported', bytes: input });
		expect(replacePptSlideText(input, { slideIndex: 0, textIndex: 0, expectedText: text!, text: 'x' })).toMatchObject({ status: 'unsupported', reason: expect.stringContaining('OOXML mirror') });
		expect(replacePptSlideText(input, { slideIndex: 90, textIndex: 0, expectedText: 'other', text: 'x' }).status).toBe('unsupported');
		expect(replacePptSlideText(input, { slideIndex: 0, textIndex: 0, expectedText: text!, text: text! })).toEqual({ status: 'unchanged', bytes: input });
		expect(replacePptSlideText(new Uint8Array(20), { slideIndex: 0, textIndex: 0, expectedText: '', text: 'x' }).status).toBe('unsupported');
	});
});
