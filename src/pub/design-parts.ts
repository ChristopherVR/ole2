/**
 * Parts that designs of the gallery repeat: signs in a row, and what the forms
 * for answers are made of.
 *
 * @module pub/design-parts
 */

import type { DesignFrame, DesignPart, DesignRow, DesignText } from './design-types.js';

type Tag = DesignRow[0];
/** The same part `count` times, a step apart, numbered from the first one. */
export const run = (part: Tag, count: number, form: string, [x, y, width, height]: DesignFrame, [across, down]: readonly [number, number], look: DesignPart = {}): readonly DesignRow[] => {
	const [tag, first] = typeof part === 'number' ? [part, 0] : part;
	return Array.from({ length: count }, (_, i) => [[tag, first + i], form, [x + i * across, y + i * down, width, height], look]);
};
/** A line of text in the font of all forms. */
export const label = (part: Tag, frame: DesignFrame, sample: string, fontSizePoints: number, more: Omit<Partial<DesignText>, 'sample'> = {}): DesignRow => [
	part,
	'text',
	frame,
	{ text: { fit: 'none', ...more, sample, font: { fontName: 'Arial', fontSizePoints, ...more.font } } },
];
/** A line to write on. */
export const rule = (part: Tag, frame: DesignFrame): DesignRow => [part, 'line', frame, { line: [0.25, 0] }];
/** A field of a web form to write in. */
export const entry = (part: Tag, frame: DesignFrame, name: string): DesignRow => [part, 'control', frame, { control: { type: 'textBox', name, maximumLength: 255 } }];

const CHOICE = 67;
const [GROUND, SIGN, TEXT, BOX] = [1, 549, 259, 1589];
const none = [0, 0, 0, 0] as const;
/** A box to tick with its text. */
export const tick = (part: Tag, frame: DesignFrame, sample: string): DesignRow => {
	const [x, y, width, height] = frame;
	return [part, 'group', frame, { wizard: [CHOICE, [1, 1], [51, 1]], parts: [
		[GROUND, 'rectangle', frame, { wrap: 'none' }],
		label(TEXT, [x + 17.38, y, width - 17.38, height], sample, 6, { margins: none }),
		[BOX, 'rectangle', [x + 4.5, y, 8.38, 8.74], { line: [1, 0], wrap: 'none' }],
	] }];
};
/** An option button or a check box of a web form with its text. */
export const choice = (part: Tag, frame: DesignFrame, sample: string, name: string, value: string): DesignRow => {
	const [x, y, width, height] = frame;
	const single = value !== '';
	const wide = single ? 16.5 : 15.75;
	const sign: DesignRow = [SIGN, 'control', [x, y, wide, single ? 9 : 9.75], { control: single ? { type: 'optionButton', name, value } : { type: 'checkBox', name, value: 'Yes' } }];
	const text = label(TEXT, [x + wide, y, width - wide, height], sample, single ? 8 : 10, { margins: none });
	const ground: DesignRow = [GROUND, 'rectangle', frame, { wrap: 'none' }];
	return [part, 'group', frame, { wizard: single ? [CHOICE] : [CHOICE, [1, 1]], parts: single ? [ground, sign, text] : [ground, text, sign] }];
};
