/**
 * How the shapes of small Design Gallery objects are arranged, measured in groups
 * that Publisher made: places in points at the size it starts with. It stretches
 * them with the group. Only forms, colours, fonts and places are here; designs
 * with pictures are not.
 *
 * @module pub/design-layouts
 */

import { ACCENTS } from './design-accents.js';
import { STORIES } from './design-stories.js';
import type { PubCharacterChange, PubParagraphChange } from './text-format.js';

/** Number of a colour in the scheme of the publication, its value, or a part of a scheme colour in white. */
export type DesignColor = number | string | readonly [scheme: number, part: number];
export interface DesignPart {
	readonly fill?: DesignColor;
	/** Degrees, and places from 0 to 1 with their colours. */
	readonly gradient?: readonly [angle: number, ...stops: (readonly [number, DesignColor])[]];
	/** Width in points, and colour. */
	readonly line?: readonly [number, DesignColor];
	/** Degrees clockwise. */
	readonly turn?: number;
	/** Upside down. */
	readonly flip?: boolean;
	/** Left and right exchanged. */
	readonly mirror?: boolean;
	readonly adjust?: readonly number[];
	/** Unless the page wraps around the frame of a text and the outline of any other shape. */
	readonly wrap?: 'none' | 'square' | 'through';
	readonly text?: {
		/** Text of a new part. */
		readonly sample: string;
		readonly font: PubCharacterChange;
		readonly align?: 'left' | 'center' | 'right';
		readonly paragraph?: PubParagraphChange;
		/** Look of all paragraphs after the first. */
		readonly rest?: { readonly font: PubCharacterChange; readonly paragraph?: PubParagraphChange };
		/** Left, top, right and bottom. */
		readonly margins: readonly [number, number, number, number];
		readonly fit?: 'bestFit' | 'shrink' | 'none';
		readonly anchor?: 'middle' | 'bottom';
		readonly vertical?: boolean;
	};
}
/** Tag, or tag and instance, the form, its place, and its look. From back to front. */
export type DesignRow = readonly [part: number | readonly [number, number], form: string, frame: readonly [number, number, number, number], look?: DesignPart];
export interface DesignLayouts {
	/** Options that say which design it is, with their values for each of them; one that is not stored is left out. */
	readonly options: readonly (readonly (readonly [id: number, value: number])[])[];
	readonly sizes: readonly (readonly [width: number, height: number])[];
	/** Undefined for one with pictures or drawings of the gallery, or that Publisher's automation does not make. */
	readonly designs: readonly (readonly DesignRow[] | undefined)[];
	/** Designs, from 1, on a white ground. The others have none. */
	readonly white?: readonly number[];
	/** Options beside the design that Publisher gives a new object. */
	readonly beside?: readonly (readonly [id: number, value: number])[];
	/** Letters keep their size when the group is stretched. */
	readonly lettersStay?: boolean;
}
/** Values of the only option that tells the designs apart. */
const only = (id: number, values: readonly (number | undefined)[]): DesignLayouts['options'] => values.map((value) => (value === undefined ? [] : [[id, value] as const]));

const LOGOS: readonly (readonly DesignRow[])[] = [
	[
		[522, 'picture', [36.19, 0.01, 35.63, 17.81]],
		[523, 'text', [0, 17.84, 108, 21.75], { text: { sample: 'Organization', font: { fontName: 'Elephant', fontSizePoints: 15.4, kerningPoints: 0.5 }, align: 'center', margins: [0, 0, 0, 0] } }],
	],
	[
		[523, 'text', [0.13, 28.4, 107.88, 11.66], { text: { sample: 'ORGANIZATION', font: { fontName: 'Gill Sans MT', fontSizePoints: 9.6, bold: true, kerningPoints: 0.5, trackingPercent: 125 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
		[[526, 1], 'line', [0.13, 41.69, 107.88, 0], { line: [0.25, 0] }],
		[526, 'line', [0.13, 28.4, 0, 13.29], { line: [0.25, 0] }],
		[527, 'rectangle', [97.66, 41.69, 10.34, 2.99], { fill: 0, line: [0.25, 0] }],
		[522, 'picture', [0, 5.95, 44.86, 22.43]],
	],
	[
		[523, 'text', [27, 23.79, 81, 19.35], { text: { sample: 'Organization', font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 11.2, kerningPoints: 0.5 }, margins: [4.3, 0, 2.85, 0], anchor: 'middle' } }],
		[[530, 1], 'line', [31.95, 45.14, 76.05, 0], { line: [4, 0] }],
		[530, 'line', [27, 27, 0, 19.95], { line: [0.25, 0] }],
		[529, 'rectangle', [0, 0, 27, 27], { wrap: 'none', line: [0.25, 0] }],
		[522, 'picture', [2.59, 8.05, 21.81, 10.91]],
	],
	[
		[532, 'rectangle', [30.46, 0, 77.54, 24.43], { fill: 0 }],
		[531, 'line', [24.42, 12.18, 6.04, 0], { line: [1, 0] }],
		[523, 'text', [30.46, 0, 76.01, 24.43], { text: { sample: 'Organization', font: { fontName: 'Rockwell', fontSizePoints: 11.7, color: { scheme: 7 }, kerningPoints: 0.5 }, align: 'center', margins: [0, 0, 0, 0], anchor: 'middle' } }],
		[533, 'ellipse', [0, 0, 24.42, 24.42], { wrap: 'none', line: [1, 0] }],
		[522, 'picture', [3.3, 7.71, 17.83, 9]],
	],
	[
		[535, 'rectangle', [0, 0, 27.15, 26.85], { fill: 0 }],
		[534, 'line', [27.15, 17.75, 80.85, 0], { line: [1, 0] }],
		[523, 'text', [27.15, 0, 80.85, 17.25], { text: { sample: 'Organization', font: { fontName: 'Arial Black', fontSizePoints: 10.3, kerningPoints: 0.5 }, margins: [2.85, 0, 0, 0], anchor: 'middle' } }],
		[522, 'picture', [3, 7.81, 21.15, 10.58]],
	],
	[
		[523, 'text', [0, 6, 83.29, 17.25], { text: { sample: 'organization', font: { fontName: 'Gloucester MT Extra Condensed', fontSizePoints: 14, allCaps: true, kerningPoints: 0.5 }, align: 'right', margins: [2.85, 0, 4.3, 0] } }],
		[522, 'picture', [84.68, 8.02, 21.94, 10.97]],
		[538, 'line', [83.29, 0, 0, 27], { line: [0.25, 0] }],
	],
	[
		[522, 'picture', [0, 9.34, 21.94, 10.97]],
		[523, 'text', [23.44, 5.25, 84.56, 19.44], { text: { sample: 'Organization', font: { fontName: 'Goudy Old Style', fontSizePoints: 11, smallCaps: true, kerningPoints: 0.5, trackingPercent: 112.5 }, margins: [4.3, 2.85, 0, 2.85] } }],
		[[539, 1], 'line', [0, 25.69, 108, 0], { line: [2, 0] }],
		[539, 'line', [23.44, 0, 0, 34.88], { line: [0.25, 0] }],
	],
	[
		[522, 'picture', [0, 7.84, 21.94, 10.97]],
		[523, 'text', [21.94, 0, 86.06, 24.75], { text: { sample: 'Organization', font: { fontName: 'Garamond', fontSizePoints: 16.3, italic: true, kerningPoints: 0.5 }, margins: [2.15, 2.85, 0, 2.85] } }],
	],
	[
		[2788, 'blockArc', [8.62, 0, 90.76, 39.36], { fill: 0, line: [1, 0], adjust: [-10_282_699, 9729] }],
		[[2788, 1], 'blockArc', [8.62, 14.25, 90.76, 39.36], { fill: 0, line: [1, 0], flip: true, adjust: [-9_880_952, 9729] }],
		[522, 'picture', [42.19, 11.35, 23.63, 11.81]],
		[523, 'text', [0, 23.63, 108, 13.5], { text: { sample: 'Organization', font: { fontName: 'Copperplate Gothic Bold', fontSizePoints: 11.5, trackingPercent: 125 }, align: 'center', margins: [0, 0, 0, 0] } }],
	],
	[
		[542, 'rectangle', [0, 36.21, 108, 5.42], { fill: 0 }],
		[523, 'text', [0.05, 13.71, 107.91, 22.5], { text: { sample: 'organization', font: { fontName: 'Gill Sans MT Ext Condensed Bold', fontSizePoints: 14, allCaps: true, kerningPoints: 3 }, align: 'center', margins: [0, 2.85, 0, 2.85] } }],
		[522, 'picture', [40.31, 0.01, 27.38, 13.69]],
	],
];
const COUPONS: readonly (readonly DesignRow[])[] = [
	[
		[620, 'rectangle', [0, 0, 252, 144], { fill: 7, line: [4, 'FFFFFF'] }],
		[616, 'text', [18, 35.63, 216, 54.75], { fill: 7, text: { sample: '00% OFF', font: { fontName: 'Impact', fontSizePoints: 48.9, kerningPoints: -1 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
		[615, 'text', [18, 13.5, 216, 22.13], { fill: 7, text: { sample: 'Name of Item or Service', font: { fontName: 'Rockwell Condensed', fontSizePoints: 18.7, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
		[716, 'text', [18, 126, 115.67, 8.55], { fill: 7, text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4 }, align: 'right', margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[717, 'text', [133.82, 126, 100.18, 8.55], { fill: 7, text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 4 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[488, 'text', [18, 101.18, 216, 13.58], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Times New Roman', fontSizePoints: 10 }, margins: [2.85, 0, 2.85, 0] } }],
		[114, 'text', [18, 114.75, 216, 11.25], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell', fontSizePoints: 9.4 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[[7, 2], 'text', [18, 90.38, 216, 10.8], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Times New Roman', fontSizePoints: 10.1 }, margins: [2.85, 0, 2.85, 0] } }],
	],
	[
		[620, 'rectangle', [0, 0, 252, 144], { fill: 7, line: [4, 'FFFFFF'] }],
		[712, 'rectangle', [72, 13.5, 108, 117], { fill: 'CCCCCC' }],
		[615, 'text', [18, 13.5, 216, 20.63], { text: { sample: 'Name of Item or Service', font: { fontName: 'Rockwell', fontSizePoints: 16.7 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
		[716, 'text', [18, 126.86, 116.4, 7.69], { text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4 }, align: 'right', margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[717, 'text', [134.56, 126.86, 99.44, 7.69], { text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 4 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[488, 'text', [18, 104.74, 216, 12.38], { text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Rockwell', fontSizePoints: 8.7 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[713, 'rectangle', [50.41, 40.53, 151.18, 45.81], { fill: 7, line: [4, 0], turn: 355.8 }],
		[616, 'text', [50.41, 39.86, 147.67, 47.41], { turn: 355.8, text: { sample: 'FREE', font: { fontName: 'Rockwell Condensed', fontSizePoints: 38.9, bold: true, kerningPoints: -1 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
		[[7, 2], 'text', [18, 92.74, 216, 12], { wrap: 'none', text: { sample: 'Organization Name', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 9.2, trackingPercent: 112.5 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[114, 'text', [18, 117.11, 216, 9.75], { text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell', fontSizePoints: 7.6 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
	],
	[
		[620, 'rectangle', [0, 0, 252, 144], { fill: 7, line: [4, 'FFFFFF'] }],
		[615, 'text', [26.1, 54.94, 199.8, 22.13], { fill: 7, text: { sample: 'Name of Item or Service', font: { fontName: 'Goudy Old Style', fontSizePoints: 16 }, align: 'center', margins: [2.85, 1.4, 2.85, 1.4], anchor: 'bottom' } }],
		[[7, 2], 'text', [26.1, 77.06, 199.8, 20.81], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Goudy Old Style', fontSizePoints: 16.2, italic: true, trackingPercent: 112.5 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[114, 'text', [26.1, 117, 199.8, 15.45], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Goudy Old Style', fontSizePoints: 12.2 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[714, 'ellipse', [35.72, 13.88, 180.56, 36.88], { fill: 0 }],
		[616, 'text', [72.94, 13.5, 106.13, 36.88], { text: { sample: '2 for 1', font: { fontName: 'Goudy Old Style', fontSizePoints: 29.1, italic: true, color: { scheme: 7 }, kerningPoints: -1 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
		[716, 'text', [203.97, 94.92, 64.57, 10.5], { fill: 7, turn: 270, text: { sample: 'Expiration Date:', font: { fontName: 'Franklin Gothic Medium', fontSizePoints: 5 }, align: 'right', margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[717, 'text', [209.06, 35.44, 54.38, 10.5], { fill: 7, turn: 270, text: { sample: '00/00/00', font: { fontName: 'Franklin Gothic Medium', fontSizePoints: 5 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom', fit: 'shrink' } }],
		[488, 'text', [26.1, 97.88, 199.8, 19.13], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Goudy Old Style', fontSizePoints: 9.4 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		[715, 'line', [26.1, 77.06, 199.8, 0], { line: [0.25, 0] }],
	],
];

/** Signs of the same form in a row. */
const row = (count: number, form: string, step: number, width: number, height: number): readonly DesignRow[] =>
	Array.from({ length: count }, (_, i) => [[549, i + 1], form, [i * step, 0, width, height], { fill: 0 }]);
const boxes = (first: number, second: number, line?: DesignPart['line']): readonly DesignRow[] =>
	[0, 1, 2, 3].map((i) => [[552 + (i % 2), (i >> 1) + 1], 'rectangle', [i * 67.5, 0, 67.5, 72], { fill: i % 2 ? second : first, ...(line ? { line } : {}) }]);
/** Lines with a dot at their ends, in the third colour of the scheme. */
const bar = (part: number | readonly [number, number], x: number, y: number, width: number, height: number): DesignRow => [part, 'line', [x, y, width, height], { line: [1, 2] }];
const dot = (part: number | readonly [number, number], x: number, y: number): DesignRow => [part, 'ellipse', [x, y, 7.08, 7.08], { fill: 2 }];
const CHECKERBOARD: readonly DesignRow[] = Array.from({ length: 90 }, (_, i) => {
	const line = Math.floor(i / 10);
	return [[559, i + 1], 'rectangle', [(i % 10) * 28.8 + (line % 2) * 14.4, line * 14, 14.4, 14], { fill: 0 }];
});

/** By the number of the wizard. */
export const DESIGNS: ReadonlyMap<number, DesignLayouts> = new Map<number, DesignLayouts>([
	[4, { options: only(1, [undefined, 1, 2, 3, 4, 5, 6, 7, 8, 9]), sizes: LOGOS.map((_, i) => [108, i === 8 ? 53.61 : 54]), designs: LOGOS, white: [9] }],
	[49, { options: only(12, [undefined, 5, 12, 10]), sizes: [[252, 9], [252, 9], [252, 9.17], [252, 9.13]], designs: [row(16, 'ellipse', 16.21, 8.92, 8.92), row(14, 'ellipse', 18.71, 8.81, 8.81), row(10, 'diamond', 26.96, 9.37, 9.17), row(8, 'rectangle', 32.78, 22.54, 9.13)] }],
	[50, { options: only(12, [undefined, 2, 5]), sizes: [[270, 72], [270, 72], [270, 72]], designs: [boxes(0, 1), boxes(2, 1), boxes(7, 0, [0.25, 0])] }],
	[52, {
		options: only(12, [undefined, 1, 2]),
		white: [1, 2, 3],
		sizes: [[199.46, 172.64], [196.08, 7.08], [202.09, 7.08]],
		designs: [
			[bar(550, 3.54, 3.54, 188.83, 0), dot(551, 192.38, 0), dot([551, 1], 0, 165.56), bar([550, 1], 3.54, 3.54, 0, 162.02)],
			[bar(550, 0, 3.54, 189, 0), dot(551, 189, 0)],
			[bar(550, 3.54, 3.54, 191.46, 0), dot(551, 195, 0), dot([551, 1], 0, 0)],
		],
	}],
	[53, { options: only(12, [undefined]), beside: [[1, 4]], sizes: [[288, 126]], designs: [CHECKERBOARD] }],
	[60, { options: only(22, [1, 2, 3]), beside: [[20, 11], [23, 1], [390, 4]], sizes: [[252, 144], [252, 144], [252, 144]], designs: COUPONS, white: [1, 2, 3] }],
	...ACCENTS,
	...STORIES,
]);
