/**
 * How Publisher draws a button of its 26 bars for web navigation, measured in bars
 * it made: places in points on a button of 126 by 25.2 points, or 36 for the large
 * ones, colours of the scheme and fonts.
 *
 * @module pub/navigation-designs
 */

/** A colour of the scheme, one that is made lighter, or with a negative number darker, or a value. */
export type BarColor = number | string | readonly [scheme: number, part: number];
export interface BarLook {
	readonly fill?: BarColor;
	/** Second colour, angle and focus of a gradient, as the drawing format has them. */
	readonly blend?: readonly [BarColor, number, number];
	readonly line?: readonly [width: number, color: BarColor];
	readonly turn?: number;
	/** How round the corners are, if not as usual. */
	readonly round?: number;
	readonly text?: readonly [font: string, size: number, bold: boolean, color: BarColor, align: 'left' | 'center' | 'right', marginAbove: number];
}
/** Kind of the part (0 a mark, 1 a line, 2 the button, 4 its text), its number, form, place and look. */
export type BarRow = readonly [kind: number, index: number, form: string, frame: readonly [number, number, number, number], look: BarLook];
export interface BarDesign {
	readonly shown: readonly BarRow[];
	/** The button of the page that shows the bar. */
	readonly selected: readonly BarRow[];
}
export const BUTTON = { width: 126, small: 25.2, large: 36, text: 23.4 } as const;
const WHITE = 'FFFFFF';
const BLACK = '000000';

const SMALL: readonly BarDesign[] = [
	{
		shown: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { fill: [2, 230], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [5.4, 1.8, 115.2, 21.6], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { fill: 1, line: [0.75, [2, -230]] }],
			[4, 0, 'text', [5.4, 1.8, 115.2, 21.6], { text: ['Arial', 9, true, 7, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 1.08, 126, 23.04], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [5.4, 1.8, 115.2, 21.6], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 1.08, 126, 23.04], { fill: 2, blend: [[2, 102], -90, 100] }],
			[4, 0, 'text', [5.4, 1.8, 115.2, 21.6], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'roundedRectangle', [0, 0.9, 126, 23.4], { fill: 1, round: 10800 }],
			[4, 0, 'text', [5.63, 1.8, 114.75, 21.6], { text: ['Georgia', 9, false, 7, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'roundedRectangle', [0, 0.9, 126, 23.4], { fill: [2, 204], round: 10800 }],
			[4, 0, 'text', [5.65, 1.8, 114.7, 21.6], { text: ['Georgia', 9, false, 7, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 1.8, 126, 21.6], { fill: 2, blend: [WHITE, 0, 100] }],
			[1, 0, 'line', [0, 2.1, 126, 0], { line: [2.25, 1] }],
			[4, 0, 'text', [1.8, 1.08, 122.4, 23.04], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[1, 0, 'line', [0, 1, 126, 0], { line: [2.25, 1] }],
			[4, 0, 'text', [1.8, 0, 122.4, 23.04], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { fill: 7, line: [0.75, [2, -230]] }],
			[4, 0, 'text', [1.8, 1.08, 122.4, 23.04], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { fill: [2, 77], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [1.8, 1.08, 122.4, 23.04], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'roundedRectangle', [0, 1.08, 126, 23.04], { fill: 7, line: [1.5, [2, -204]] }],
			[4, 0, 'text', [1.8, 1.8, 122.4, 21.6], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'roundedRectangle', [0, 1.08, 126, 23.04], { fill: 7, line: [1.5, 0] }],
			[4, 0, 'text', [1.8, 1.8, 122.4, 21.6], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [12.11, 10.81, 58.31, 12.96], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [1.8, 1.43, 122.4, 14.4], { text: ['Verdana', 8, true, BLACK, 'left', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [11.13, 10.81, 114, 12.96], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [0.88, 1.43, 122.4, 14.4], { text: ['Verdana', 8, true, BLACK, 'left', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [9.56, 2.06, 109.51, 22.24], { fill: [2, -230], line: [0.75, [2, -230]] }],
			[2, 1, 'rectangle', [6.93, 0.9, 111, 22.24], { fill: [2, 230], blend: [[2, 128], 0, 50], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [6, 0.9, 111, 23.4], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [9.56, 2.06, 109.51, 22.24], { fill: [2, -230], line: [0.75, [2, -230]] }],
			[2, 1, 'rectangle', [6.93, 0.9, 111, 22.24], { fill: [2, 230], blend: [7, 0, 50], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [6, 0.9, 111, 23.4], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.54, 0.9, 107.21, 23.4], { text: ['Trebuchet MS', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [9.16, 11.3, 2.45, 2.45], { fill: [2, -204] }],
			[0, 1, 'ellipse', [6.26, 9.69, 2.45, 2.45], { fill: [2, -204] }],
			[0, 2, 'ellipse', [6.26, 13.06, 2.45, 2.45], { fill: [2, -204] }],
			[0, 3, 'ellipse', [3.26, 8.19, 2.45, 2.45], { fill: [2, -204] }],
			[0, 4, 'ellipse', [3.26, 14.56, 2.45, 2.45], { fill: [2, -204] }],
		],
		selected: [
			[4, 0, 'text', [15.54, 0.9, 107.21, 23.4], { text: ['Trebuchet MS', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [9.16, 11.3, 2.45, 2.45], { fill: 1 }],
			[0, 1, 'ellipse', [6.26, 9.69, 2.45, 2.45], { fill: 1 }],
			[0, 2, 'ellipse', [6.26, 13.06, 2.45, 2.45], { fill: 1 }],
			[0, 3, 'ellipse', [3.26, 8.19, 2.45, 2.45], { fill: 1 }],
			[0, 4, 'ellipse', [3.26, 14.56, 2.45, 2.45], { fill: 1 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [13.92, 0.9, 107.21, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'triangle', [4.88, 9.6, 6, 6], { fill: 7, line: [0.75, 1], turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [13.92, 0.9, 107.21, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'triangle', [4.88, 9.6, 6, 6], { fill: 1, line: [0.75, 1], turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [14.53, 0.9, 107.21, 23.4], { text: ['Verdana', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'leftBrace', [4.26, 2.86, 5.73, 19.49], { line: [1, [2, -204]] }],
		],
		selected: [
			[4, 0, 'text', [14.53, 0.9, 107.21, 23.4], { text: ['Verdana', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'leftBrace', [4.26, 2.86, 5.73, 19.49], { line: [1, 1] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.92, 0.9, 107.21, 23.4], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [2.88, 7.1, 11, 11], { fill: 7, line: [0.75, 1], turn: 90 }],
			[0, 1, 'triangle', [6.38, 9.6, 6, 6], { fill: 0, turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [15.92, 0.9, 107.21, 23.4], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [2.88, 7.1, 11, 11], { fill: 1, line: [0.75, 1], turn: 90 }],
			[0, 1, 'triangle', [6.38, 9.6, 6, 6], { fill: 7, turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.52, 0.9, 107.21, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'roundedRectangle', [5.15, 9.1, 7, 7], { fill: 2, line: [0.75, 2], turn: 90 }],
			[0, 1, 'roundedRectangle', [3.28, 9.1, 7, 7], { line: [0.75, 0], turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [15.45, 0.9, 107.21, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'roundedRectangle', [5.22, 9.1, 7, 7], { fill: 1, line: [0.75, 1], turn: 90 }],
			[0, 1, 'roundedRectangle', [3.34, 9.1, 7, 7], { line: [0.75, 0], turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [0, 2.92, 126, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0, 1.13, 118.44, 0], { line: [1, 1] }],
			[0, 0, 'ellipse', [116.98, -1.12, 4.5, 4.5], { fill: 1 }],
		],
		selected: [
			[4, 0, 'text', [0, 2.48, 126, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0, 1.13, 118.44, 0], { line: [1, 2] }],
			[0, 0, 'ellipse', [116.98, -1.12, 4.5, 4.5], { fill: 2, line: [0.75, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [-0.37, 2.55, 126, 23.4], { text: ['Georgia', 8, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0.38, -0.75, 126, 0], { line: [3, 2] }],
			[1, 1, 'line', [-0.37, -0.75, 36, 0], { line: [3, 1] }],
		],
		selected: [
			[4, 0, 'text', [-0.02, 2.55, 126, 23.4], { text: ['Georgia', 8, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [-0.37, -0.75, 126, 0], { line: [3, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [8.27, 1.8, 112.46, 21.6], { text: ['Verdana', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [5.27, 5.4, 0, 14.4], { line: [1.5, 1] }],
		],
		selected: [
			[4, 0, 'text', [8.27, 1.8, 112.46, 21.6], { text: ['Verdana', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [5.27, 5.4, 0, 14.4], { line: [2.25, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [2.07, 9.67, 115.2, 14.4], { text: ['Times New Roman', 9, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [14.06, 1.13, 0, 9], { line: [1.2, 1] }],
			[1, 1, 'line', [13.31, 1.13, 110.63, 0], { line: [1.2, 1] }],
		],
		selected: [
			[4, 0, 'text', [2.07, 8.77, 115.2, 14.4], { text: ['Times New Roman', 9, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [14.06, 2.02, 0, 9], { line: [1.2, 2] }],
			[1, 1, 'line', [13.31, 2.02, 110.63, 0], { line: [1.2, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [5.4, 2.7, 115.2, 21.6], { text: ['Times New Roman', 9, false, BLACK, 'center', 0] }],
			[1, 0, 'line', [0, 0.9, 126, 0], { line: [1, 1] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 1.18, 126, 21.6], { fill: [2, 102], blend: [WHITE, 0, 100] }],
			[4, 0, 'text', [5.4, 2.55, 115.2, 21.6], { text: ['Times New Roman', 9, false, BLACK, 'center', 0] }],
			[1, 0, 'line', [0, 1.05, 126, 0], { line: [1, 1] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [7.88, 0.75, 110.24, 21.6], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
			[1, 0, 'line', [41.06, 24.45, 43.88, 0], { line: [1.5, 0] }],
		],
		selected: [
			[2, 0, 'rectangle', [41.06, 3.15, 43.88, 21.6], { fill: [2, 102], blend: [WHITE, 0, 0] }],
			[1, 0, 'line', [41.06, 24.15, 43.88, 0], { line: [1.5, 0] }],
			[4, 0, 'text', [7.88, 0.45, 110.24, 21.6], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [16.92, 1.8, 109.08, 21.6], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [13.2, 5.4, 0, 14.4], { line: [1.5, 1] }],
		],
		selected: [
			[4, 0, 'text', [16.92, 1.8, 109.08, 21.6], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [13.2, 5.4, 0, 14.4], { line: [1.5, 1] }],
			[0, 0, 'ellipse', [3.69, 9.6, 6, 6], { fill: [2, -204] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [14.63, 1.8, 110.24, 21.6], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [1.13, 1.8, 36, 0], { line: [3, 1] }],
		],
		selected: [
			[4, 0, 'text', [14.63, 1.8, 110.24, 21.6], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [1.13, 1.8, 36, 0], { line: [3, 0] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { line: [0.75, [2, -230]] }],
			[4, 0, 'text', [18.79, 1.8, 107.21, 21.6], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [7.55, 9.6, 6, 6], { fill: 2 }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0.9, 126, 23.4], { fill: 1, line: [0.75, [2, -204]] }],
			[4, 0, 'text', [18.79, 1.8, 107.21, 21.6], { text: ['Arial', 9, true, 7, 'left', 2.88] }],
			[0, 0, 'ellipse', [7.55, 9.6, 6, 6], { fill: 2 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.02, 1.8, 107.21, 21.6], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [3.77, 9.6, 6, 6], { fill: [2, -230] }],
		],
		selected: [
			[4, 0, 'text', [15.02, 1.8, 107.21, 21.6], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [3.77, 9.6, 6, 6], { fill: 1 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [14.83, 0.9, 107.57, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'rectangle', [3.59, 9.6, 6, 6], { fill: 1 }],
		],
		selected: [
			[4, 0, 'text', [14.84, 0.9, 107.57, 23.4], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'rectangle', [3.59, 9.6, 6, 6], { fill: 2 }],
		],
	},
	{
		shown: [
			[0, 0, 'ellipse', [4.48, 1.14, 18, 18], { fill: [2, 179] }],
			[4, 0, 'text', [14.31, 6.06, 107.21, 18], { text: ['Trebuchet MS', 9, true, BLACK, 'left', 0] }],
		],
		selected: [
			[0, 0, 'ellipse', [4.3, 1.89, 18, 18], { line: [0.75, 2] }],
			[4, 0, 'text', [14.13, 5.31, 107.57, 18], { text: ['Trebuchet MS', 9, true, BLACK, 'left', 0] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [14.25, 2.02, 100.85, 23.4], { line: [0.75, 2] }],
			[1, 0, 'line', [1.9, 19.27, 29.2, 0], { line: [3, 1] }],
			[1, 1, 'line', [4.1, 20.02, 120, 0], { line: [1, 1] }],
			[4, 0, 'text', [13.89, -0.23, 98.64, 20.16], { text: ['Arial', 9, true, [1, -230], 'left', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [11.97, 1.42, 103.14, 23.4], { fill: [2, 153] }],
			[1, 0, 'line', [1.9, 19.43, 29.2, 0], { line: [3, 1] }],
			[1, 1, 'line', [4.1, 20.18, 120, 0], { line: [1, 1] }],
			[4, 0, 'text', [13.89, -0.08, 98.64, 20.16], { text: ['Arial', 9, true, [1, -230], 'left', 2.88] }],
		],
	},
];
const LARGE: readonly BarDesign[] = [
	{
		shown: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: [2, 230], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: 1, line: [0.75, [2, -230]] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial', 9, true, 7, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [6.38, 0, 113.25, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0.38, 0, 126, 36], { fill: 2, blend: [[2, 102], -90, 100] }],
			[4, 0, 'text', [0, 0, 126.75, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'flowchartTerminator', [0, 0, 126, 36], { fill: 1 }],
			[4, 0, 'text', [5.63, 0, 114.75, 36], { text: ['Georgia', 9, false, 7, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'flowchartTerminator', [0, 0, 126, 36], { fill: [2, 204] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Georgia', 9, false, 7, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: 2, blend: [WHITE, 0, 100] }],
			[1, 0, 'line', [0, 0, 126, 0], { line: [2.25, 1] }],
			[4, 0, 'text', [6.02, 0, 113.96, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[1, 0, 'line', [0, 0.75, 126, 0], { line: [2.25, 1] }],
			[4, 0, 'text', [6.02, 0.75, 113.96, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: 7, line: [0.75, [2, -230]] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: [2, 77], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'roundedRectangle', [0, 0, 126, 36], { fill: 7, line: [1.5, [2, -204]] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'roundedRectangle', [0, 0, 126, 36], { fill: 7, line: [1.5, 0] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Arial Black', 8, false, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [11.31, 14, 58.31, 16.5], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Verdana', 8, true, BLACK, 'left', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [11.25, 14, 114, 16.5], { fill: 2, blend: [WHITE, -90, 100] }],
			[4, 0, 'text', [0, 0, 126, 36], { text: ['Verdana', 8, true, BLACK, 'left', 2.88] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [9.19, 1.02, 110.25, 36], { fill: [2, -230] }],
			[2, 1, 'rectangle', [6.56, -0.86, 111, 36], { fill: [2, 230], blend: [[2, 128], 0, 50], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [6, -0.86, 111, 36], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [9.19, 1.02, 110.25, 36], { fill: [2, -230] }],
			[2, 1, 'rectangle', [6.56, -0.86, 111, 36], { fill: [2, 230], blend: [7, 0, 50], line: [0.75, [2, -230]] }],
			[4, 0, 'text', [6, -0.48, 111, 36], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.54, 0, 107.21, 36], { text: ['Trebuchet MS', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [9.16, 16.7, 2.45, 2.45], { fill: [2, -204] }],
			[0, 1, 'ellipse', [6.26, 15.09, 2.45, 2.45], { fill: [2, -204] }],
			[0, 2, 'ellipse', [6.26, 18.46, 2.45, 2.45], { fill: [2, -204] }],
			[0, 3, 'ellipse', [3.26, 13.59, 2.45, 2.45], { fill: [2, -204] }],
			[0, 4, 'ellipse', [3.26, 19.96, 2.45, 2.45], { fill: [2, -204] }],
		],
		selected: [
			[4, 0, 'text', [15.54, 0, 107.21, 36], { text: ['Trebuchet MS', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [9.16, 16.7, 2.45, 2.45], { fill: 1 }],
			[0, 1, 'ellipse', [6.26, 15.09, 2.45, 2.45], { fill: 1 }],
			[0, 2, 'ellipse', [6.26, 18.46, 2.45, 2.45], { fill: 1 }],
			[0, 3, 'ellipse', [3.26, 13.59, 2.45, 2.45], { fill: 1 }],
			[0, 4, 'ellipse', [3.26, 19.96, 2.45, 2.45], { fill: 1 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [13.92, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'triangle', [4.88, 14.5, 6, 6], { fill: 7, line: [0.75, 1], turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [13.92, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'triangle', [4.88, 14.5, 6, 6], { fill: 1, line: [0.75, 1], turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [14.53, 0, 107.21, 36], { text: ['Verdana', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'leftBrace', [4.26, 4.72, 5.73, 25.79], { line: [1, [2, -204]] }],
		],
		selected: [
			[4, 0, 'text', [14.53, 0, 107.21, 36], { text: ['Verdana', 9, false, BLACK, 'left', 2.88] }],
			[0, 0, 'leftBrace', [4.26, 4.71, 5.73, 25.79], { line: [1.5, 1] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.92, 0, 107.21, 36], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [2.88, 11.83, 11, 11], { fill: 7, line: [0.75, 1], turn: 90 }],
			[0, 1, 'triangle', [6.38, 14.33, 6, 6], { fill: 0, turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [15.92, 0, 107.21, 36], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [2.88, 11.83, 11, 11], { fill: 1, line: [0.75, 1], turn: 90 }],
			[0, 1, 'triangle', [6.38, 14.33, 6, 6], { fill: 7, turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.52, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'roundedRectangle', [5.15, 15.8, 7, 7], { fill: 2, line: [0.75, 2], turn: 90 }],
			[0, 1, 'roundedRectangle', [3.28, 13.93, 7, 7], { line: [0.75, 0], turn: 90 }],
		],
		selected: [
			[4, 0, 'text', [15.45, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'roundedRectangle', [5.22, 15.26, 7, 7], { fill: 1, line: [0.75, 1], turn: 90 }],
			[0, 1, 'roundedRectangle', [3.34, 13.38, 7, 7], { line: [0.75, 0], turn: 90 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [0, 2.02, 126, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0, 0.23, 118.44, 0], { line: [1, 1] }],
			[0, 0, 'ellipse', [116.98, -2.02, 4.5, 4.5], { fill: 1 }],
		],
		selected: [
			[4, 0, 'text', [0, 1.58, 126, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0, 0.23, 118.44, 0], { line: [1, 2] }],
			[0, 0, 'ellipse', [116.98, -2.02, 4.5, 4.5], { fill: 2, line: [0.75, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [-0.37, 1.65, 126, 36], { text: ['Georgia', 8, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [0.38, -1.65, 126, 0], { line: [3, 2] }],
			[1, 1, 'line', [-0.37, -1.65, 36, 0], { line: [3, 1] }],
		],
		selected: [
			[4, 0, 'text', [-0.02, 1.65, 126, 36], { text: ['Georgia', 8, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [-0.37, -1.65, 126, 0], { line: [3, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [8.27, 0, 112.46, 36], { text: ['Verdana', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [5.27, 4.6, 0, 25.35], { line: [1.5, 1] }],
		],
		selected: [
			[4, 0, 'text', [8.27, 0, 112.46, 36], { text: ['Verdana', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [5.27, 4.6, 0, 25.35], { line: [2.25, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [0, 0.9, 126, 36], { text: ['Times New Roman', 9, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [11.99, -0.9, 0, 9], { line: [1.2, 1] }],
			[1, 1, 'line', [11.24, -0.9, 110.63, 0], { line: [1.2, 1] }],
		],
		selected: [
			[4, 0, 'text', [0, 0.6, 126, 36], { text: ['Times New Roman', 9, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [11.99, -0.9, 0, 9], { line: [1.2, 2] }],
			[1, 1, 'line', [11.24, -0.9, 110.63, 0], { line: [1.2, 2] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [1.13, 0.9, 123.75, 36], { text: ['Times New Roman', 9, false, BLACK, 'center', 0] }],
			[1, 0, 'line', [0, -0.9, 126, 0], { line: [1, 1] }],
		],
		selected: [
			[2, 0, 'rectangle', [0, -0.77, 126, 36], { fill: [2, 102], blend: [WHITE, 0, 100] }],
			[4, 0, 'text', [0, 0.6, 126, 36], { text: ['Times New Roman', 9, false, BLACK, 'center', 0] }],
			[1, 0, 'line', [0, -0.9, 126, 0], { line: [1, 1] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [7.88, -1.35, 110.24, 36], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
			[1, 0, 'line', [41.06, 37.35, 43.88, 0], { line: [1.5, 0] }],
		],
		selected: [
			[2, 0, 'rectangle', [41.06, 1.35, 43.88, 36], { fill: [2, 102], blend: [WHITE, 0, 0] }],
			[4, 0, 'text', [7.88, -1.35, 110.24, 36], { text: ['Arial', 9, true, BLACK, 'center', 2.88] }],
			[1, 0, 'line', [41.06, 37.35, 43.88, 0], { line: [1.5, 0] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [16.92, 0, 109.08, 36], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [13.2, 5.33, 0, 25.35], { line: [1.5, 1] }],
		],
		selected: [
			[4, 0, 'text', [16.92, 0, 109.08, 36], { text: ['Arial Black', 8, false, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [13.2, 5.33, 0, 25.35], { line: [1.5, 1] }],
			[0, 0, 'ellipse', [3.69, 15, 6, 6], { fill: [2, -204] }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [14.63, 1.65, 110.24, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [1.13, -1.65, 36, 0], { line: [3, 1] }],
		],
		selected: [
			[4, 0, 'text', [14.63, 1.65, 110.24, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[1, 0, 'line', [1.13, -1.65, 36, 0], { line: [3, 0] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { line: [0.75, [2, -230]] }],
			[4, 0, 'text', [18.79, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [7.55, 14.58, 6, 6], { fill: 2 }],
		],
		selected: [
			[2, 0, 'rectangle', [0, 0, 126, 36], { fill: 1, line: [0.75, [2, -204]] }],
			[4, 0, 'text', [18.79, 0, 107.21, 36], { text: ['Arial', 9, true, 7, 'left', 2.88] }],
			[0, 0, 'ellipse', [7.55, 14.58, 6, 6], { fill: 2 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.02, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [3.77, 14.58, 6, 6], { fill: [2, -230] }],
		],
		selected: [
			[4, 0, 'text', [15.02, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'ellipse', [3.77, 14.58, 6, 6], { fill: 1 }],
		],
	},
	{
		shown: [
			[4, 0, 'text', [15.02, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'rectangle', [3.77, 14.58, 6, 6], { fill: 1 }],
		],
		selected: [
			[4, 0, 'text', [15.02, 0, 107.21, 36], { text: ['Arial', 9, true, BLACK, 'left', 2.88] }],
			[0, 0, 'rectangle', [3.77, 14.58, 6, 6], { fill: 2 }],
		],
	},
	{
		shown: [
			[0, 0, 'ellipse', [4.48, 1.08, 21.75, 21.75], { fill: [2, 179] }],
			[4, 0, 'text', [14.31, 0, 107.21, 36], { text: ['Trebuchet MS', 9, true, BLACK, 'left', 0] }],
		],
		selected: [
			[0, 0, 'ellipse', [4.48, 1.08, 21.75, 21.75], { line: [0.75, 2] }],
			[4, 0, 'text', [14.31, 0, 107.21, 36], { text: ['Trebuchet MS', 9, true, BLACK, 'left', 0] }],
		],
	},
	{
		shown: [
			[2, 0, 'rectangle', [12.72, 0, 102.39, 36], { line: [0.75, 2] }],
			[1, 0, 'line', [1.9, 30, 29.2, 0], { line: [3, 1] }],
			[1, 1, 'line', [4.1, 30.75, 120, 0], { line: [1, 1] }],
			[4, 0, 'text', [12.72, 1.5, 98.64, 29.25], { text: ['Arial', 9, true, [1, -230], 'left', 2.88] }],
		],
		selected: [
			[2, 0, 'rectangle', [12.72, 0, 102.39, 36], { fill: [2, 153] }],
			[1, 0, 'line', [1.9, 30, 29.2, 0], { line: [3, 1] }],
			[1, 1, 'line', [4.1, 30.75, 120, 0], { line: [1, 1] }],
			[4, 0, 'text', [12.72, 1.5, 98.64, 29.25], { text: ['Arial', 9, true, [1, -230], 'left', 2.88] }],
		],
	},
];
export const BAR_DESIGNS = { small: SMALL, large: LARGE } as const;
