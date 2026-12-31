/**
 * How the Design Gallery objects that go with a story are arranged, measured like
 * those of design-layouts.
 *
 * @module pub/design-stories
 */

import type { DesignLayouts } from './design-types.js';

/** Texts of new parts. */
const QUOTE = 'A sentence from the story that makes people want to read it.';
const POINTS = 'Heading\rFirst point\rSecond point\rThird point';
const CAPTION = 'Caption';

/** By the number of the wizard. A design without a list has pictures or drawings of the gallery. */
export const STORIES: readonly (readonly [wizardId: number, layouts: DesignLayouts])[] = [
	// Pull quotes of web pages.
	[103, {
		lettersStay: true,
		options: [[[20, 29], [22, 1]], [[20, 29], [22, 2]], [[20, 29], [22, 3]], [[20, 29], [22, 4]], [[20, 29], [22, 5]], [[20, 29], [22, 6]], [], [[20, 29], [22, 8]], [[20, 29], [22, 9]], [[20, 29], [22, 10]], [[20, 29], [22, 11]], [[20, 29], [22, 12]], [[20, 29], [22, 13]], [[20, 29], [22, 14]], [[20, 29], [22, 15]]],
		sizes: [[63, 110.98], [92.82, 156.86], [126.75, 113.63], [78.3, 130.5], [92.55, 169.13], [95.07, 117.75], [0, 0], [95.55, 142.5], [109.5, 103.05], [105.75, 109.95], [100.75, 132.17], [91.69, 148.43], [83.03, 174], [74.44, 137.42], [91.9, 153.07]],
		white: [1, 2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13, 14, 15],
		designs: [
			[
				[1868, 'text', [0, 0, 60.3, 110.98], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 8, bold: true }, paragraph: { alignment: 'right' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[1403, 'rectangle', [0, 0, 63, 110.98], { sides: [null, [0.25, 1], [0.25, 1], null], wrap: 'none' }],
			],
			undefined,
			undefined,
			[
				[1868, 'text', [0, 5.06, 78.3, 125.44], { fill: [2, 0.4], text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[[1594, 1], 'rectangle', [47.77, 0, 30.53, 6], { fill: 0, wrap: 'none' }],
				[1594, 'rectangle', [0, 0, 27.6, 6], { fill: 0, wrap: 'none' }],
				[1595, 'rectangle', [25.21, 0, 25.21, 6], { fill: 2, wrap: 'none' }],
			],
			[
				[[859, 1], 'rectangle', [0, 0, 92.55, 169.13], { line: [3, 2], wrap: 'none' }],
				[1868, 'text', [6.13, 5.63, 79.5, 155.5], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true, color: { scheme: 1 } }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[587, 4], 'line', [0, 0, 0, 117.75], { line: [4, 1], mirror: true }],
				[1868, 'text', [8.5, 0.3, 86.57, 117.45], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			undefined,
			[
				[1801, 'rectangle', [0.75, 0, 94.8, 142.5], { gradient: [90, [0, [2, 0.6]], [1, 7]] }],
				[1868, 'text', [0, 8.25, 95.55, 107.63], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			[
				[1868, 'text', [0, 0, 109.5, 103.05], { fill: 1, text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			[
				[1868, 'text', [0, 14.25, 105.75, 95.7], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true, color: { scheme: 1 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[1737, 'rectangle', [0, 0, 105.75, 14.25], { gradient: [180, [0, 2], [1, 7]] }],
			],
			[
				[1933, 'rectangle', [0, 0, 9, 132], { fill: 2 }],
				[1868, 'text', [16.9, 3.94, 83.85, 128.24], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[[1929, 1], 'line', [16.9, 0.31, 83.85, 0], { line: [0.25, 0] }],
			],
			undefined,
			undefined,
			[
				[[1922, 2], 'line', [0.09, 134.44, 74.25, 0], { line: [0.25, 1] }],
				[[2018, 1], 'rectangle', [26.72, 134.25, 21, 3.17], { fill: 1 }],
				[[1922, 1], 'line', [0.09, 2.86, 74.25, 0], { line: [0.25, 1] }],
				[2018, 'rectangle', [26.72, 0, 21, 3.17], { fill: 1 }],
				[1868, 'text', [0, 6.15, 74.44, 126.31], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[1868, 'text', [9.1, 0, 82.8, 153.07], { text: { sample: QUOTE, font: { fontName: 'Arial', fontSizePoints: 10, bold: true }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[1943, 'line', [0, 0, 0, 153], { line: [2.5, 3] }],
			],
		],
	}],
	// Sidebars of web pages.
	[104, {
		lettersStay: true,
		options: [[[20, 29], [22, 1]], [[20, 29], [22, 2]], [[20, 29], [22, 3]], [[20, 29], [22, 4]], [[20, 29], [22, 5]], [[20, 29], [22, 6]], [[20, 29], [22, 7]], [[20, 29], [22, 8]], [], [[20, 29], [22, 10]], [[20, 29], [22, 11]], [[20, 29], [22, 12]], [[20, 29], [22, 13]], [[20, 29], [22, 14]], [[20, 29], [22, 15]]],
		sizes: [[123.75, 151.13], [92.82, 189], [121.5, 228.75], [103.5, 211.5], [121.5, 218.25], [98.5, 184.5], [117, 199.13], [107.25, 252], [0, 0], [105.75, 250.5], [139.5, 194.06], [106.8, 250.87], [120.6, 253.21], [126, 198.14], [110.97, 200.22]],
		white: [1, 2, 3, 4, 5, 6, 7, 8, 10, 11, 12, 13, 14, 15],
		designs: [
			[
				[1339, 'text', [0, 4.13, 120.75, 147], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1403, 'rectangle', [0, 0, 123.75, 151.13], { sides: [null, [0.25, 1], [0.25, 1], null], wrap: 'none' }],
			],
			undefined,
			undefined,
			[
				[1339, 'text', [0, 4.5, 103.5, 207], { fill: [2, 0.4], text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 8, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[1594, 1], 'rectangle', [63.14, 0, 40.36, 6], { fill: 0, line: [0.25, 0], wrap: 'none' }],
				[1594, 'rectangle', [0, 0, 36.48, 6], { fill: 0, line: [0.25, 0], wrap: 'none' }],
				[1595, 'rectangle', [33.33, 0, 33.33, 6], { fill: 2, wrap: 'none' }],
				[1811, 'line', [0, 0.5, 103.5, 0], { line: [1, 0] }],
				[[1811, 1], 'line', [0, 6, 103.5, 0], { line: [1, 0] }],
			],
			[
				[[859, 1], 'rectangle', [0, 0, 121.5, 218.25], { line: [3, 2], wrap: 'none' }],
				[1339, 'text', [5.63, 6.75, 111.38, 204.38], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 7 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[[587, 4], 'line', [0, 0, 0, 184.5], { line: [4, 1], mirror: true }],
				[1339, 'text', [5.5, 0, 93, 184.5], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1339, 'text', [0, 0, 117, 199.13], { fill: [3, 0.4], text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1801, 'rectangle', [0, 0, 107.25, 252], { gradient: [90, [0, [2, 0.6]], [1, 7]] }],
				[1339, 'text', [4.13, 0, 99, 252], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			undefined,
			[
				[1737, 'rectangle', [0, 0, 105.75, 14.25], { gradient: [180, [0, 2], [1, 7]] }],
				[1339, 'text', [0, 13.5, 105.75, 237], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 8, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			undefined,
			undefined,
			undefined,
			[
				[[1922, 2], 'line', [0, 194.41, 126, 0], { line: [0.25, 1] }],
				[[2018, 1], 'rectangle', [52.5, 194.41, 21, 3.73], { fill: 1 }],
				[[1922, 1], 'line', [0, 3.8, 126, 0], { line: [0.25, 1] }],
				[2018, 'rectangle', [52.5, 0, 21, 3.92], { fill: 1 }],
				[1339, 'text', [0, 14.85, 126, 165.6], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 8, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1339, 'text', [9.72, 0, 101.25, 199.98], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, list: { style: 'bullet', bullet: '●', bulletFontName: 'Verdana', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1943, 'line', [0, 0.24, 0, 199.98], { line: [2.5, 3] }],
			],
		],
	}],
	// Sidebars.
	[107, {
		lettersStay: true,
		options: [[[22, 1]], [[22, 2]], [[22, 3]], [[22, 4]], [[22, 5]], [[22, 6]], [[22, 7]], [[22, 8]], [[22, 9]], [[22, 10]], [[22, 11]], [[22, 12]], [[22, 13]], [[22, 14]], [[22, 15]], [[22, 16]], [[20, 1], [22, 1]], [[20, 1], [22, 2]], [[20, 1], [22, 3]], [[20, 2], [22, 1]], [[20, 3], [22, 1]], [[20, 3], [22, 4]], [[20, 5], [22, 2]], [[20, 7], [22, 1]], [[20, 29], [22, 1]], [[20, 29], [22, 2]], [[20, 29], [22, 3]], [[20, 29], [22, 4]], [[20, 29], [22, 5]], [[20, 29], [22, 6]], [[20, 29], [22, 7]], [[20, 29], [22, 8]], [[20, 29], [22, 9]], [[20, 29], [22, 10]]],
		sizes: [[135, 171.45], [116.39, 219.02], [127.8, 204.75], [127.8, 152.98], [120.6, 193.76], [105.6, 227.25], [120.6, 176.78], [145.8, 232.16], [127.8, 251.12], [114.29, 243.72], [129.68, 191.25], [106.2, 245.25], [120.6, 252.53], [126, 208.16], [110.66, 199.98], [124.13, 177.75], [120.6, 175.5], [127.8, 216.5], [120.6, 211.57], [125.47, 243.75], [120.6, 283.53], [252, 117.63], [91.8, 228.03], [136.5, 263.25], [129.9, 288], [117, 202.1], [174.75, 148.98], [118.13, 213.9], [100.5, 228.16], [112.5, 219], [120.6, 240.22], [120, 194.68], [117, 193.35], [101.25, 261]],
		white: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34],
		designs: [
			[
				[364, 'rectangle', [0, 0, 135, 171.45], { fill: 2 }],
				[1339, 'text', [3.8, 7.65, 127.39, 158.13], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, paragraph: { spaceAfterPoints: 4.88 }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.2 }, list: { style: 'bullet', bullet: '·', bulletFontName: 'Symbol', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[360, 'line', [7.2, 7.2, 127.8, 0], { line: [0.25, 0] }],
			],
			undefined,
			[
				[369, 'rectangle', [0, 0, 127.8, 204.75], { fill: 2 }],
				[1339, 'text', [4.8, 0, 118.2, 204.75], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center', spaceBeforePoints: 9 }, rest: { font: { fontName: 'Arial', fontSizePoints: 10 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, spaceAfterPoints: 9, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Book', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1339, 'text', [0, 0, 127.8, 152.98], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 8.5, bold: true, allCaps: true }, paragraph: { lineSpacing: { lines: 1.1 } }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.1 }, list: { style: 'bullet', bullet: '·', bulletFontName: 'Symbol', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink', anchor: 'bottom' } }],
			],
			[
				[1424, 'rectangle', [0, 0, 120.6, 193.76], { fill: 2 }],
				[1339, 'text', [7.8, 10.38, 105, 177.38], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true }, paragraph: { alignment: 'center', spaceBeforePoints: 6 }, rest: { font: { fontName: 'Arial', fontSizePoints: 9.5 }, paragraph: { alignment: 'center', spaceAfterPoints: 9 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[378, 'line', [0, 0, 120.6, 0], { line: [2, 0] }],
				[[378, 1], 'line', [0, 193.76, 120.6, 0], { line: [2, 0] }],
			],
			[
				[1428, 'rectangle', [0, 0, 105.6, 227.25], { fill: [1, 0.2] }],
				[1339, 'text', [6.3, 15.03, 93, 205.47], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center', spaceAfterPoints: 9 }, rest: { font: { fontName: 'Arial', fontSizePoints: 10 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, spaceAfterPoints: 9, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 0, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[382, 'rightTriangle', [0, 0, 105.6, 15.03], { fill: 2, turn: 180, mirror: true }],
			],
			[
				[1339, 'text', [0, 1.5, 120.6, 175.28], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 8.5, bold: true }, paragraph: { spaceAfterPoints: 12 }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, spaceAfterPoints: 9, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 8.5, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1432, 'line', [0, 0, 120.6, 0], { line: [3, 0] }],
			],
			[
				[1479, 'roundedRectangle', [0, 0, 145.8, 232.16], { fill: 7, line: [6, [0, 0.2]], flip: true, adjust: [4428] }],
				[1339, 'text', [18, 15.39, 109.8, 201.38], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true, trackingPercent: 112.5 }, paragraph: { spaceAfterPoints: 12 }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, spaceAfterPoints: 8, lineSpacing: { lines: 1.25 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			undefined,
			[
				[397, 'rectangle', [1.47, 0.67, 111.34, 242.38], { fill: 2, line: [2.5, 0], turn: 359.3 }],
				[1339, 'text', [12.11, 10.64, 90.01, 222.43], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true, color: { scheme: 1 } }, paragraph: { spaceAfterPoints: 4.8, tabs: [{ positionPoints: 36, alignment: 'left', leader: 'none' }] }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.1 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			undefined,
			undefined,
			undefined,
			[
				[[1922, 2], 'line', [0, 204.44, 126, 0], { line: [0.25, 1] }],
				[[2018, 1], 'rectangle', [52.5, 204.44, 21, 3.73], { fill: 1 }],
				[[1922, 1], 'line', [0, 3.8, 126, 0], { line: [0.25, 1] }],
				[2018, 'rectangle', [52.5, 0, 21, 3.92], { fill: 1 }],
				[1339, 'text', [0, 19.13, 126, 179.25], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 9 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.1 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 9, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1943, 'line', [0, 0, 0, 199.98], { line: [2.5, 3] }],
				[1339, 'text', [9.41, 0, 101.25, 199.98], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true, trackingPercent: 130 }, paragraph: { lineSpacing: { lines: 1.15 } }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, spaceAfterPoints: 7.2, lineSpacing: { lines: 1.15 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 7, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			undefined,
			undefined,
			[
				[868, 'rectangle', [0, 0, 127.8, 22.05], { fill: 3 }],
				[1339, 'text', [0, 24.75, 127.8, 188.28], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 11, bold: true, color: { scheme: 1 } }, paragraph: { spaceAfterPoints: 4.8 }, rest: { font: { fontName: 'Arial', fontSizePoints: 9.5 }, paragraph: { firstLineIndentPoints: -10.05, leftIndentPoints: 10.05, spaceAfterPoints: 4.8, lineSpacing: { lines: 1.15 }, list: { style: 'bullet', bullet: '*', bulletFontName: 'Symbol', bulletSizePoints: 9.5, indentPoints: 10.05 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1581, 'line', [0, 216.5, 127.8, 0], { line: [1, 3] }],
			],
			undefined,
			[
				[1339, 'text', [24.08, 24.19, 101.4, 219.57], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, color: { scheme: 1 } }, rest: { font: { fontName: 'Arial', fontSizePoints: 10 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.1 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 9, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[427, 'rectangle', [13.95, 0, 4.61, 243.75], { fill: 1 }],
				[426, 'ellipse', [0, 6.19, 73.48, 12.58], { fill: 0 }],
			],
			undefined,
			[
				[1339, 'text', [0, 10.38, 252, 107.25], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 10 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 8.5, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[456, 'line', [0, 0, 252, 0], { line: [0.25, 1], mirror: true }],
				[460, 'rectangle', [0, 0, 31.7, 7.5], { fill: 1 }],
			],
			undefined,
			undefined,
			[
				[1339, 'text', [19.69, 24.19, 110.22, 263.81], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, allCaps: true }, paragraph: { alignment: 'center', spaceAfterPoints: 9 }, rest: { font: { fontName: 'Arial', fontSizePoints: 9 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, spaceAfterPoints: 9, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 8.5, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[423, 1], 'line', [10.75, 0, 0, 288], { line: [1.5, 1], mirror: true }],
				[423, 'line', [0, 15.98, 129.9, 0], { line: [3, 1], mirror: true }],
			],
			[
				[1740, 'rectangle', [0, 0, 117, 202.1], { fill: 1 }],
				[1339, 'text', [4.18, 6.63, 108.64, 195.48], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true, color: { scheme: 7 } }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5, color: { scheme: 7 } }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.15 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1736, 'line', [0, 1, 117, 0], { line: [2, 3] }],
			],
			[
				[1722, 'rectangle', [0, 13.5, 174.6, 135.48], { fill: [2, 0.2] }],
				[1339, 'text', [5.17, 19.69, 164.25, 125.81], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -7.2, leftIndentPoints: 7.2, spaceAfterPoints: 3, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 8.5, indentPoints: 7.2 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1604, 'rectangle', [80.63, -80.63, 13.5, 174.75], { fill: [1, 0.4], turn: 270 }],
			],
			undefined,
			[
				[1557, 'rectangle', [0, 0, 95.25, 222.91], { fill: 1 }],
				[1556, 'rectangle', [5.25, 5.25, 95.25, 222.91], { fill: 2 }],
				[1553, 'rectangle', [0, 0, 95.25, 222.91], { fill: 7, line: [0.25, 1] }],
				[1339, 'text', [4.5, 1.21, 86.25, 220.5], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.2 }, list: { style: 'bullet', bullet: 'ü', bulletFontName: 'Wingdings', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1729, 'rectangle', [0, 0, 112.5, 219], { gradient: [90, [0, [2, 0.4]], [1, 7]] }],
				[1339, 'text', [7.2, 7.2, 98.1, 204.48], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 9 }, paragraph: { firstLineIndentPoints: -8.64, leftIndentPoints: 8.64, lineSpacing: { lines: 1.1 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 8.64 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1813, 'rectangle', [0, 0, 120.6, 240.22], { gradient: [90, [0, 7], [0.5, 1], [1, 7]] }],
				[1339, 'text', [0, 33.62, 120.6, 166.23], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true, color: { scheme: 1 } }, paragraph: { spaceAfterPoints: 4.8 }, rest: { font: { fontName: 'Arial', fontSizePoints: 8.5 }, paragraph: { firstLineIndentPoints: -7.9, leftIndentPoints: 7.9, lineSpacing: { lines: 1.3 }, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 7.9 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
			],
			[
				[1813, 'rectangle', [0, 0, 120, 194.68], { line: [0.25, 1], wrap: 'none' }],
				[1339, 'text', [4.5, 17.67, 111, 172.5], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, paragraph: { alignment: 'center', spaceAfterPoints: 9 }, rest: { font: { fontName: 'Arial', fontSizePoints: 9 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 10, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[1811, 1], 'line', [0, 13.17, 120, 0], { line: [0.25, 1] }],
			],
			[
				[1339, 'text', [0, 9.75, 117, 183.6], { fill: 7, text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true }, rest: { font: { fontName: 'Arial', fontSizePoints: 10 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, list: { style: 'bullet', bullet: '●', bulletFontName: 'Times New Roman', bulletSizePoints: 8, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1595, 'rectangle', [39, 0, 39, 6], { fill: 2 }],
				[1594, 'rectangle', [0, 0, 39, 6], { fill: 0 }],
				[[1594, 1], 'rectangle', [78, 0, 39, 6], { fill: 0 }],
			],
			[
				[1758, 'rectangle', [0, 0, 101.25, 261], { gradient: [90, [0, [2, 0.8]], [1, 7]] }],
				[1339, 'text', [0, 18.38, 101.25, 233.63], { text: { sample: POINTS, font: { fontName: 'Times New Roman', fontSizePoints: 11, bold: true }, paragraph: { alignment: 'center', spaceAfterPoints: 8 }, rest: { font: { fontName: 'Arial', fontSizePoints: 10.5 }, paragraph: { firstLineIndentPoints: -10.8, leftIndentPoints: 10.8, list: { style: 'bullet', bullet: '●', bulletFontName: 'Franklin Gothic Medium', bulletSizePoints: 8.5, indentPoints: 10.8 } } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[1752, 1], 'pentagonArrow', [33.84, 0, 16.92, 12], { fill: 1, turn: 180, adjust: [7740] }],
				[[1754, 1], 'pentagonArrow', [50.31, 0, 16.92, 12], { fill: 3, flip: true, adjust: [7740] }],
				[1752, 'pentagonArrow', [0, 0, 16.92, 12], { fill: 1, turn: 180, adjust: [7740] }],
				[1754, 'pentagonArrow', [16.92, 0, 16.92, 12], { fill: 3, flip: true, adjust: [7740] }],
				[[1752, 2], 'pentagonArrow', [67.41, 0, 16.92, 12], { fill: 1, turn: 180, adjust: [7740] }],
				[[1754, 2], 'pentagonArrow', [84.33, 0, 16.92, 12], { fill: 3, flip: true, adjust: [7740] }],
			],
		],
	}],
	// Pull quotes.
	[108, {
		lettersStay: true,
		options: [[[22, 1]], [[22, 2]], [[22, 3]], [[22, 4]], [[22, 5]], [[22, 6]], [[22, 7]], [[22, 8]], [[22, 9]], [[22, 10]], [[22, 11]], [[22, 12]], [[22, 13]], [[22, 14]], [[22, 15]], [[22, 16]], [[20, 1], [22, 1]], [[20, 1], [22, 2]], [[20, 1], [22, 3]], [[20, 2], [22, 1]], [[20, 3], [22, 1]], [[20, 3], [22, 4]], [[20, 5], [22, 2]], [[20, 7], [22, 1]], [[20, 29], [22, 1]], [[20, 29], [22, 2]], [[20, 29], [22, 3]], [[20, 29], [22, 4]], [[20, 29], [22, 5]], [[20, 29], [22, 6]], [[20, 29], [22, 7]], [[20, 29], [22, 8]], [[20, 29], [22, 9]], [[20, 29], [22, 10]]],
		sizes: [[90, 135.94], [97.8, 135.37], [172.8, 166.5], [90.3, 111.68], [180, 75.98], [110.22, 129.78], [120.6, 160.35], [139.5, 138.15], [172.8, 81.13], [95.96, 140.46], [160.5, 82.69], [106.2, 156.75], [104.25, 188.69], [126, 153.22], [150, 116.96], [141, 126], [120.6, 189], [93, 118.07], [127.8, 88.2], [107.8, 148.5], [151.75, 99], [90.98, 153], [163.05, 91.5], [159.25, 110.25], [139.01, 103.5], [127.8, 112.42], [132.97, 128.25], [85.5, 151], [149.63, 144], [112.5, 131.6], [172.8, 118.48], [149.1, 103.5], [90.72, 210.38], [101.25, 179.63]],
		white: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34],
		designs: [
			[
				[[1868, 17], 'text', [0, 0, 90, 135.94], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 13, bold: true, italic: true }, paragraph: { alignment: 'right', lineSpacing: { lines: 1.15 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[[361, 20], 'line', [0, 0, 90, 0], { line: [0.25, 1] }],
			],
			[
				[[1397, 16], 'rectangle', [0, 0, 97.8, 135.37], { gradient: [180, [0, [2, 0.6]], [1, 7]] }],
				[[1868, 17], 'text', [2.15, 0, 95.65, 135.37], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true, italic: true, color: { scheme: 1 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[367, 22], 'rectangle', [0, 0, 53.77, 166.5], { fill: 1 }],
				[[369, 20], 'rectangle', [6.9, 21.82, 165.9, 144.68], { fill: 2 }],
				[[486, 16], 'rectangle', [99.9, 142.67, 72.9, 23.83], { fill: 7 }],
				[[1868, 17], 'text', [16.5, 21.82, 156.3, 144.68], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10.5, bold: true, italic: true }, paragraph: { lineSpacing: { lines: 1.75 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			[
				[[1868, 17], 'text', [0, 1.41, 88.18, 110.27], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true, color: { scheme: 1 } }, paragraph: { alignment: 'right', lineSpacing: { lines: 1.3 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[[1403, 16], 'rectangle', [0, 0, 90.3, 111.68], { sides: [null, [0.25, 1], [0.25, 1], null], wrap: 'none' }],
			],
			[
				[[1425, 16], 'rectangle', [0, 0, 180, 75.98], { gradient: [90, [0, [1, 0.2]], [1, 7]] }],
				[[1868, 17], 'text', [9.7, 10.18, 160.6, 55.62], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10.5, bold: true, italic: true }, paragraph: { lineSpacing: { lines: 1.25 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
				[[1427, 16], 'line', [9.7, 8.42, 160.6, 0], { line: [4, 7] }],
			],
			[
				[[1868, 17], 'text', [0, 18.38, 110.22, 93], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.25 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
				[[382, 1], 'rightTriangle', [0, 0, 110.22, 15.03], { fill: 2, turn: 180, mirror: true }],
				[[381, 1], 'rightTriangle', [0, 114.75, 110.22, 15.03], { fill: 1, mirror: true }],
			],
			[
				[[1868, 17], 'text', [0, 0, 120.6, 160.35], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 14, bold: true, italic: true }, paragraph: { alignment: 'center', spaceAfterPoints: 12, lineSpacing: { lines: 1.25 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1479, 16], 'roundedRectangle', [0, 0, 139.5, 138.15], { line: [6, [0, 0.2]], flip: true, adjust: [4428], wrap: 'none' }],
				[[1868, 17], 'text', [12.6, 12.6, 115.2, 116.1], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1434, 16], 'rectangle', [0, 0, 172.8, 81.13], { gradient: [90, [0, [2, 0.4]], [1, 7]] }],
				[[1868, 17], 'text', [0, 0, 172.8, 74.25], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true, italic: true, color: { scheme: 1 } }, paragraph: { lineSpacing: { lines: 1.4 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			undefined,
			[
				[1933, 'rectangle', [0, 0, 9, 78.08], { fill: 2 }],
				[[1929, 1], 'line', [16.9, 0.13, 143.6, 0], { line: [0.25, 0] }],
				[[1868, 17], 'text', [16.9, 3.6, 143.6, 79.09], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true, italic: true }, paragraph: { lineSpacing: { lines: 1.3 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			undefined,
			undefined,
			[
				[1922, 'line', [0, 3.8, 126, 0], { line: [0.25, 1] }],
				[[2018, 1], 'rectangle', [52.5, 0, 21, 3.92], { fill: 1 }],
				[[1922, 1], 'line', [0, 149.69, 126, 0], { line: [0.25, 1] }],
				[[2018, 2], 'rectangle', [52.5, 149.63, 21, 3.6], { fill: 1 }],
				[[1868, 17], 'text', [0, 8.68, 126, 136.13], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.3 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1868, 17], 'text', [9, 0, 141, 116.96], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true, italic: true }, paragraph: { lineSpacing: { lines: 1.4 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1943, 'line', [0, 0, 0, 116.96], { line: [2, 3] }],
			],
			undefined,
			undefined,
			[
				[[865, 17], 'rectangle', [0, 0, 93, 118.07], { fill: 1, line: [2, 0] }],
				[[1868, 17], 'text', [3.75, 0, 85.5, 118.07], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9, bold: true, italic: true, color: { scheme: 7 } }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.1 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1743, 16], 'rectangle', [0, 0, 127.8, 88.2], { gradient: [180, [0, [2, 0.8]], [1, 7]] }],
				[[1742, 16], 'line', [4, 0, 0, 88.2], { line: [8, [1, 0.6]] }],
				[[1868, 17], 'text', [8, 5.06, 112.05, 78.08], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 8, bold: true, italic: true }, paragraph: { lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1868, 17], 'text', [0, 0, 91.71, 148.5], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true }, paragraph: { alignment: 'right', lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[427, 19], 'rectangle', [95.65, 0, 12.15, 148.5], { fill: 1 }],
			],
			[
				[[1701, 16], 'rectangle', [0, 0, 151.75, 99], { fill: 1, line: [8, 3] }],
				[[1868, 17], 'text', [8.87, 5.72, 133.81, 86.53], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true, color: { scheme: 7 } }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[460, 25], 'rectangle', [0, 0, 90.98, 153], { fill: 1 }],
				[[1868, 17], 'text', [3.61, 7.13, 83.77, 135.13], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10.5, bold: true, italic: true, color: { scheme: 7 } }, paragraph: { lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
				[[486, 24], 'rectangle', [75.75, 142.26, 15.23, 10.74], { fill: 7, line: [0.25, 7] }],
				[[486, 23], 'rectangle', [0, 0, 34.69, 7.13], { fill: 7, line: [0.25, 7] }],
			],
			[
				[[1767, 16], 'rectangle', [0, 0, 162.9, 91.5], { gradient: [90, [0, [2, 0.4]], [1, 7]] }],
				[[1868, 17], 'text', [0, 3, 163.05, 85.5], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true, color: { scheme: 1 } }, paragraph: { alignment: 'center', spaceAfterPoints: 4.8, lineSpacing: { lines: 1.2 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
				[[587, 21], 'line', [0, 90, 163.05, 0], { line: [3, 1] }],
				[[587, 20], 'line', [0, 1.5, 163.05, 0], { line: [3, 1] }],
			],
			undefined,
			[
				[[1591, 16], 'rectangle', [0, 0, 139.01, 103.5], { fill: 7, line: [6, 1] }],
				[[1868, 17], 'text', [5.67, 5.54, 127.5, 92.25], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			[
				[[1737, 17], 'rectangle', [0, 0, 127.8, 14.68], { gradient: [180, [0, [2, 0.1]], [1, 2]] }],
				[[1740, 17], 'rectangle', [0, 14.68, 127.8, 97.75], { fill: 1 }],
				[[1736, 17], 'line', [0, 112.16, 127.8, 0], { line: [2, 3] }],
				[[1868, 17], 'text', [7.2, 21.88, 113.4, 82.21], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 8, bold: true, italic: true, color: { scheme: 7 } }, paragraph: { alignment: 'right', lineSpacing: { lines: 1.2 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
			],
			[
				[[1722, 17], 'rectangle', [0, 0, 132.97, 128.25], { fill: [2, 0.2] }],
				[[1868, 17], 'text', [3.4, 4.59, 126.17, 119.06], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1728, 16], 'rectangle', [0, 0, 85.5, 151], { gradient: [90, [0, [2, 0.4]], [1, 7]] }],
				[[1868, 17], 'text', [3.6, 4.75, 78.31, 130.1], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 9.5, bold: true, italic: true, color: { scheme: 1 } }, paragraph: { alignment: 'center', spaceAfterPoints: 4.8 }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
				[[1726, 21], 'line', [0, 0, 85.5, 0], { line: [4, 3] }],
			],
			[
				[[1555, 16], 'rectangle', [0, 0, 149.63, 144], { fill: 7, line: [1, 2] }],
				[[1868, 17], 'text', [4.59, 4.63, 140.44, 134.87], { fill: 7, text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 11.5, bold: true, italic: true, color: { scheme: 1 } }, paragraph: { lineSpacing: { lines: 1.3 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			undefined,
			[
				[[1745, 17], 'rectangle', [0, 0, 172.8, 118.48], { gradient: [90, [0, 7], [0.5, 1], [1, 7]] }],
				[[1746, 17], 'rectangle', [0, 19.98, 172.8, 78.53], { fill: 7, line: [1, 1] }],
				[[1868, 17], 'text', [5.95, 21.74, 160.91, 75], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10.5, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.2 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none', anchor: 'middle' } }],
			],
			[
				[[1500, 16], 'rectangle', [0, 0, 149.1, 103.5], { fill: 1 }],
				[[1868, 17], 'text', [3.45, 0, 142.2, 103.5], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true, color: { scheme: 7 } }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.5 } }, margins: [10.05, 2.85, 10.05, 2.85], fit: 'shrink', anchor: 'middle' } }],
			],
			undefined,
			[
				[[1757, 17], 'rectangle', [0, 0, 101.25, 10.88], { fill: 1 }],
				[[1758, 16], 'rectangle', [0, 10.88, 101.25, 168.75], { gradient: [90, [0, [2, 0.8]], [1, 7]] }],
				[[1868, 17], 'text', [3.45, 21, 94.35, 158.63], { text: { sample: QUOTE, font: { fontName: 'Times New Roman', fontSizePoints: 10, bold: true, italic: true }, paragraph: { alignment: 'center', lineSpacing: { lines: 1.5 } }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'none' } }],
				[[1759, 16], 'hexagon', [10.99, 0, 79.28, 10.88], { fill: [1, 0.4], adjust: [2279] }],
				[[1757, 18], 'hexagon', [22.99, 0, 55.27, 10.88], { fill: 1, adjust: [3517] }],
			],
		],
	}],
	// Picture captions.
	[109, {
		lettersStay: true,
		options: [[[20, 29], [22, 1]], [[20, 29], [22, 2]], [[20, 29], [22, 3]], [[20, 29], [22, 4]], [[20, 29], [22, 5]], [[20, 29], [22, 6]], [[20, 29], [22, 7]], [[20, 29], [22, 8]], [[20, 29], [22, 9]], [[20, 29], [22, 10]], [[20, 29], [22, 11]], [[20, 29], [22, 12]], [[20, 29], [22, 13]], [[20, 29], [22, 14]], [[20, 29], [22, 15]], [[20, 29], [22, 16]], [[20, 29], [22, 17]], [[20, 29], [22, 18]], [[20, 29], [22, 19]], [[20, 29], [22, 20]], [[20, 29], [22, 21]], [[20, 29], [22, 22]], [[20, 29], [22, 23]], [[20, 29], [22, 24]], [[20, 29], [22, 25]], [[20, 29], [22, 26]], [[20, 29], [22, 27]], [[20, 29], [22, 28]], [[20, 29], [22, 29]], [[20, 29], [22, 30]], [[20, 29], [22, 31]], [[20, 29], [22, 32]], [[20, 29], [22, 33]], [[20, 29], [22, 34]], [[20, 29], [22, 35]], [[20, 29], [22, 36]]],
		sizes: [[213, 216], [213, 216], [267, 162], [267, 162], [213, 198], [213, 198], [249, 162], [249, 162], [213, 198], [213, 198], [249, 162], [249, 162], [213, 203], [213, 203], [254, 162], [254, 162], [213, 198], [213, 198], [249, 162], [249, 162], [213, 184.5], [213, 189], [282, 162], [283.5, 162], [213, 183.75], [213, 189], [282, 162], [283.5, 162], [213, 162], [213, 162], [213, 162], [213, 162], [213, 233.43], [213, 233.43], [273, 162.09], [273, 162.09]],
		white: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36],
		designs: [
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 162, 213, 54], { wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none' } }],
			],
			[
				[2153, 'rectangle', [0, 54, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 213, 54], { wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'bottom' } }],
			],
			[
				[2153, 'rectangle', [54, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 54, 162], { wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [213, 0, 54, 162], { wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'bottom', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 162, 213, 36], { sides: [null, null, null, [1, 0]], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 36, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 213, 36], { sides: [null, [1, 0], null, null], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [36, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 36, 162], { sides: [[1, 0], null, null, null], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [213, 0, 36, 162], { sides: [null, null, [1, 0], null], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10 }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 162, 213, 36], { fill: [2, 0.4], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none' } }],
			],
			[
				[2153, 'rectangle', [0, 36, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 213, 36], { fill: [2, 0.4], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none', anchor: 'bottom' } }],
			],
			[
				[2153, 'rectangle', [36, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 36, 162], { fill: [2, 0.4], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [213, 0, 36, 162], { fill: [2, 0.4], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', anchor: 'bottom', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 167, 213, 36], { fill: 2, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none' } }],
			],
			[
				[2153, 'rectangle', [0, 41, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 213, 36], { fill: 2, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none', anchor: 'bottom' } }],
			],
			[
				[2153, 'rectangle', [41, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 36, 162], { fill: 2, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [218, 0, 36, 162], { fill: 2, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', anchor: 'bottom', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 162, 213, 36], { fill: 0, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none' } }],
			],
			[
				[2153, 'rectangle', [0, 36, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 213, 36], { fill: 0, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [5.04, 2.88, 5.04, 2.88], fit: 'none', anchor: 'bottom' } }],
			],
			[
				[2153, 'rectangle', [36, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 0, 36, 162], { fill: 0, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [213, 0, 36, 162], { fill: 0, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, margins: [2.88, 5.04, 2.88, 2.88], fit: 'none', anchor: 'bottom', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [27.75, 135, 157.5, 49.5], { fill: 7, line: [2.25, 2], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 2 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 27, 213, 162], { wrap: 'square' }],
				[2154, 'text', [27.75, 0, 157.5, 49.5], { fill: 7, line: [2.25, 2], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 2 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [69, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 31.5, 90, 99], { fill: 7, line: [2.25, 2], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 2 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [193.5, 31.5, 90, 99], { fill: 7, line: [2.25, 2], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 2 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [28.5, 134.25, 157.5, 49.5], { fill: 2, line: [2.25, 7], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 7 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 27, 213, 162], { wrap: 'square' }],
				[2154, 'text', [27.75, 0, 157.5, 49.5], { fill: 2, line: [2.25, 7], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 7 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [69, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 31.5, 90, 99], { fill: 2, line: [2.25, 7], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 7 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [193.5, 31.5, 90, 99], { fill: 2, line: [2.25, 7], wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 11, bold: true, color: { scheme: 7 } }, margins: [5.76, 5.76, 5.76, 5.76], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 119.25, 213, 31.5], { sides: [null, [3, 7], null, [3, 7]], fill: 4, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 9, bold: true, color: { scheme: 1 } }, paragraph: { alignment: 'center' }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [0, 13.5, 213, 31.5], { sides: [null, [3, 7], null, [3, 7]], fill: 4, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 9, bold: true, color: { scheme: 1 } }, paragraph: { alignment: 'center' }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle' } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [9, 0, 31.5, 162], { sides: [[3, 7], null, [3, 7], null], fill: 4, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 9, bold: true, color: { scheme: 1 } }, paragraph: { alignment: 'center' }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle', vertical: true } }],
			],
			[
				[2153, 'rectangle', [0, 0, 213, 162], { wrap: 'square' }],
				[2154, 'text', [170.25, 0, 31.5, 162], { sides: [[3, 7], null, [3, 7], null], fill: 4, wrap: 'through', text: { sample: CAPTION, font: { fontName: 'Corbel', fontSizePoints: 9, bold: true, color: { scheme: 1 } }, paragraph: { alignment: 'center' }, margins: [2.88, 2.88, 2.88, 2.88], fit: 'none', anchor: 'middle', vertical: true } }],
			],
			undefined,
			undefined,
			undefined,
			undefined,
		],
	}],
	// E-mail buttons.
	[133, {
		lettersStay: true,
		grounds: { 2: [0, 0.00232, 1, 0.99768], 3: [0.0012, 0, 0.9988, 1], 8: [0.00253, 0, 0.99747, 1] },
		options: [[], [[1, 1]], [[1, 2]], [[1, 3]], [[1, 4]], [[1, 5]], [[1, 6]], [[1, 7]], [[1, 8]], [[1, 9]]],
		sizes: [[82.65, 39.3], [90.22, 32.25], [112.45, 46.8], [94.32, 37.44], [135.36, 46.8], [117.36, 42.48], [119.52, 41.76], [59.19, 39.6], [126, 39.6], [108.22, 32.17]],
		designs: [
			[
				[[1870, 1], 'rectangle', [0.16, 15.64, 68.1, 7.5], { fill: 2, line: [2, 0] }],
				[1870, 'rectangle', [0.16, 15.64, 33.91, 7.5], { fill: 0 }],
				[1857, 'text', [3.18, 1.99, 61.9, 13.01], { text: { sample: 'E-mail', font: { fontName: 'Georgia', fontSizePoints: 8, bold: true }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1861, 'rectangle', [0, 0, 68.26, 23.14], { wrap: 'none' }],
			],
			[
				[1870, 'roundedRectangle', [0, 2.29, 81.6, 12.3], { fill: 0, adjust: [10800] }],
				[1857, 'text', [6.6, 0.08, 68.63, 14.51], { text: { sample: 'E-mail', font: { fontName: 'Verdana', fontSizePoints: 8, bold: true, allCaps: true, color: { scheme: 7 } }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1861, 'rectangle', [0, 0, 81.6, 14.59], { wrap: 'none' }],
			],
			undefined,
			[
				[[1870, 1], 'ellipse', [0, 0, 74.85, 20.55], { fill: 2 }],
				[1870, 'ellipse', [2.63, 1.42, 69.6, 17.8], { line: [1.5, 7], wrap: 'none' }],
				[1857, 'text', [10.99, 2.55, 52.86, 15.38], { text: { sample: 'E-mail', font: { fontName: 'Trebuchet MS', fontSizePoints: 8, bold: true }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink', anchor: 'middle' } }],
				[1861, 'rectangle', [0, 0, 74.85, 20.55], { wrap: 'none' }],
			],
			[
				[1857, 'text', [0, 0, 109.35, 16.8], { text: { sample: 'E-mail', font: { fontName: 'Arial Black', fontSizePoints: 8 }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[1871, 'line', [0, 2.1, 113.25, 0], { line: [1, 0] }],
				[[1871, 1], 'line', [0, 18.1, 113.25, 0], { line: [4, 0] }],
				[1861, 'rectangle', [0, 0, 113.25, 20.18], { wrap: 'none' }],
			],
			[
				[[1870, 1], 'ellipse', [0, 1, 102.45, 26.05], { fill: 1 }],
				[1870, 'ellipse', [9, 0, 84.46, 28.05], { fill: 7 }],
				[1857, 'text', [15.97, 0, 70.5, 28.05], { text: { sample: 'E-mail', font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 10 }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink', anchor: 'middle' } }],
				[1861, 'rectangle', [0, 0, 102.45, 28.05], { wrap: 'none' }],
			],
			[
				[[1870, 1], 'rectangle', [0, 0, 18, 27.15], { fill: 0 }],
				[[1871, 1], 'line', [18, 17.85, 90, 0], { line: [1, 0] }],
				[1871, 'line', [9, 17.83, 9, 0], { line: [0.25, 7] }],
				[1870, 'ellipse', [6.75, 15.6, 4.5, 4.5], { fill: 7 }],
				[1857, 'text', [18, 1.42, 90, 15.82], { text: { sample: 'E-mail', font: { fontName: 'Arial Black', fontSizePoints: 10 }, margins: [2.85, 0, 0, 0], fit: 'shrink' } }],
				[1861, 'rectangle', [0, 0, 108, 27.15], { wrap: 'none' }],
			],
			[
				[[1870, 1], 'rectangle', [6.91, 0, 38.46, 14.63], { fill: 1 }],
				[1871, 'line', [6.91, 28.31, 38.46, 0], { line: [4, 1] }],
				[1857, 'text', [0, 10.88, 52.13, 17.43], { text: { sample: 'E-mail', font: { fontName: 'Arial Black', fontSizePoints: 8 }, paragraph: { alignment: 'center' }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink', anchor: 'middle' } }],
				[1870, 'triangle', [8.64, 2.25, 35, 10.46], { line: [2, 7], flip: true, adjust: [10576], wrap: 'none' }],
				[1861, 'rectangle', [0.15, 0, 51.98, 29.93], { wrap: 'none' }],
			],
			[
				[1870, 'ellipse', [0.23, 0.3, 22.07, 22.07], { fill: 1, line: [1, 0] }],
				[1857, 'text', [9.71, 0.83, 108.26, 21.59], { fill: 7, text: { sample: 'E-mail', font: { fontName: 'Arial Black', fontSizePoints: 10 }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink', anchor: 'middle' } }],
				[1861, 'rectangle', [0, 0, 117.97, 22.43], { wrap: 'none' }],
				[[1870, 2], 'rectangle', [9.6, 21.67, 108.38, 0.83], { fill: 0, line: [1, 0] }],
				[[1870, 1], 'rectangle', [9.64, 0.11, 108.34, 0.83], { fill: 0, line: [1, 0] }],
			],
			[
				[1857, 'text', [25.2, 1.8, 78.63, 19.53], { text: { sample: 'E-mail', font: { fontName: 'Trebuchet MS', fontSizePoints: 10, bold: true }, margins: [2.85, 2.85, 2.85, 2.85], fit: 'shrink' } }],
				[[1870, 1], 'ellipse', [0, 0, 21.33, 21.33], { fill: 0 }],
				[1870, 'rectangle', [4.1, 6.88, 13.18, 7.99], { fill: 7 }],
				[[1871, 1], 'line', [10.31, 6.73, 7.26, 7.26], { line: [1.5, 0], mirror: true }],
				[1871, 'line', [3.37, 6.16, 7.26, 7.26], { line: [1.5, 0] }],
				[1861, 'rectangle', [0, 0, 103.83, 21.33], { wrap: 'none' }],
			],
		],
	}],
];
