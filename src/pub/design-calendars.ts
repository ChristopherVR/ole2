/**
 * How calendars are arranged, measured like those of design-layouts in a month of
 * five weeks. Numbers of parts count from the number of the month.
 *
 * @module pub/design-calendars
 */

import type { DesignLayouts } from './design-types.js';

export const CALENDARS: readonly (readonly [number, DesignLayouts])[] = [
	[77, {
		options: [[[20, 31], [22, 1]], [[20, 31], [22, 2]], [[20, 31], [22, 3]], [[22, 1]], [[22, 2]], [[22, 3]], [[22, 4]], [[22, 5]], [[22, 6]], [[22, 7]], [[22, 8]], [[22, 9]], [[22, 10]], [[22, 11]], [[22, 12]], [[22, 13]], [[22, 14]], [[22, 15]], [[22, 16]], [[20, 4], [22, 6]], [[20, 2], [22, 1]], [[20, 3], [22, 1]], [[20, 5], [22, 2]], [[22, 17]], [[22, 18]], [[22, 19]], [[22, 20]], [[22, 21]], [[22, 22]], [[22, 23]], [[22, 24]], [[22, 25]], [[22, 26]], [[22, 27]], [[22, 28]], [[22, 29]], [[22, 30]], [[22, 31]], [[22, 33]], [[22, 34]], [[22, 35]], [[22, 36]], [[22, 37]], [[22, 38]], [[22, 39]], [[22, 40]], [[22, 41]], [[22, 42]]],
		sizes: [[525.6, 306.78], [525.6, 309.6], [525.6, 309.6], [525.6, 309.43], [525.6, 309.6], [525.6, 304.51], [525.6, 309.82], [525.6, 313.17], [525.6, 307.7], [525.6, 310.7], [533.25, 310.07], [525.6, 309.6], [525.6, 309.6], [525.6, 309.6], [525.79, 308.25], [525.3, 309.6], [525.6, 309.49], [525.6, 308.38], [525.6, 309.6], [525.6, 309.6], [525.6, 310.48], [525.6, 309.6], [525.6, 309.6], [525.6, 309.6], [525.6, 308.93], [486, 309.6], [525.6, 308.93], [496.29, 309.6], [525.6, 309.6], [432, 309.6], [517.66, 309.6], [525.6, 308.93], [525.6, 308.93], [525.6, 309.6], [496.8, 309.6], [525.6, 308.93], [525.6, 309.6], [525.6, 303.3], [525.6, 308.93], [525.6, 312.79], [525.6, 309.6], [525.6, 308.93], [525.6, 309.6], [525.6, 310.73], [525.6, 310.75], [524.57, 305.7], [525.09, 308.93], [525.6, 298.8]],
		white: 'all',
		designs: [
			[
				[1062, 'text', [0, 0, 525.6, 48.42], { text: { sample: '', font: { fontName: 'Arial Black', fontSizePoints: 43.3 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 48.42, 525.6, 258.36], { table: { columns: [75.08], rows: [38.91, 43.89], first: { fill: 0, font: { fontName: 'Arial Black', fontSizePoints: 18, color: { scheme: 7 } }, align: 'center' }, body: [{ fill: 7, font: { fontName: 'Arial', fontSizePoints: 22 }, align: 'right' }], lines: { left: [0.25, 0], right: [0.25, 0], bottom: [0.25, 0] } } }],
			],
			[
				[1062, 'text', [0, 0, 525.6, 51.2], { text: { sample: '', font: { fontName: 'Georgia', fontSizePoints: 45.4, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 51.19, 525.6, 258.4], { table: { columns: [75.08], rows: [36.84, 44.31], first: { fill: 7, font: { fontName: 'Georgia', fontSizePoints: 18, bold: true }, align: 'center' }, body: [{ fill: 7, font: { fontName: 'Georgia', fontSizePoints: 20 }, align: 'center' }], lines: { left: [0.25, 0], leftFirst: null, right: [0.25, 0], rightFirst: null, bottom: [0.25, 0], underFirst: [4, 0], across: [0.25, 0], down: [0.25, 0], downFirst: null } } }],
			],
			[
				[1063, 'table', [0, 46.8, 525.6, 262.8], { table: { columns: [75.08], rows: [41.1, 44.34], first: { fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 18, bold: true }, align: 'center' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 24 }, align: 'right' }], lines: { bottom: [2, 0], across: [0.25, 0] } } }],
				[1256, 'rectangle', [0, 0, 525.6, 46.8], { fill: 0, line: [1, 0] }],
				[1062, 'text', [0, 5.85, 525.6, 40.95], { text: { sample: '', font: { fontName: 'Copperplate Gothic Bold', fontSizePoints: 34.8, bold: true, trackingPercent: 125, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[1063, 'table', [0, 53.38, 525.6, 256.05], { table: { columns: [75.08], rows: [27.66, 45.68], first: { fill: 1, font: { fontName: 'Franklin Gothic Book', fontSizePoints: 16.5, color: { scheme: 7 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Garamond', fontSizePoints: 19, italic: true } }], lines: { bottom: [0.25, 1], underFirst: null, across: [0.25, 1] } } }],
				[1062, 'text', [0, 0.67, 525.6, 52.7], { text: { sample: '', font: { fontName: 'Garamond', fontSizePoints: 44.1, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[360, 'line', [0, 0, 525.6, 0], { line: [0.25, 1] }],
			],
			[
				[1445, 'picture', [2.15, 0, 248.61, 85.05], { picture: { file: 'WB01842_.GIF', recolor: 2 } }],
				[1063, 'table', [0, 90.3, 525.6, 219.3], { table: { columns: [75.08], rows: [30.49, 37.76], first: { fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 18 } }, body: [{ fill: 7, font: { fontName: 'Arial Black', fontSizePoints: 16.5 } }], lines: { left: [0.25, 1], leftFirst: [1, 0], top: [1, 0], right: [0.25, 1], rightFirst: [1, 0], bottom: [0.25, 1], underFirst: [1, 0], across: [0.25, 1], down: [0.25, 1], downFirst: null } } }],
				[365, 'ellipse', [47.93, 22.8, 334.12, 32.63], { fill: 1 }],
				[1062, 'text', [70.43, 22.8, 289.12, 30], { text: { sample: '', font: { fontName: 'Arial Black', fontSizePoints: 26.1, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[367, 'rectangle', [0, 0, 165, 39.19], { fill: 1 }],
				[368, 'rectangle', [273.51, 35.35, 186.36, 92.57], { fill: 4 }],
				[369, 'rectangle', [16.26, 7.61, 257.25, 68.07], { fill: 2 }],
				[372, 'rectangle', [6.3, 14.66, 429, 50.14], { line: [4, 0], wrap: 'none' }],
				[1062, 'text', [16.74, 14.66, 413.24, 44.89], { text: { sample: '', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 36.9 }, paragraph: { tabs: [{ positionPoints: 117, alignment: 'left', leader: 'none' }] }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[1063, 'table', [0, 85.37, 525.6, 219.14], { table: { columns: [75.08], rows: [21.78, 39.47], weeks: [39.91, 39.91, 39.91, 39.91, 37.73], first: { fill: 7, font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 17 }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Rockwell Condensed', fontSizePoints: 20 }, align: 'right', anchor: 'middle' }], lines: { left: [1, 0], top: [2, 0], right: [1, 0], bottom: [0.25, 0], across: [1, 0], down: [0.25, 0], downFirst: null } } }],
			],
			[
				[1063, 'table', [0, 86.96, 525.6, 222.86], { table: { columns: [75.08], rows: [30.61, 38.45], first: { fill: 1, font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 18, color: { scheme: 7 } } }, body: [{ fill: 7, font: { fontName: 'Calisto MT', fontSizePoints: 19 } }], lines: { bottom: [0.25, 0], underFirst: null, across: [0.25, 0] } } }],
				[1062, 'text', [0, 0, 525.6, 60.87], { text: { sample: '', font: { fontName: 'French Script MT', fontSizePoints: 50.5 }, margins: [2.85, 0, 2.85, 0] } }],
				[375, 'line', [0, 66.43, 525.6, 0], { line: [0.25, 1] }],
			],
			[
				[1063, 'table', [14.38, 73.05, 511.22, 240.12], { table: { columns: [73.03], rows: [32.28, 41.57], weeks: [41.6, 41.5, 41.6, 41.55, 41.6], first: { fill: 0, font: { fontName: 'Eras Bold ITC', fontSizePoints: 16, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Perpetua', fontSizePoints: 18 }, align: 'right' }], lines: { left: [0.25, 0], top: [0.25, 0], right: [0.25, 0], bottom: [0.25, 0], across: [0.25, 0], down: [0.25, 0], downFirst: [1, 7] } } }],
				[351, 'group', [0, 4.55, 95.47, 56.96], { wizard: [58], parts: [
					[1, 'rectangle', [0, 4.55, 95.47, 56.96], { wrap: 'none' }],
					[556, 'rectangle', [38.07, 28.48, 57.4, 33.03], { gradient: [225, [0, 2], [1, 7]] }],
					[557, 'rectangle', [19.51, 4.55, 45.44, 24.77], { gradient: [135, [0, 3], [1, 7]] }],
					[555, 'rectangle', [0, 26.08, 38.27, 22.02], { gradient: [135, [1, 1], [0, 7]] }],
				] }],
				[378, 'line', [71.35, 0, 0, 64.9], { line: [5, 0] }],
				[1812, 'line', [0, 52.11, 525.6, 0], { line: [2, 0] }],
				[1062, 'text', [81.31, 3.3, 444.29, 46.2], { text: { sample: '', font: { fontName: 'Perpetua Titling MT', fontSizePoints: 37.3, trackingPercent: 125 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
			],
			[
				[1063, 'table', [0, 56.9, 525.6, 250.8], { table: { columns: [75.09], rows: [26.92, 44.78], first: { fill: 7, font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 16 } }, body: [{ fill: 7, font: { fontName: 'Franklin Gothic Book', fontSizePoints: 18 } }], lines: { across: [0.25, 0] } } }],
				[1062, 'text', [0, 2.15, 525.6, 44.25], { text: { sample: '', font: { fontName: 'Rockwell Condensed', fontSizePoints: 36.7 }, margins: [2.85, 0, 2.85, 0] } }],
				[719, 'line', [0, 0, 525.6, 0], { line: [4, 1] }],
			],
			[
				[385, 'rectangle', [0, 0, 525.6, 78.3], { fill: 1 }],
				[1063, 'table', [0, 52.65, 525.6, 258.05], { table: { columns: [75.08], rows: [27.51, 46.11], first: { fill: 1, font: { fontName: 'Garamond', fontSizePoints: 16, bold: true, smallCaps: true, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Garamond', fontSizePoints: 18 }, align: 'center' }], lines: { underFirst: null, across: [3, 2] } } }],
				[1062, 'text', [5.59, 0, 513.31, 47.36], { text: { sample: '', font: { fontName: 'Garamond', fontSizePoints: 40.3, bold: true, italic: true, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[390, 'roundedRectangle', [0, 0, 533.25, 33.75], { fill: 1, adjust: [10_623] }],
				[1062, 'text', [12, 0.75, 500.25, 32.25], { text: { sample: '', font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 26, color: { scheme: 7 } }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[1063, 'table', [12, 41.63, 510.87, 268.45], { table: { columns: [72.98], rows: [30.81, 47.53], first: { fill: 7, font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 17, bold: true, allCaps: true, trackingPercent: 125 } }, body: [{ fill: 7, font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 18 } }], lines: { across: [1, 1], down: [1, 2] } } }],
			],
			[
				[1063, 'table', [0, 43.8, 525.6, 265.8], { table: { columns: [75.08], rows: [34.34, 46.29], first: { fill: 7, font: { fontName: 'Arial Black', fontSizePoints: 16 } }, body: [{ fill: 7, font: { fontName: 'Eras Medium ITC', fontSizePoints: 18 } }], lines: { across: [1, 3] } } }],
				[396, 'triangle', [3.66, 10.14, 13.23, 20.55], { turn: 90, gradient: [90, [1, 3], [0, 7]] }],
				[1062, 'text', [28.8, 0, 496.8, 43.8], { text: { sample: '', font: { fontName: 'Eras Medium ITC', fontSizePoints: 36.8, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[1062, 'text', [0, 0, 525.6, 39.3], { text: { sample: '', font: { fontName: 'Gill Sans Ultra Bold', fontSizePoints: 30.3, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 39.3, 525.6, 270.3], { table: { columns: [75.08], rows: [36.03, 46.85], first: { fill: 7, font: { fontName: 'Gill Sans Ultra Bold', fontSizePoints: 16 }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Comic Sans MS', fontSizePoints: 16, bold: true } }], lines: { left: [0.25, 0], leftFirst: [2.5, 0], top: [2.5, 0], right: [0.25, 0], rightFirst: [2.5, 0], bottom: [0.25, 0], underFirst: [2.5, 0], across: [0.25, 0], down: [0.25, 0], downFirst: null } } }],
			],
			[
				[1933, 'rectangle', [0, 0, 525.6, 309.6], { fill: 2 }],
				[1063, 'table', [13.5, 56.58, 498.6, 239.52], { table: { columns: [71.23], rows: [25.87, 42.73], first: { font: { fontName: 'Arial', fontSizePoints: 14, bold: true }, align: 'center' }, body: [{ fill: 7, font: { fontName: 'Century Schoolbook', fontSizePoints: 18, italic: true } }], lines: { underFirst: null, across: [2, 2], down: [2, 2], downFirst: null } } }],
				[1062, 'text', [13.5, 16.42, 498.6, 36.16], { text: { sample: '', font: { fontName: 'Century Schoolbook', fontSizePoints: 28.7, italic: true }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[1905, 'rectangle', [0.19, 23.25, 525.6, 285], { line: [0.25, 1] }],
				[1063, 'table', [0, 45.09, 525.41, 263.16], { table: { columns: [75.06, 75.06, 75.06, 74.83, 74.97, 75.16, 75.27], rows: [32.73, 46.09], first: { fill: 7, font: { fontName: 'Goudy Old Style', fontSizePoints: 17 }, anchor: 'bottom' }, body: [{ fill: 7, font: { fontName: 'Goudy Old Style', fontSizePoints: 17, italic: true } }], firstDays: { italic: false }, lines: { left: [0.25, 1], right: [0.25, 1], bottom: [0.25, 1], across: [0.25, 1] } } }],
				[1899, 'rectangle', [72.16, 0, 382.48, 45.16], { fill: 7, art: ['Basic...Wide Inline', 4, 1] }],
				[1062, 'text', [80.45, 8.3, 365.91, 28.57], { text: { sample: '', font: { fontName: 'Goudy Old Style', fontSizePoints: 22.8, smallCaps: true, trackingPercent: 105, color: { scheme: 1 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[1891, 'rectangle', [0, 0, 525.3, 309.6], { fill: 3, line: [0.25, 0] }],
				[1062, 'text', [10.73, 10.8, 504.15, 29.62], { text: { sample: '', font: { fontName: 'Gill Sans MT', fontSizePoints: 24.4, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 53.1, 525.3, 256.5], { table: { columns: [75.04], rows: [30.47, 45.21], weeks: [45.6, 45.01, 45.21, 44.99, 45.21], first: { fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 16.5, bold: true }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 22.5, bold: true }, align: 'center' }], lines: { left: [0.25, 0], top: [0.25, 0], right: [0.25, 0], bottom: [0.25, 0], across: [0.25, 0] } } }],
			],
			[
				[1923, 'rectangle', [0, 0, 525.6, 309.49], { fill: 7, line: [0.25, 1] }],
				[1063, 'table', [0, 46.05, 525.6, 263.44], { table: { columns: [75.08], rows: [33.18, 46.05], first: { fill: 1, font: { fontName: 'Tw Cen MT Condensed Extra Bold', fontSizePoints: 23, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 18, italic: true } }], lines: { left: [0.25, 1], top: [0.25, 1], right: [0.25, 1], bottom: [0.25, 1], across: [0.25, 1], down: [0.25, 1], downFirst: null } } }],
				[1062, 'text', [10.39, 4.05, 504.82, 36.15], { text: { sample: '', font: { fontName: 'Tw Cen MT Condensed', fontSizePoints: 32.4 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[1063, 'table', [0, 44.84, 525.6, 263.55], { table: { columns: [75.08], rows: [34.77, 45.76], first: { fill: 2, font: { fontName: 'Times New Roman', fontSizePoints: 16, italic: true, trackingPercent: 130 }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 20 } }], firstDays: { trackingPercent: 130 }, lines: { bottom: [1, 1], underFirst: null, across: [1, 1], downFirst: [1.5, 7] } } }],
				[1062, 'text', [0, 4.18, 525.6, 30.26], { text: { sample: '', font: { fontName: 'Times New Roman', fontSizePoints: 28.1, bold: true, trackingPercent: 140 }, margins: [2.85, 0, 2.85, 0] } }],
				[1943, 'line', [0, 0, 525.6, 0], { line: [2, 3] }],
			],
			[
				[1918, 'rectangle', [0, 0, 525.6, 47.85], { fill: 2 }],
				[1062, 'text', [10.7, 6.3, 504.21, 33.26], { text: { sample: '', font: { fontName: 'Times New Roman', fontSizePoints: 30.6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 47.85, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Tw Cen MT', fontSizePoints: 18, bold: true }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 18, italic: true } }], lines: { top: [1, 3], bottom: [1, 1], underFirst: [1, 3], across: [1, 1] } } }],
			],
			[
				[424, 'rectangle', [0, 0, 525.49, 47.76], { fill: 1 }],
				[1063, 'table', [0, 52.99, 525.6, 256.61], { table: { columns: [75.2, 74.95, 74.93, 74.93, 75.2], rows: [26.42, 46.04], weeks: [45.91, 45.91, 46.13, 46.13, 46.13], first: { fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 15, allCaps: true, trackingPercent: 105 }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 16.5 } }], firstDays: { trackingPercent: 105 }, lines: { left: [1, 1], top: [1, 1], right: [1, 1], bottom: [1, 1], across: [1, 1], down: [1, 1] } } }],
				[1062, 'text', [0, 0, 525.49, 43.43], { text: { sample: '', font: { fontName: 'Times New Roman', fontSizePoints: 40, trackingPercent: 105, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[1063, 'table', [0, 47.74, 525.6, 262.74], { table: { columns: [75.3, 75.05, 75.21, 75.02, 74.6, 75.21], rows: [28.61, 46.83], weeks: [46.17, 46.86, 47.03, 46.97, 47.11], first: { fill: 0, font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 16, bold: true, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 16, bold: true } }], lines: { bottom: [0.25, 0], underFirst: null, across: [0.25, 0], down: [0.25, 0], downFirst: [1, 7] } } }],
				[1062, 'text', [0, 0, 525.6, 34.99], { text: { sample: '', font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 28.5, bold: true }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[1063, 'table', [0, 35.55, 525.6, 274.05], { table: { columns: [75.08], rows: [34.28, 47.95], weeks: [47.33, 48.22, 48.22, 48, 48], first: { fill: 2, font: { fontName: 'Gill Sans MT Condensed', fontSizePoints: 23 }, align: 'center' }, body: [{ fill: 7, font: { fontName: 'Gill Sans Ultra Bold', fontSizePoints: 18, color: { scheme: 1 } } }], lines: { bottom: [2, 3], underFirst: null, across: [2, 3] } } }],
				[1062, 'text', [0, 0, 525.6, 32.55], { text: { sample: '', font: { fontName: 'Gill Sans Ultra Bold', fontSizePoints: 24.5, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[1063, 'table', [0, 47.92, 525.6, 261.68], { table: { columns: [75.59, 74.96, 75.12, 74.94, 74.94, 74.75, 75.31], rows: [28.27, 46.68], first: { fill: 7, font: { fontName: 'Tw Cen MT', fontSizePoints: 18, bold: true }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Goudy Old Style', fontSizePoints: 19.5, italic: true } }], lines: { left: [1, 1], leftFirst: null, top: [1, 1], right: [1, 1], rightFirst: null, bottom: [1, 1], across: [1, 1], down: [1, 1], downFirst: null } } }],
				[1062, 'text', [0, 0, 525.6, 37.8], { text: { sample: '', font: { fontName: 'Goudy Old Style', fontSizePoints: 29.7, bold: true }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[2427, 'roundedRectangle', [0, 0, 525.6, 309.6], { line: [2, 2], adjust: [2160], wrap: 'none' }],
				[1062, 'text', [28.8, 10.8, 460.29, 34.71], { fill: 7, text: { sample: '', font: { fontName: 'Rockwell', fontSizePoints: 28.4, bold: true, allCaps: true, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [28.8, 56.44, 459, 234], { table: { columns: [65.57], rows: [30.03, 40.79], weeks: [40.99, 40.79, 40.79, 40.79, 40.6], first: { fill: 7, font: { fontName: 'Rockwell', fontSizePoints: 13, bold: true, color: { scheme: 1 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Rockwell', fontSizePoints: 13, bold: true, color: { scheme: 1 } } }], lines: { left: [1, 2], right: [1, 2], down: [1, 2] } } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 44.84], { fill: 7, text: { sample: '', font: { fontName: 'Goudy Old Style', fontSizePoints: 35.9, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 14, color: { scheme: 1 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Goudy Old Style', fontSizePoints: 14 } }], lines: { left: [1, 1], top: [1, 1], right: [1, 1], bottom: [1, 1], underFirst: [1, 1], across: [1, 2], down: [1, 2], downFirst: null } } }],
			],
			[
				[2436, 'roundedRectangle', [0, 0, 486, 309.6], { line: [2, 2], adjust: [2160], wrap: 'none' }],
				[1062, 'text', [27, 11.55, 441, 33.96], { fill: 7, text: { sample: '', font: { fontName: 'Arial Black', fontSizePoints: 30.2, allCaps: true, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [27, 47.85, 441, 255.45], { table: { columns: [63], rows: [32.79, 44.53], weeks: [44.75, 44.53, 44.53, 44.53, 44.32], first: { fill: 7, font: { fontName: 'Arial Black', fontSizePoints: 10, color: { scheme: 1 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Arial', fontSizePoints: 10 } }], lines: { across: [0.25, 0] } } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 41.63], { fill: 7, text: { sample: '', font: { fontName: 'Calisto MT', fontSizePoints: 34.2 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Calisto MT', fontSizePoints: 14, bold: true, color: { scheme: 1 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 18, color: { scheme: 1 } } }], lines: { top: [1, 1], bottom: [2, 1], across: [1, 2] } } }],
			],
			[
				[1062, 'text', [0, 0, 496.29, 45.51], { fill: 7, text: { sample: '', font: { fontName: 'Perpetua', fontSizePoints: 37.7, trackingPercent: 112.5, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 47.85, 468, 261.75], { table: { columns: [66.86], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Perpetua Titling MT', fontSizePoints: 14, allCaps: true, trackingPercent: 112.5, color: { scheme: 1 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Perpetua', fontSizePoints: 14 } }], firstDays: { trackingPercent: 112.5 }, lines: { top: [0.25, 2], bottom: [0.25, 2], across: [0.25, 0] } } }],
			],
			[
				[1063, 'table', [0, 47.85, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 1, font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 14, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Times New Roman', fontSizePoints: 14, color: { scheme: 1 } } }], lines: { left: [0.25, 0], top: [0.25, 0], right: [0.25, 0], bottom: [0.25, 0], across: [0.25, 0], down: [0.25, 0] } } }],
				[2499, 'rectangle', [0, 0, 148.5, 38.44], { gradient: [180, [0, [1, 0.2]], [1, 7]] }],
				[1062, 'text', [0, 0.67, 525.09, 37.77], { text: { sample: '', font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 31.5, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			],
			[
				[1062, 'text', [0, 0, 432, 33.3], { fill: 7, text: { sample: '', font: { fontName: 'Gill Sans MT', fontSizePoints: 28, trackingPercent: 125 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 47.85, 432, 261.75], { table: { columns: [61.71], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 14, bold: true }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 10 } }], lines: { left: [1, 4], leftFirst: null, right: [1, 4], rightFirst: null, bottom: [1, 4], across: [1, 4], down: [1, 4], downFirst: null } } }],
				[2446, 'line', [0, 37.8, 432, 0], { line: [1, 1] }],
			],
			[
				[1062, 'text', [16.48, 10.8, 477, 22.32], { fill: 7, text: { sample: '', font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 18.1, allCaps: true, trackingPercent: 180 }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[1063, 'table', [106.48, 47.85, 388.8, 261.75], { table: { columns: [55.54], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 1, font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 11, allCaps: true, trackingPercent: 150, color: { scheme: 7 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Franklin Gothic Book', fontSizePoints: 10 } }], lines: { left: [1, 3], leftFirst: [1, 1], top: [1, 1], right: [1, 3], rightFirst: [1, 1], bottom: [1, 3], across: [1, 3], down: [1, 3], downFirst: null } } }],
				[2453, 'group', [0, 0, 9.66, 46.8], { parts: [
					[2454, 'rectangle', [0.01, 0, 9.64, 3.61], { fill: 0 }],
					[2456, 'rectangle', [0.02, 43.17, 9.64, 3.61], { turn: 180, fill: 0 }],
					[2455, 'rectangle', [0, 0.02, 4.15, 46.78], { fill: 0 }],
				] }],
				[2457, 'group', [507.98, 10.8, 9.67, 47.16], { parts: [
					[2458, 'rectangle', [508, 10.8, 9.64, 3.61], { fill: 1 }],
					[2460, 'rectangle', [507.98, 54.35, 9.64, 3.61], { turn: 180, fill: 1 }],
					[2459, 'rectangle', [513.51, 10.82, 4.15, 46.78], { fill: 1 }],
				] }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 37.13], { fill: 7, text: { sample: '', font: { fontName: 'Arial Rounded MT Bold', fontSizePoints: 30.8, bold: true }, align: 'right', margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 1, font: { fontName: 'Arial Rounded MT Bold', fontSizePoints: 10, bold: true, color: { scheme: 7 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 10 } }], lines: { left: [1, 1], top: [1, 1], right: [1, 1], bottom: [1, 1], underFirst: null, across: [1, 4], down: [1, 4], downFirst: null } } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 44.84], { fill: 7, text: { sample: '', font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 38, color: { scheme: 1 } }, align: 'right', margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 14, color: { scheme: 1 } }, align: 'right', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Franklin Gothic Book', fontSizePoints: 20 } }], lines: { right: [1, 2], down: [1, 2] } } }],
			],
			[
				[2474, 'rectangle', [0, 0, 525.6, 309.6], { line: [0.25, 0], wrap: 'none' }],
				[1062, 'text', [28.8, 1.89, 486.61, 31.42], { text: { sample: '', font: { fontName: 'Verdana', fontSizePoints: 27.3, bold: true, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [28.8, 47.85, 486, 251.7], { table: { columns: [69.43], rows: [32.31, 43.88], weeks: [44.09, 43.88, 43.88, 43.88, 43.67], first: { fill: 2, font: { fontName: 'Verdana', fontSizePoints: 13, bold: true }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Garamond', fontSizePoints: 15 } }], lines: { leftFirst: [1, 2], top: [1, 2], rightFirst: [1, 2], across: [1, 2], down: [1, 2], downFirst: [1, 7] } } }],
				[2473, 'line', [28.8, 37.8, 486, 0], { line: [0.25, 0] }],
			],
			[
				[1062, 'text', [0, 6.94, 496.29, 38.57], { fill: 7, text: { sample: '', font: { fontName: 'Bodoni MT Condensed', fontSizePoints: 31.2, bold: true, color: { scheme: 1 } }, margins: [2.85, 0, 2.85, 0] } }],
				[1063, 'table', [0, 55.8, 496.8, 225.64], { table: { columns: [70.97], rows: [28.96, 39.34], weeks: [39.53, 39.34, 39.34, 39.34, 39.15], first: { fill: 7, font: { fontName: 'Tw Cen MT', fontSizePoints: 13, bold: true }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Tw Cen MT', fontSizePoints: 13, bold: true, color: { scheme: 1 } } }], lines: { across: [0.25, 0] } } }],
				[2482, 'line', [0, 0, 496.8, 0], { line: [0.25, 0] }],
				[2483, 'line', [0, 309.6, 496.8, 0], { line: [4, 0] }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 44.84], { fill: 7, text: { sample: '', font: { fontName: 'Copperplate Gothic Bold', fontSizePoints: 38.9, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 2, font: { fontName: 'Copperplate Gothic Bold', fontSizePoints: 10, bold: true }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Goudy Old Style', fontSizePoints: 10 } }], lines: { bottom: [2, 3], underFirst: null, across: [2, 3] } } }],
			],
			[
				[2488, 'rectangle', [0, 0, 525.6, 309.6], { art: ['Basic...Wide Outline', 6, 1], wrap: 'none' }],
				[1062, 'text', [28.8, 11.55, 468, 36], { fill: 7, text: { sample: '', font: { fontName: 'Perpetua Titling MT', fontSizePoints: 29.1, smallCaps: true, trackingPercent: 112.5 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [37.8, 64.8, 450, 216.64], { table: { columns: [64.29], rows: [27.81, 37.77], weeks: [37.95, 37.77, 37.77, 37.77, 37.59], first: { fill: 0, font: { fontName: 'Perpetua', fontSizePoints: 16, bold: true, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Perpetua', fontSizePoints: 15 } }], lines: { left: [0.25, 0], top: [0.25, 0], right: [0.25, 0], bottom: [0.25, 0], across: [0.25, 0], down: [0.25, 0] } } }],
				[2489, 'line', [136.16, 51.94, 252.64, 0], { line: [0.25, 0] }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 31.5], { fill: 7, text: { sample: '', font: { fontName: 'OCR A Extended', fontSizePoints: 29.1 }, align: 'right', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[1063, 'table', [0, 40.5, 525.6, 262.8], { table: { columns: [75.08], rows: [33.73, 45.81], weeks: [46.04, 45.81, 45.81, 45.81, 45.59], first: { fill: 2, font: { fontName: 'OCR A Extended', fontSizePoints: 10 }, anchor: 'middle' }, body: [{ fill: [1, 0.2], font: { fontName: 'Franklin Gothic Book', fontSizePoints: 10 } }], lines: { down: [2, 7] } } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 41.63], { fill: 7, text: { sample: '', font: { fontName: 'Agency FB', fontSizePoints: 28.3, bold: true }, paragraph: { lineSpacing: { lines: 1.14 } }, anchor: 'bottom' } }],
				[1063, 'table', [0, 48.7, 525.6, 260.23], { table: { columns: [75.08], rows: [31.84, 45.68], weeks: [45.9, 45.68, 45.68, 45.68, 45.46], first: { font: { fontName: 'Agency FB', fontSizePoints: 11.9, bold: true }, paragraph: { lineSpacing: { lines: 1.14 } } }, body: [{ fill: 7, font: { fontName: 'Agency FB', fontSizePoints: 11.852 }, paragraph: { lineSpacing: { lines: 1.14 } } }], lines: { top: [4, 1], underFirst: [0.5, 2], across: [0.25, 2] } } }],
			],
			[
				[[2905, 75], 'rectangle', [0, 0, 525.6, 42.8], { fill: 1 }],
				[1062, 'text', [0.53, 0, 524.57, 42.82], { text: { sample: '', font: { fontName: 'Gill Sans MT', fontSizePoints: 30.7, bold: true, allCaps: true, color: { scheme: 7 } }, anchor: 'middle' } }],
				[1063, 'table', [0, 45.3, 521.62, 267.49], { table: { columns: [73.8, 75.09, 75.09, 75.09, 72.39, 75.09], rows: [39.41, 45.62], weeks: [43.15, 46.49, 46.22, 46.22, 46], first: { font: { fontName: 'Gill Sans MT', fontSizePoints: 10, allCaps: true } }, body: [{ font: { fontName: 'Gill Sans MT', fontSizePoints: 10, italic: true } }], lines: { bottom: [1, 1], across: [1, 1] } } }],
			],
			[
				[[2906, 75], 'roundedRectangle', [0, 0, 525.6, 309.6], { line: [2.25, 3], adjust: [1612] }],
				[1063, 'table', [14.87, 53.85, 495.87, 241.98], { table: { columns: [72, 74.69, 71.25, 72.75, 72, 72, 61.18], rows: [32.26, 41.94], weeks: [42.31, 42.11, 41.29, 42.11, 41.9], first: { font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 11, bold: true }, paragraph: { lineSpacing: { lines: 1.1 } } }, body: [{ font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 10, bold: true }, paragraph: { lineSpacing: { lines: 1.1 } } }], lines: { down: [1.25, 2] } } }],
				[1062, 'text', [14.87, 4.66, 495.87, 42.3], { text: { sample: '', font: { fontName: 'Lucida Sans Typewriter', fontSizePoints: 28.8, bold: true, color: { scheme: 1 } }, align: 'center', paragraph: { lineSpacing: { lines: 1.1 }, tabs: [{ positionPoints: 318.575, alignment: 'left', leader: 'none' }] }, anchor: 'middle' } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 41.63], { fill: 7, text: { sample: '', font: { fontName: 'Copperplate Gothic Light', fontSizePoints: 31.1, bold: true, kerningPoints: 0.5, color: { mix: [1, 0.8, 'black'] } }, anchor: 'bottom' } }],
				[1063, 'table', [0, 47.18, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: [1, 0.3], font: { fontName: 'Copperplate Gothic Bold', fontSizePoints: 8 }, anchor: 'middle' }, body: [{ fill: [2, 0.4], font: { fontName: 'Garamond', fontSizePoints: 10 } }], lines: { left: [2, 7], top: [2, 7], right: [2, 7], bottom: [2, 7], underFirst: [1.5, 7], down: [2, 7], downFirst: null } } }],
			],
			[
				[1062, 'text', [0.51, 10.8, 524.57, 31.5], { fill: 7, text: { sample: '', font: { fontName: 'Gill Sans MT', fontSizePoints: 21.2, allCaps: true }, paragraph: { lineSpacing: { lines: 1.29 } }, anchor: 'middle' } }],
				[1063, 'table', [0, 47.85, 525.6, 261.75], { table: { columns: [75.08], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 10, bold: true }, paragraph: { lineSpacing: { lines: 1.29 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Gill Sans MT', fontSizePoints: 10 }, paragraph: { lineSpacing: { lines: 1.29 } } }], lines: { left: [0.5, 3], leftFirst: null, right: [0.5, 3], rightFirst: null, bottom: [1, 2], underFirst: [3.25, 1], across: [0.5, 2], down: [0.5, 3], downFirst: null } } }],
				[[6075, 75], 'line', [0, 0, 525.6, 0], { line: [1, 2] }],
			],
			[
				[1062, 'text', [0.51, 6.3, 524.57, 31.5], { text: { sample: '', font: { fontName: 'Agency FB', fontSizePoints: 21, color: { scheme: 1 } }, paragraph: { lineSpacing: { lines: 1.14 } }, anchor: 'middle' } }],
				[1063, 'table', [0, 48.3, 525.6, 262.43], { table: { columns: [75.55, 73.41, 75.55, 75.55, 75.55, 74.45, 75.55], rows: [33.05, 45.87], weeks: [45.83, 45.61, 45.61, 46.93, 45.39], first: { fill: 7, font: { fontName: 'Agency FB', fontSizePoints: 14, bold: true }, paragraph: { lineSpacing: { lines: 1.14 } }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Agency FB', fontSizePoints: 10 }, paragraph: { lineSpacing: { lines: 1.14 } } }], lines: { bottom: [0.75, 1], across: [0.75, 1], down: [0.5, 2], downFirst: null } } }],
				[[2907, 75], 'rectangle', [0, 0, 525.6, 7.25], { fill: 2 }],
			],
			[
				[39, 'rectangle', [259.29, -217.37, 7.03, 525.6], { turn: 90, mirror: true, fill: 3 }],
				[1062, 'text', [0, 0, 524.57, 41.63], { text: { sample: '', font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 30.2 }, anchor: 'middle' } }],
				[1063, 'table', [0, 48.93, 525.6, 261.82], { table: { columns: [74.78, 75.3, 75.3, 74.32, 75.3], rows: [34.46, 45.47], weeks: [47.52, 45.02, 45.02, 45.02, 44.8], first: { font: { fontName: 'Franklin Gothic Heavy', fontSizePoints: 9 } }, body: [{ font: { fontName: 'Franklin Gothic Book', fontSizePoints: 11 } }], lines: { left: [1, 'CCCCCC'], right: [1, 'CCCCCC'], bottom: [1, 'CCCCCC'], down: [1, 'CCCCCC'] } } }],
			],
			[
				[42, 'rectangle', [34.11, 25.66, 479.97, 271.66], { fill: [1, 0.2] }],
				[1063, 'table', [45.55, 55.76, 479.03, 249.94], { table: { columns: [68.63, 68.4], rows: [24.93, 45], weeks: [47.71, 44.38, 44.38, 44.38, 44.17], first: { font: { fontName: 'Impact', fontSizePoints: 10, kerningPoints: 0.25 } }, body: [{ font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 11 } }], lines: { underFirst: null, across: [0.5, 1] } } }],
				[1062, 'text', [0, 0, 524.57, 42.9], { text: { sample: '', font: { fontName: 'Bodoni MT Condensed', fontSizePoints: 28 }, fit: 'none', anchor: 'middle' } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 41.63], { text: { sample: '', font: { fontName: 'Tw Cen MT Condensed', fontSizePoints: 36.5 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 47.18, 524.32, 261.75], { table: { columns: [73.8, 75.09], rows: [33.6, 45.63], weeks: [45.85, 45.63, 45.63, 45.63, 45.41], first: { fill: [1, 0.5], font: { fontName: 'Tw Cen MT', fontSizePoints: 10, allCaps: true, kerningPoints: 3, color: { scheme: 7 } }, align: 'center', anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Tw Cen MT', fontSizePoints: 10, italic: true, color: { mix: [0, 0.8] } } }], lines: { leftFirst: [0.75, '7F997F'], top: [0.75, '7F997F'], rightFirst: [0.75, '7F997F'], underFirst: null, across: [0.75, 2] } } }],
			],
			[
				[1062, 'text', [0.51, 0, 524.57, 31.5], { fill: 7, text: { sample: '', font: { fontName: 'Courier New', fontSizePoints: 27.1, bold: true, allCaps: true, kerningPoints: 4 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
				[1063, 'table', [0, 37.05, 525.6, 261.75], { table: { columns: [75.08], rows: [35.5, 45.25], weeks: [45.47, 45.25, 45.25, 45.25, 45.03], first: { fill: [2, 0.5], font: { fontName: 'Courier New', fontSizePoints: 11, bold: true, allCaps: true, kerningPoints: 2.5 }, anchor: 'middle' }, body: [{ fill: 7, font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 10, kerningPoints: 0.5, color: { scheme: 1 } } }], lines: { left: [0.75, 2], top: [0.75, 2], right: [0.75, 2], bottom: [0.75, 2], down: [0.75, 2] } } }],
			],
		],
	}],
];
