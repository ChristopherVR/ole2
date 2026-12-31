/**
 * How advertisements of the Design Gallery are arranged, measured like those of
 * design-layouts. Pictures are named, not here.
 *
 * @module pub/design-ads
 */

import type { DesignLayouts } from './design-types.js';

export const ADS: readonly (readonly [number, DesignLayouts])[] = [
	[68, {
		options: [[[20, 10], [22, 1]], [[20, 10], [22, 2]], [[20, 10], [22, 3]], [[20, 10], [22, 4]], [[20, 10], [22, 5]], [[20, 10], [22, 6]]],
		sizes: [[144, 144], [144, 144], [144, 144], [144, 144], [144, 144], [144, 144]],
		white: 'all',
		designs: [
			[
				[702, 'rectangle', [0, 0, 144, 144], { fill: 7, sides: [[7.5, 0], [1, 0], [1, 0], [1, 0]] }],
				[114, 'text', [11.25, 128.25, 60.75, 8.55], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 7.5 }, margins: [2.85, 0, 2.85, 0] } }],
				[[7, 2], 'text', [11.25, 106.84, 60.75, 21.42], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 8.5 }, margins: [2.85, 0, 2.85, 0] } }],
				[5, 'design', [82.8, 109.55, 54, 27.25], { design: [4, 1] }],
				[685, 'text', [72, 7.2, 64.8, 57.49], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 6.2 }, margins: [2.85, 0, 2.85, 0] } }],
				[488, 'text', [11.25, 80.72, 60.75, 26.12], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 6.2, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[1835, 'text', [72, 64.69, 64.8, 42.15], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 7.9, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[1833, 'picture', [11.25, 7.21, 51.6, 71.45], { fill: 7, picture: { file: 'TR00095_.WMF', recolor: 0, example: true } }],
			],
			[
				[[702, 1], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
				[114, 'text', [82.8, 128.25, 54, 8.55], { text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 6.8 }, margins: [2.85, 0, 2.85, 0] } }],
				[[7, 2], 'text', [7.2, 87.38, 71.55, 12.56], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Franklin Gothic Medium', fontSizePoints: 6.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'middle' } }],
				[685, 'text', [7.2, 31.5, 71.55, 55.88], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 6 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[488, 'text', [7.2, 114.75, 71.55, 22.05], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[1835, 'text', [7.2, 99.94, 71.55, 14.81], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[5, 'design', [82.8, 96.8, 54, 27.25], { design: [4, 1] }],
				[688, 'text', [7.2, 7.2, 129.6, 21.68], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Gloucester MT Extra Condensed', fontSizePoints: 18 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'bottom' } }],
				[1837, 'text', [82.8, 31.5, 54, 51.19], { fill: 7, text: { sample: 'Items\rFirst item\rSecond item', font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 6 }, rest: { font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 6 }, paragraph: { firstLineIndentPoints: -5.76, leftIndentPoints: 5.76, list: { bulletSizePoints: 5.5, style: 'bullet', bullet: '·', bulletFontName: 'Symbol', indentPoints: 5.76 } } }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[881, 'line', [7.2, 30.5, 129.6, 0], { line: [0.25, 0] }],
				[[881, 1], 'line', [7.2, 87.38, 129.6, 0], { line: [0.25, 0] }],
			],
			[
				[[702, 2], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
				[114, 'text', [7.2, 113.32, 71.55, 10.8], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Arial Narrow', fontSizePoints: 6 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[[7, 2], 'text', [7.2, 124.13, 71.55, 12.68], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Arial Narrow', fontSizePoints: 6 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[[1833, 1], 'picture', [94.5, 81.74, 29.58, 19.86], { picture: { file: 'PH02746U.BMP', recolor: 0, example: true } }],
				[5, 'design', [85.5, 109.55, 51.3, 27.25], { design: [4, 1] }],
				[685, 'text', [48, 7.2, 88.8, 48.3], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Arial Narrow', fontSizePoints: 6.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'bottom' } }],
				[488, 'text', [7.2, 93.82, 71.55, 19.5], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Arial Narrow', fontSizePoints: 5.5 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[1835, 'text', [7.2, 74.7, 71.55, 19.13], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial Narrow', fontSizePoints: 5.5 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[[8123, 4], 'group', [7.2, 57.38, 129.6, 15], { parts: [
					[882, 'rectangle', [7.2, 57.38, 129.6, 15], { fill: 0 }],
					[688, 'text', [9.04, 57.38, 125.93, 15], { text: { sample: 'Headline', font: { fontName: 'Arial Black', fontSizePoints: 7.5, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'middle' } }],
				] }],
				[1833, 'picture', [7.2, 22.56, 36.3, 24.37], { picture: { file: 'PH01035U.BMP', recolor: 0, example: true } }],
			],
			[
				[[702, 3], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
				[688, 'text', [65.25, 4.5, 74.25, 27], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Impact', fontSizePoints: 11.1 }, align: 'right', paragraph: { tabs: [{ positionPoints: 54, alignment: 'left', leader: 'none' }, { positionPoints: 90, alignment: 'left', leader: 'none' }] }, margins: [2.85, 0, 2.85, 0] } }],
				[5, 'design', [82.8, 109.55, 54, 27.25], { design: [4, 1] }],
				[685, 'text', [65.25, 31.5, 74.25, 53.16], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 5.6 }, margins: [2.85, 0, 2.85, 0] } }],
				[488, 'text', [4.5, 106.03, 56.25, 23.67], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 5.7 }, margins: [2.85, 0, 2.85, 0] } }],
				[1835, 'text', [65.25, 84.66, 74.25, 23.68], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 7.3 }, margins: [2.85, 0, 2.85, 0] } }],
				[709, 'group', [0, 0, 68.79, 40.82], { wizard: [61, [1, 35]], parts: [
					[1, 'rectangle', [0, 0, 68.79, 40.82], { fill: 'FFFFFF', wrap: 'none' }],
					[2789, 'rightTriangle', [0, 0, 68.79, 39.31], { flip: true, fill: 0 }],
					[[2789, 1], 'star16', [1.29, 1.86, 62.41, 38.96], { fill: 7, line: [1, 0] }],
					[707, 'text', [14.02, 10.35, 36.95, 22.22], { text: { sample: 'Free', font: { fontName: 'Impact', fontSizePoints: 8.3 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				] }],
				[1833, 'picture', [101.25, 55.24, 34.55, 22.22], { picture: { file: 'IN00046_.WMF', recolor: 0, example: true } }],
				[1837, 'text', [4.5, 42.75, 56.25, 41.91], { fill: 7, text: { sample: 'Items\rFirst item\rSecond item', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 2.5 }, rest: { font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 2.5 }, paragraph: { firstLineIndentPoints: -5, leftIndentPoints: 5, list: { bulletSizePoints: 0, style: 'bullet', bullet: '·', bulletFontName: 'Symbol', indentPoints: 5 } } }, margins: [2.85, 0, 2.85, 0] } }],
				[114, 'text', [4.5, 129.7, 56.25, 9.8], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 7.2 }, margins: [2.85, 0, 2.85, 0] } }],
				[[7, 2], 'text', [4.5, 84.66, 56.25, 21.38], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 8.5 }, margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[[702, 4], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
				[488, 'text', [62.63, 65.3, 74.18, 22.13], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Arial', fontSizePoints: 6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[1835, 'text', [62.63, 43.18, 74.18, 22.13], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial', fontSizePoints: 6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[883, 'text', [62.63, 87.43, 74.18, 22.13], { fill: 7, text: { sample: 'Describe your offer.', font: { fontName: 'Arial', fontSizePoints: 5.6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
				[709, 'group', [7.2, 43.18, 56.11, 35.57], { wizard: [61], parts: [
					[1, 'rectangle', [7.2, 43.18, 56.11, 35.57], { fill: 'FFFFFF', wrap: 'none' }],
					[2789, 'star24', [7.2, 43.18, 56.11, 35.57], { fill: 0, adjust: [1200] }],
					[707, 'text', [13.1, 52.33, 44.32, 17.28], { text: { sample: 'Free', font: { fontName: 'Gloucester MT Extra Condensed', fontSizePoints: 13.8, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				] }],
				[5, 'design', [82.8, 109.55, 54, 27.25], { design: [4, 1] }],
				[[8123, 8], 'group', [4.88, 130.33, 70.14, 6.47], { parts: [
					[716, 'text', [4.88, 130.33, 35.44, 6.47], { fill: 7, text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4.1 }, margins: [2.85, 0, 2.85, 0] } }],
					[717, 'text', [40.31, 130.33, 34.7, 6.47], { fill: 7, text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 5.9 }, margins: [2.85, 0, 2.85, 0] } }],
				] }],
				[[8123, 9], 'group', [0, 0, 144, 34.88], { parts: [
					[884, 'rectangle', [0, 0, 144, 34.88], { fill: 0 }],
					[688, 'text', [7.2, 1.93, 129.6, 14.55], { text: { sample: 'Headline', font: { fontName: 'Impact', fontSizePoints: 10.7, trackingPercent: 112.5, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
					[885, 'line', [7.53, 19.14, 129.6, 0], { line: [1, 7] }],
					[[7, 2], 'text', [7.2, 21.76, 128.93, 10.74], { text: { sample: 'Organization Name', font: { fontName: 'Arial', fontSizePoints: 8.9, bold: true, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
				] }],
				[114, 'text', [4.88, 121.78, 70.14, 8.55], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Arial Black', fontSizePoints: 6.6 }, paragraph: { tabs: [{ positionPoints: 31.5, alignment: 'left', leader: 'none' }] }, margins: [2.85, 0, 2.85, 0] } }],
			],
			[
				[[702, 5], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [4, 0] }],
				[114, 'text', [73.86, 6, 62.94, 15.68], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell Condensed', fontSizePoints: 6, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[[7, 2], 'text', [7.2, 6, 61.65, 15.68], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Rockwell Condensed', fontSizePoints: 6, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[5, 'design', [90, 62.7, 46.8, 27.25], { design: [4, 1] }],
				[1835, 'text', [7.2, 57.38, 77.93, 19.13], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial Narrow', fontSizePoints: 6 }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
				[[8123, 10], 'group', [7.2, 24.88, 129.6, 28.88], { parts: [
					[886, 'line', [7.2, 24.88, 129.6, 0], { line: [4, 0] }],
					[[886, 1], 'line', [7.2, 53.75, 129.6, 0], { line: [4, 0] }],
					[688, 'text', [8.1, 26.88, 127.8, 24.88], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 9.5 }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'middle' } }],
				] }],
				[880, 'group', [7.2, 98.63, 129.6, 38.17], { wizard: [65], parts: [
					[1, 'rectangle', [7.2, 98.63, 129.6, 38.17], { fill: 'FFFFFF', wrap: 'none' }],
					[701, 'text', [9, 98.63, 126, 12.08], { text: { sample: 'Mail this for more information.', font: { fontName: 'Arial Narrow', fontSizePoints: 5.3 }, align: 'center', margins: [0, 0, 0, 0], anchor: 'middle' } }],
					[699, 'text', [9, 110.7, 41.81, 5.54], { text: { sample: 'Name', font: { fontName: 'Arial Narrow', fontSizePoints: 4.7, allCaps: true }, margins: [0, 0, 0, 0] } }],
					[700, 'text', [9, 118.88, 42.38, 5.92], { text: { sample: 'Address', font: { fontName: 'Arial Narrow', fontSizePoints: 4.9, allCaps: true }, margins: [0, 0, 0, 0] } }],
					[698, 'line', [9, 116.24, 126, 0], { line: [0.25, 0] }],
					[[698, 1], 'line', [9, 124.79, 126, 0], { line: [0.25, 0] }],
					[[698, 2], 'line', [9, 133.11, 126, 0], { line: [0.25, 0] }],
					[697, 'rectangle', [7.2, 98.63, 129.6, 38.17], { line: [0.25, 0], wrap: 'none' }],
				] }],
				[1394, 'text', [7.2, 76.5, 77.93, 19.47], { fill: 7, text: { sample: 'Mail to: Your address', boldStart: 'Mail to: ', font: { fontName: 'Arial Narrow', fontSizePoints: 7.6 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
			],
		],
	}],
];
