/**
 * Designs with another choice than the ones they start with, by wizard: coupons with a
 * picture, with and without a border, and advertisements without a logo. Measured in
 * flyers and advertisements that Publisher made with these choices.
 *
 * @module pub/design-choices
 */

import type { DesignVariant } from './design-types.js';

export const CHOICES: ReadonlyMap<number, readonly DesignVariant[]> = new Map<number, readonly DesignVariant[]>([
	[60, [
		{ design: 1, options: [[24, 1], [902, 4]], size: [359.25, 144], rows: [
			[620, 'rectangle', [0, 0, 359.25, 144], { fill: 7, art: ['Basic...Black Dashes', 4] }],
			[716, 'text', [232.1, 123, 59.99, 8.07], { fill: 7, text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4 }, align: 'right', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], fit: 'shrink', anchor: 'bottom' } }],
			[717, 'text', [292.08, 123, 38.09, 8.07], { fill: 7, text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 4 }, paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], fit: 'shrink', anchor: 'bottom' } }],
			[1833, 'picture', [247.9, 41.29, 66.46, 58.69], { picture: { file: 'BS00441_.WMF', example: true } }],
			[616, 'text', [29.09, 42.96, 188.17, 46.75], { fill: 7, text: { sample: '00% OFF', font: { fontName: 'Impact', fontSizePoints: 42.9, kerningPoints: -1 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			[615, 'text', [29.09, 16.75, 188.17, 26.21], { fill: 7, text: { sample: 'Name of Item or Service', font: { fontName: 'Rockwell Condensed', fontSizePoints: 18.4, bold: true }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
			[488, 'text', [29.09, 100.97, 188.17, 12.64], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Rockwell', fontSizePoints: 7.5 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
			[[7, 2], 'text', [29.09, 89.71, 188.17, 11.26], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 9.3, allCaps: true, trackingPercent: 112.5 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
			[114, 'text', [29.09, 113.62, 188.17, 9.39], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell', fontSizePoints: 7.5 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
		] },
		{ design: 1, options: [[24, 1]], size: [359.25, 144], rows: [
			[620, 'rectangle', [0, 0, 359.25, 144], { fill: 7 }],
			[716, 'text', [233.29, 126, 61.35, 8.55], { fill: 7, text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4 }, align: 'right', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], fit: 'shrink', anchor: 'bottom' } }],
			[717, 'text', [294.65, 126, 38.95, 8.55], { fill: 7, text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 4 }, paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], fit: 'shrink', anchor: 'bottom' } }],
			[1833, 'picture', [248.26, 39.48, 70.37, 62.14], { picture: { file: 'BS00441_.WMF', example: true } }],
			[616, 'text', [25.66, 41.25, 192.46, 49.5], { fill: 7, text: { sample: '00% OFF', font: { fontName: 'Impact', fontSizePoints: 44, kerningPoints: -1 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			[615, 'text', [25.66, 13.5, 192.46, 27.75], { fill: 7, text: { sample: 'Name of Item or Service', font: { fontName: 'Rockwell Condensed', fontSizePoints: 18.8, bold: true }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0], anchor: 'bottom' } }],
			[488, 'text', [25.66, 102.67, 192.46, 13.39], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Rockwell', fontSizePoints: 7.7 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
			[[7, 2], 'text', [25.66, 90.75, 192.46, 11.93], { fill: 7, text: { sample: 'Organization Name', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 9.8, allCaps: true, trackingPercent: 112.5 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
			[114, 'text', [25.66, 116.06, 192.46, 9.94], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell', fontSizePoints: 8.4 }, align: 'center', paragraph: { spaceAfterPoints: 0 }, margins: [2.85, 0, 2.85, 0] } }],
		] },
	]],
	[68, [
		{ design: 1, options: [[8, 1]], size: [144, 144], rows: [
			[702, 'rectangle', [0, 0, 144, 144], { fill: 7, sides: [[7.5, 0], [1, 0], [1, 0], [1, 0]] }],
			[[7, 2], 'text', [11.25, 78.67, 125.55, 21.08], { fill: 7, text: { sample: 'Business Name', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 17.8 }, margins: [2.85, 0, 2.85, 0] } }],
			[114, 'text', [11.25, 128.25, 62.68, 8.55], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 7.2 }, margins: [2.85, 0, 2.85, 0] } }],
			[685, 'text', [73.93, 7.2, 62.87, 64.8], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 6.9 }, margins: [2.85, 0, 2.85, 0] } }],
			[488, 'text', [11.25, 99.75, 62.68, 28.5], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 6.4, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
			[1835, 'text', [73.93, 99.75, 62.87, 28.5], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 7.3, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
			[1833, 'picture', [11.25, 7.21, 51.6, 71.44], { fill: 7, picture: { file: 'TR00095_.WMF', recolor: 0, example: true } }],
		] },
		{ design: 2, options: [[8, 1]], size: [144, 144], rows: [
			[[702, 1], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
			[114, 'text', [82.8, 126.38, 54, 10.43], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Medium', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[7, 2], 'text', [82.8, 111.19, 54.79, 15.19], { fill: 7, text: { sample: 'Business Name', font: { fontName: 'Franklin Gothic Medium', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'bottom' } }],
			[685, 'text', [7.2, 36, 71.55, 56.25], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 6 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[488, 'text', [7.2, 117.38, 71.55, 19.43], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[1835, 'text', [7.2, 97.88, 71.55, 19.5], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Book', fontSizePoints: 5.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[1837, 'text', [82.8, 36, 54, 56.25], { fill: 7, text: { sample: 'Items\rFirst item\rSecond item', font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 6 }, rest: { font: { fontName: 'Franklin Gothic Demi', fontSizePoints: 6 }, paragraph: { firstLineIndentPoints: -5.76, leftIndentPoints: 5.76, list: { bulletSizePoints: 5.5, style: 'bullet', bullet: '·', bulletFontName: 'Symbol', indentPoints: 5.76 } } }, margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[881, 'line', [7.2, 33.88, 129.6, 0], { line: [0.25, 0] }],
			[[881, 1], 'line', [7.2, 96.13, 129.6, 0], { line: [0.25, 0] }],
			[688, 'text', [7.2, 7.2, 129.6, 21.68], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Gloucester MT Extra Condensed', fontSizePoints: 18 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'bottom' } }],
		] },
		{ design: 3, options: [[8, 1]], size: [144, 144], rows: [
			[[702, 2], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
			[114, 'text', [7.2, 113.33, 80.55, 10.8], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Arial Narrow', fontSizePoints: 6 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[7, 2], 'text', [7.2, 124.13, 80.55, 12.68], { fill: 7, text: { sample: 'Business Name', font: { fontName: 'Arial Black', fontSizePoints: 6 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[1833, 1], 'picture', [99, 86.47, 31.83, 21.37], { picture: { file: 'PH02746U.BMP', recolor: 0, example: true } }],
			[685, 'text', [48, 7.2, 88.8, 48.3], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Arial Narrow', fontSizePoints: 6.5 }, margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'bottom' } }],
			[488, 'text', [7.2, 93.83, 80.55, 19.5], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Arial Narrow', fontSizePoints: 5.5 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[1835, 'text', [7.2, 74.7, 80.55, 19.13], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial Narrow', fontSizePoints: 5.5 }, align: 'right', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[8123, 5], 'group', [7.2, 57.38, 129.6, 15], { parts: [
				[882, 'rectangle', [7.2, 57.38, 129.6, 15], { fill: 0 }],
				[688, 'text', [11.25, 57.38, 121.5, 15], { text: { sample: 'Headline', font: { fontName: 'Arial Black', fontSizePoints: 7.5, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'middle' } }],
			] }],
			[1833, 'picture', [7.2, 18.99, 36.3, 24.37], { picture: { file: 'PH01035U.BMP', recolor: 0, example: true } }],
		] },
		{ design: 4, options: [[8, 1]], size: [144, 144], rows: [
			[[702, 3], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
			[688, 'text', [65.25, 4.5, 74.25, 27], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Impact', fontSizePoints: 10.9 }, align: 'right', paragraph: { tabs: [{ positionPoints: 54, alignment: 'left', leader: 'none' }, { positionPoints: 90, alignment: 'left', leader: 'none' }] }, margins: [2.85, 0, 2.85, 0] } }],
			[685, 'text', [65.25, 31.5, 74.25, 53.16], { fill: 7, text: { sample: 'Tell readers about your business.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 5.7 }, margins: [2.85, 0, 2.85, 0] } }],
			[488, 'text', [4.5, 105.55, 56.25, 23.55], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 6.1 }, margins: [2.85, 0, 2.85, 0] } }],
			[1835, 'text', [65.25, 105.55, 74.25, 23.68], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 7.3 }, margins: [2.85, 0, 2.85, 0] } }],
			[1837, 'text', [4.5, 42.75, 56.25, 41.91], { fill: 7, text: { sample: 'Items\rFirst item\rSecond item', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 2.5 }, rest: { font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 2.5 }, paragraph: { firstLineIndentPoints: -5, leftIndentPoints: 5, list: { bulletSizePoints: 0, style: 'bullet', bullet: '·', bulletFontName: 'Symbol', indentPoints: 5 } } }, margins: [2.85, 0, 2.85, 0] } }],
			[1833, 'picture', [104.95, 55.24, 34.55, 29.4], { picture: { file: 'FD00403_.WMF', recolor: 0, example: true } }],
			[709, 'group', [0, 0, 68.79, 40.82], { wizard: [61, [1, 35]], parts: [
				[1, 'rectangle', [0, 0, 68.79, 40.82], { fill: 'FFFFFF', wrap: 'none' }],
				[2789, 'rightTriangle', [0, 0, 68.79, 39.31], { flip: true, fill: 0 }],
				[[2789, 1], 'star16', [1.29, 1.86, 62.41, 38.96], { fill: 7, line: [1, 0] }],
				[707, 'text', [14.02, 10.35, 36.95, 22.22], { text: { sample: 'Free', font: { fontName: 'Impact', fontSizePoints: 8.3 }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			] }],
			[114, 'text', [4.5, 129.09, 56.25, 10.41], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Franklin Gothic Medium Cond', fontSizePoints: 7.2 }, margins: [2.85, 0, 2.85, 0] } }],
			[[7, 2], 'text', [4.5, 84.66, 135, 20.89], { fill: 7, text: { sample: 'Business Name', font: { fontName: 'Franklin Gothic Demi Cond', fontSizePoints: 17.5 }, margins: [2.85, 0, 2.85, 0] } }],
		] },
		{ design: 5, options: [[8, 1]], size: [144, 144], rows: [
			[[702, 4], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [1, 0] }],
			[114, 'text', [4.88, 121.78, 70.14, 8.55], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Arial Black', fontSizePoints: 6.6 }, paragraph: { tabs: [{ positionPoints: 31.5, alignment: 'left', leader: 'none' }] }, margins: [2.85, 0, 2.85, 0] } }],
			[488, 'text', [62.63, 65.3, 74.18, 22.13], { fill: 7, text: { sample: 'Describe your location by landmark or area of town.', font: { fontName: 'Arial', fontSizePoints: 6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
			[1835, 'text', [62.63, 43.18, 74.18, 22.13], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial', fontSizePoints: 6, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
			[883, 'text', [62.63, 87.43, 74.18, 22.13], { fill: 7, text: { sample: 'Describe your offer.', font: { fontName: 'Arial', fontSizePoints: 5.9, italic: true }, margins: [2.85, 0, 2.85, 0] } }],
			[709, 'group', [7.2, 43.18, 56.11, 35.57], { wizard: [61], parts: [
				[1, 'rectangle', [7.2, 43.18, 56.11, 35.57], { fill: 'FFFFFF', wrap: 'none' }],
				[2789, 'star24', [7.2, 43.18, 56.11, 35.57], { fill: 0, adjust: [1200] }],
				[707, 'text', [13.1, 52.33, 44.32, 17.28], { text: { sample: 'Free', font: { fontName: 'Gloucester MT Extra Condensed', fontSizePoints: 14.2, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
			] }],
			[[8123, 6], 'group', [4.88, 130.33, 70.14, 6.47], { parts: [
				[716, 'text', [4.88, 130.33, 35.44, 6.47], { fill: 7, text: { sample: 'Expiration Date:', font: { fontName: 'Arial', fontSizePoints: 4.1 }, margins: [2.85, 0, 2.85, 0] } }],
				[717, 'text', [40.31, 130.33, 34.7, 6.47], { fill: 7, text: { sample: '00/00/00', font: { fontName: 'Arial', fontSizePoints: 5.7 }, margins: [2.85, 0, 2.85, 0] } }],
			] }],
			[[8123, 7], 'group', [0, 0, 144, 34.88], { parts: [
				[884, 'rectangle', [0, 0, 144, 34.88], { fill: 0 }],
				[[7, 2], 'text', [7.2, 21.76, 128.93, 10.74], { text: { sample: 'Business Name', font: { fontName: 'Arial', fontSizePoints: 9.4, bold: true, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
				[688, 'text', [7.2, 1.93, 129.6, 14.55], { text: { sample: 'Headline', font: { fontName: 'Impact', fontSizePoints: 10.7, trackingPercent: 112.5, color: { scheme: 7 } }, align: 'center', margins: [2.85, 0, 2.85, 0], anchor: 'middle' } }],
				[885, 'line', [7.53, 19.14, 129.6, 0], { line: [1, 7] }],
			] }],
		] },
		{ design: 6, options: [[8, 1]], size: [144, 144], rows: [
			[[702, 5], 'rectangle', [0, 0, 144, 144], { fill: 7, line: [4, 0] }],
			[1835, 'text', [7.2, 64.13, 129.6, 14.25], { fill: 7, text: { sample: 'Hours or date', font: { fontName: 'Arial Narrow', fontSizePoints: 6 }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[880, 'group', [7.2, 98.63, 129.6, 38.17], { wizard: [65], parts: [
				[1, 'rectangle', [7.2, 98.63, 129.6, 38.17], { fill: 'FFFFFF', wrap: 'none' }],
				[701, 'text', [9, 98.63, 126, 12.08], { text: { sample: 'Mail this for more information.', font: { fontName: 'Arial Narrow', fontSizePoints: 5.3 }, align: 'center', margins: [0, 0, 0, 0], anchor: 'middle' } }],
				[699, 'text', [9, 110.7, 41.81, 5.54], { text: { sample: 'Name', font: { fontName: 'Arial Narrow', fontSizePoints: 4.7, allCaps: true }, margins: [0, 0, 0, 0] } }],
				[700, 'text', [9, 118.88, 42.38, 5.92], { text: { sample: 'Address', font: { fontName: 'Arial Narrow', fontSizePoints: 5.1, allCaps: true }, margins: [0, 0, 0, 0] } }],
				[698, 'line', [9, 116.24, 126, 0], { line: [0.25, 0] }],
				[[698, 1], 'line', [9, 124.79, 126, 0], { line: [0.25, 0] }],
				[[698, 2], 'line', [9, 133.11, 126, 0], { line: [0.25, 0] }],
				[697, 'rectangle', [7.2, 98.63, 129.6, 38.17], { line: [0.25, 0], wrap: 'none' }],
			] }],
			[114, 'text', [73.86, 6, 62.94, 15.68], { fill: 7, text: { sample: 'Tel: 555 555 5555', font: { fontName: 'Rockwell Condensed', fontSizePoints: 6, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[7, 2], 'text', [7.2, 6, 61.65, 15.68], { fill: 7, text: { sample: 'Business Name', font: { fontName: 'Rockwell Condensed', fontSizePoints: 6, bold: true }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none' } }],
			[[8123, 11], 'group', [7.2, 24.61, 129.6, 32.87], { parts: [
				[886, 'line', [7.2, 24.61, 129.6, 0], { line: [4, 0] }],
				[688, 'text', [8.1, 26.79, 127.8, 30.7], { fill: 7, text: { sample: 'Headline', font: { fontName: 'Rockwell Extra Bold', fontSizePoints: 9.5 }, align: 'center', margins: [2.85, 0, 2.85, 0], fit: 'none', anchor: 'middle' } }],
				[[886, 1], 'line', [7.2, 55.99, 129.6, 0], { line: [4, 0] }],
			] }],
			[1394, 'text', [7.2, 78.38, 129.6, 14.2], { fill: 7, text: { sample: 'Mail to: Your address', boldStart: 'Mail to: ', font: { fontName: 'Arial Narrow', fontSizePoints: 10.1 }, align: 'center', margins: [2.85, 0, 2.85, 0] } }],
		] },
	]],
]);
