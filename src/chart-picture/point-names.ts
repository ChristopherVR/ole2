/**
 * Room at both ends of a horizontal axis whose first and last names stand below
 * its ends, as in area charts, for charts that no Excel from 2007 on saved. All
 * numbers are pixels of a screen of 96 dpi and were measured in Excel 16.
 *
 * @module chart-picture/point-names
 */

import { fitLines, fold, levelRoom, type EarlierNames } from './earlier-layout.js';
import { heightOf, type TextLook } from './layout.js';
import { PIXELS, pixelWidth } from './screen-widths.js';

export interface Ends {
	left: number;
	right: number;
}
const LEAN = Math.SQRT1_2;
const inPoints = (left: number, right: number): Ends => ({ left: left / PIXELS, right: right / PIXELS });

/**
 * Where Excel first puts the ends of the axis: it breaks the names between two
 * points and lets half of the widest line hang over. `narrow` tells that a word
 * is longer than that. `wide` and `left` are the width and the room beside the
 * values in points.
 */
export function firstEnds(texts: readonly string[], look: TextLook, wide: number, left: number): Ends & { narrow: boolean } {
	const apart = Math.max(4, ((wide - left) * PIXELS - 3) / Math.max(1, texts.length - 1));
	const narrow = texts.some((text) => text.slice(0, 400).split(/\s+/).some((word) => pixelWidth(word, look) > apart));
	const widest = texts.reduce((most, text) => fold(text, Math.max(4, apart - 3), look, 6, pixelWidth).reduce((high, line) => Math.max(high, pixelWidth(line, look)), most), 0);
	const half = 16 + Math.min(apart, widest) / 2;
	return { ...inPoints(half + 1, half), narrow };
}
/**
 * The same once it is known that the names lean or stand upright; `slot` is the
 * distance of two points. If leaning names would take more than a third of the
 * width they stand `upright` instead, and mostly keep that room.
 */
export function turnedEnds(names: EarlierNames, texts: readonly string[], look: TextLook, wide: number, slot: number, first: ReturnType<typeof firstEnds>): Ends & { upright?: true } {
	const line = Math.ceil(heightOf(look) * PIXELS + 0.4);
	const upright = (length: number): Ends & { upright: true } => {
		// Half of the lines of an upright name stand past the end of the axis.
		const most = texts.reduce((high, text) => Math.max(high, fold(text, length, look, 6).length), 1);
		const lines = Math.max(1, Math.min(most, Math.floor((slot * PIXELS + 0.75 * line) / (line + 0.5))));
		const half = 16 + ((line + 1) / 2) * lines;
		return { ...inPoints(half + 1, half), upright: true };
	};
	if (names.angle === 90) return first.narrow ? upright(names.room - 19) : first;
	const widths = texts.map((text) => pixelWidth(text, look));
	const longest = widths.reduce((most, width) => Math.max(most, width), 0) * LEAN + 26.6;
	const share = longest / (wide * PIXELS);
	if (first.narrow) return share <= 0.335 ? inPoints(longest, 18.5) : share <= 0.47 ? { ...inPoints(longest + 4.4, 14), upright: true } : upright(longest);
	const start = widths.reduce((most, width, i) => (i % names.every ? most : Math.max(most, width * LEAN + 31 - i * slot * PIXELS)), 0);
	return inPoints(start, first.right * PIXELS);
}

/**
 * Names below the front of a chart in space. Excel counts on a front half as
 * wide as the chart is high: names stay level if every word fits into its part
 * of that, and stand upright otherwise, on lines of up to a third of the height.
 * They never lean. `height` is that of the whole chart, `count` is the number of parts of the axis and `box` the room
 * of the scene and its names, in points.
 */
export function frontNames(texts: readonly string[], look: TextLook, count: number, box: { w: number; h: number }, height: number, interval: number | undefined): EarlierNames {
	const width = (text: string): number => pixelWidth(text, look);
	const [wide, tall] = [box.w * PIXELS, box.h * PIXELS];
	const slot = Math.max(0.5, Math.min(tall * 0.506, wide - 49 - count * 6) / Math.max(1, count));
	const shown = texts.map((text, i) => (i % (interval ?? 1) ? '' : text.slice(0, 400)));
	const words = shown.flatMap((text) => text.split(/\s+/));
	const own = slot * (interval ?? 1);
	if (words.every((word) => width(word) <= own)) {
		const part = (Math.min(tall * 0.69, wide - 49) / Math.max(1, count)) * (interval ?? 1);
		const lines = shown.map((text) => fold(text, part, look, 20, pixelWidth));
		const most = lines.reduce((high, item) => Math.max(high, item.length), 1);
		return { angle: 0, every: interval ?? 1, lines, room: levelRoom(look, most) - 6.5 + (tall / Math.max(1, count)) * 0.034, left: 0 };
	}
	const room = Math.max(12, (height * PIXELS) / 3 - 7);
	const lines = shown.map((text) => fold(text, room, look, 20, pixelWidth));
	// The room follows all names, also those that are left out.
	let every = interval ?? 1;
	for (let round = 0; !interval && round < 4; round++) {
		const most = Math.min(8, lines.reduce((high, item, i) => (i % every ? high : Math.max(high, item.length)), 1));
		const next = Math.max(1, Math.ceil(((most * heightOf(look) + 5) * PIXELS) / slot));
		if (next <= every) break;
		every = next;
	}
	const extent = lines.flat().reduce((most, line) => Math.max(most, width(line)), 0);
	const most = Math.max(1, Math.floor((slot * every) / (heightOf(look) * PIXELS)));
	return { angle: 90, every, lines: shown.map((text) => (text ? fitLines(text, Math.max(extent, 12) / PIXELS, look, most) : [''])), room: (26 + extent) / PIXELS, left: 0 };
}
