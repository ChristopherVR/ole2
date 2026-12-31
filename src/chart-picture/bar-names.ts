/**
 * How Excel 16 arranges the names beside the bars of a chart that no Excel from
 * 2007 on saved, and what room its plot area loses to them. The rules were
 * found by measuring some 800 charts on a screen of 96 dpi; all numbers are
 * pixels of such a screen.
 *
 * @module chart-picture/bar-names
 */

import { fitLines, fold, type SideNames } from './earlier-layout.js';
import { heightOf, type Box, type TextLook } from './layout.js';
import { PIXELS, pixelWidth } from './screen-widths.js';

export interface BarNames extends SideNames {
	/** Least room in points from the plot area to the edge of the box beside it, above it and below it. */
	side: number;
	above: number;
	below: number;
}
/** Room above the plot area before the names are arranged. */
const ABOVE = 15;
const LEAN = Math.SQRT1_2;

/** Lines of a text that is broken between its words only. */
function lay(words: readonly string[], room: number, look: TextLook): string[] {
	const lines: string[] = [];
	for (const word of words) {
		const last = lines.at(-1);
		if (last !== undefined && pixelWidth(`${last} ${word}`, look) <= room) lines[lines.length - 1] = `${last} ${word}`;
		else lines.push(word);
	}
	return lines;
}
/**
 * Names of bars along the left edge of `box`. They stand on narrow lines if the
 * bars leave room for them, on lines up to half of the box if not, lean by 45
 * degrees if a word is too long for that, or stand upright. `below` is the room
 * the values need below the plot area. Names that hang from a line
 * within the plot area, because some values are negative, take no room beside it.
 */
export function barNames(texts: readonly string[], look: TextLook, count: number, box: Pick<Box, 'w' | 'h'>, below: number, interval: number | undefined): BarNames {
	const base = below * PIXELS;
	const width = (text: string): number => pixelWidth(text, look);
	const widest = (list: readonly string[]): number => list.reduce((most, text) => Math.max(most, width(text)), 0);
	const letters = Math.round(look.size * PIXELS);
	const line = Math.ceil(heightOf(look) * PIXELS + 0.4);
	const [wide, tall] = [box.w * PIXELS, box.h * PIXELS];
	const slot = Math.max(0.5, tall - ABOVE - base) / Math.max(1, count);
	const larger = Math.max(0, letters - 13) * 1.5;
	const [narrow, half] = [Math.max(8, (wide - 45 - larger) / 4), Math.max(12, (wide - 37 - larger) / 2)];
	const beside = 15 + 2 * Math.floor(letters / 2);
	// Names without room for a single line do not count.
	const every = interval ?? Math.max(1, Math.ceil((line + 1) / slot));
	const all = texts.map((text) => text.slice(0, 400).split(/\s+/));
	const shown = all.filter((_, i) => i % every === 0);
	const words = [...new Set(shown.flat())];
	const points = (lines: readonly string[], room: number, most: number): string[] => fitLines(lines.join(' '), room / PIXELS, look, most);
	/** Level lines, of which those are drawn that have room. */
	const level = (lines: readonly (readonly string[])[], extent: number): BarNames => {
		const least = (Math.max(1, ...lines.map((item) => item.length)) * heightOf(look) + 5) * PIXELS;
		return { every: interval ?? Math.max(1, Math.ceil(least / slot - 0.02)), lines, width: extent / PIXELS, side: (beside + extent) / PIXELS, above: ABOVE / PIXELS, below: base / PIXELS };
	};
	if (widest(words) <= narrow) {
		const lines = shown.map((item) => lay(item, narrow, look));
		const most = lines.reduce((high, item) => Math.max(high, item.length), 1);
		if (most < 6 && most * line * 1.25 <= slot * (interval ?? 1)) return level(all.map((item) => lay(item, narrow, look)), widest(lines.flat()));
		// A name that needs several of the wider lines too must have some space beside its words.
		const longer = shown.map((item) => lay(item, half, look));
		if (longer.every((item, i) => item.length < 2 || widest(shown[i]!) + width(' ') <= narrow)) return level(all.map((item) => points(item, half, 2)), Math.min(half, widest(longer.flat())));
	}
	const long = widest(texts);
	const lean = (long + line + 1) * LEAN;
	if (widest(words) > narrow && lean <= (wide - 36) / 2) {
		// The lowest names may hang out of the chart, which pushes the plot area up by twice as much.
		const step = interval ?? Math.max(1, Math.ceil((line * 1.69) / slot));
		const off = letters > 13 ? (letters - 13) * 2.6 : 0;
		let push = 0;
		for (let i = 0; i < Math.min(texts.length, 200); i += step) push = Math.max(push, width(texts[i]!) * 1.377 - 24.7 + off - slot * (2 * i + 1));
		const leans = width(texts[0] ?? '') * 1.377 - 24.7 + off <= tall * 0.495 + slot / 2 - 58.5;
		const rooms = { above: ABOVE / PIXELS, below: (base + push) / PIXELS };
		if (leans) return { every: 1, lines: texts.map((text) => [text]), width: lean / PIXELS, turned: true, side: (beside + lean) / PIXELS, ...rooms };
		return { ...stand(texts, all, look, slot, tall, base), ...rooms };
	}
	return stand(texts, all, look, slot, tall, base);
}
/**
 * Names beside the bars of a chart in space. Excel never turns these: they stand
 * on lines of about half of the box, or of the longest word if the bars are too
 * close for several lines of names that need them. `side` is the room beside the
 * plot area, `slot` that of a bar in points.
 */
export function spaceNames(texts: readonly string[], look: TextLook, slot: number, box: Pick<Box, 'w' | 'h'>, interval: number | undefined): SideNames & { side: number } {
	const width = (text: string): number => pixelWidth(text, look);
	const widest = (list: readonly string[]): number => list.reduce((most, text) => Math.max(most, width(text)), 0);
	const letters = Math.round(look.size * PIXELS);
	const line = Math.ceil(heightOf(look) * PIXELS + 0.4);
	const [wide, own] = [box.w * PIXELS, Math.max(0.5, slot * PIXELS)];
	const step = interval ?? Math.max(1, Math.ceil((line + 9) / own));
	const shown = texts.filter((_, i) => i % step === 0).map((text) => text.slice(0, 400).split(/\s+/));
	const word = widest(shown.flat());
	const half = Math.max(12, wide * 0.51 - 26);
	const close = own * step < line * 3 && word > (wide - 45) / 4 && shown.some((item) => width(item.join(' ')) > half);
	const room = close ? word : half;
	const extent = Math.min(wide * 0.7, widest(shown.flatMap((item) => lay(item, room, look))));
	const lines = texts.map((text) => fitLines(text, Math.max(room, extent) / PIXELS, look, Math.max(1, Math.min(6, Math.floor((own * step) / line)))));
	const most = lines.reduce((high, item) => Math.max(high, item.length), 1);
	const every = interval ?? Math.max(step, Math.ceil((most * heightOf(look) + 5) / slot - 0.02));
	// Names that are left out for the lines of the others do not count.
	const reach = Math.min(extent, widest(texts.filter((_, i) => i % every === 0).flatMap((text) => lay(text.slice(0, 400).split(/\s+/), room, look))));
	return { every, lines, width: reach / PIXELS, side: (7.4 + 2 * Math.floor(letters / 2) + box.h * PIXELS * 0.0079 + reach) / PIXELS };
}
/** Names that stand upright beside their bars, on lines as long as the longest word. */
function stand(texts: readonly string[], all: readonly (readonly string[])[], look: TextLook, slot: number, tall: number, base: number): BarNames {
	const width = (text: string): number => pixelWidth(text, look);
	const word = all.reduce((most, item) => item.reduce((high, part) => Math.max(high, width(part)), most), 0);
	const line = Math.ceil(heightOf(look) * PIXELS + 0.4);
	const limit = tall * 0.6;
	const room = Math.min(limit, word + 3);
	const most = Math.min(8, all.reduce((high, item) => Math.max(high, lay(item, room, look).length), 1));
	const every = Math.max(1, Math.ceil(room / (slot * 0.95)));
	const own = Math.min(limit, Math.max(room, every * slot * 0.95 - 4));
	const lines = texts.map((text) => fold(text, own / PIXELS, look, most));
	const last = Math.floor((texts.length - 1) / every) * every;
	const extent = (i: number): number => (lines[i] ?? []).reduce((high, text) => Math.max(high, width(text)), 0);
	const rest = Math.max(0, texts.length - 1 - last) * slot;
	const below = Math.max(base * 0.55, extent(0) * 0.918 - slot * 0.215 + tall * 0.058 - 9.6);
	const above = Math.max(0, extent(last) * 0.312 - slot * 0.312 - rest * 0.081 + tall * 0.032 - 1.6);
	return { every, lines, width: (most * (line + 1)) / PIXELS, upright: true, side: (29 + most * (line + 1)) / PIXELS, above: Math.min(tall * 0.4, above) / PIXELS, below: Math.min(tall * 0.5, below) / PIXELS };
}
