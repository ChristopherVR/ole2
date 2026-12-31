/**
 * How Excel 16 lays out charts that no Excel from 2007 on saved. Their plot
 * area comes from the code of Excel 2003, which counts in pixels of the screen
 * and measures texts in whole pixels; legend and title come from the new code.
 * All distances were measured over several hundred charts in Excel 16.
 *
 * @module chart-picture/earlier-layout
 */

import { fittingLength } from './fitting.js';
import { heightOf, KEY_GAP, keyWidth, PAD, widthOf, wrap, type Box, type LegendEntry, type LegendLayout, type LegendSide, type TextLook } from './layout.js';
import { PIXELS, pixelWidth } from './screen-widths.js';

/** Distances in points; Excel's pixels are half a point on the screen they were measured on. */
const EDGE = 6;
/** Between the edge of the chart and its plot area with its labels. */
const MARGIN = 10;
/** A legend is drawn at this share of the size of its font. */
const LEGEND = 0.92;
const SPACING = 0.99;
/** Texts in whole pixels are a little wider than their outlines. */
const HINTED = 1.03;
/** Height of a line with accents but without the distance Excel adds between lines. */
const TRUE_HEIGHTS: Readonly<Record<string, number>> = { arial: 1.117, 'times new roman': 1.107 };
const tight = (look: TextLook): number => (TRUE_HEIGHTS[(look.face ?? 'Arial').toLowerCase()] ?? heightOf({ ...look, size: 1 })) * look.size * SPACING;

export interface Room {
	left: number;
	top: number;
	right: number;
	bottom: number;
}
export const without = ({ x, y, w, h }: Box, { left, top, right, bottom }: Room): Box => ({ x: x + left, y: y + top, w: Math.max(0, w - left - right), h: Math.max(0, h - top - bottom) });

/** Height the plot area of a chart `tall` points high loses to a title. */
export const titleRoom = (look: TextLook, lines: number, tall: number): number => look.graph ? look.size * 2.25 + 2 + (lines - 1) * look.size * 1.2 : look.size * 1.75 + tall * 0.04 + (lines - 1) * (heightOf(look) + 1.7);
/** Lines it counts for a title: they are shorter than those it draws. */
export const titleLines = (text: string, look: TextLook, wide: number): number => Math.min(8, text.split(/\r\n|[\r\n]/).slice(0, 5).flatMap((line) => fold(line, wide * PIXELS * 0.75, look, 8, pixelWidth)).length);

// --- legend -------------------------------------------------------------------

export interface EarlierLegend extends LegendLayout {
	/** What the plot area loses to the legend. */
	takes: Room;
}
/** Break a text into lines of a width, inside words that are too long; `measure` tells their width in the unit of `room`. */
export function fold(text: string, room: number, look: TextLook, most = 20, measure = widthOf): string[] {
	const lines: string[] = [''];
	for (const word of text.slice(0, 400).split(/\s+/)) {
		const last = lines.at(-1)!;
		const joined = last ? `${last} ${word}` : word;
		if (measure(joined, look) <= room) {
			lines[lines.length - 1] = joined;
			continue;
		}
		let rest = word;
		// A long word goes on where the text before it ends only when it has a line of its own.
		if (last) lines.push('');
		while (rest) {
			const whole = rest;
			const end = fittingLength(whole.length, (length) => measure(whole.slice(0, length), look) <= room);
			lines[lines.length - 1] = rest.slice(0, end);
			rest = rest.slice(end);
			if (rest) lines.push('');
			if (lines.length > most) return lines.slice(0, most);
		}
	}
	return lines.slice(0, most);
}
/** Microsoft Graph draws its legend with the old rules: all names in lines of one height, long ones in lines of up to a third of the chart. */
function graphLegend(entries: readonly LegendEntry[], look: TextLook, side: LegendSide, frame: Box, top: number): EarlierLegend {
	const { size } = look;
	const line = entries.some((entry) => entry.line);
	const flat = side === 'top' || side === 'bottom';
	const rest = line ? 26.6 + size * 0.46 : 3.4 + size * 1.28;
	const texts = entries.map(({ text }) => fold(text, Math.max(8, flat ? frame.w - 10 - rest : frame.w / 3 - rest + 0.3), look, 8));
	const widths = texts.map((lines) => Math.max(...lines.map((part) => widthOf(part, look))));
	const widest = Math.max(...widths);
	const pitch = size * 1.2;
	const row = 4.1 + pitch * Math.max(...texts.map((lines) => lines.length));
	const key = line ? 20 : size * 0.6;
	const base = { key, row, pitch, look, textAt: rest - size * 0.35 };
	const takes: Room = { left: 0, top: 0, right: 0, bottom: 0 };
	if (!flat) {
		const [w, h] = [widest + rest, Math.min(frame.h - 7.5, texts.length * row)];
		const own = h / texts.length;
		const [x, y] = [side === 'left' ? frame.x + EDGE : frame.x + frame.w - EDGE - w, side === 'corner' ? top + EDGE : (top + frame.y + frame.h - h) / 2];
		takes[side === 'left' ? 'left' : 'right'] = w + 4;
		if (side === 'corner' && h < frame.h / 2) takes.top = h + 3.5;
		return { ...base, row: own, box: { x, y: Math.max(frame.y + 2, Math.min(y, frame.y + frame.h - 5 - h)), w, h }, places: texts.map((_, i) => [0, i * own]), texts: texts.map((lines) => lines[0]!), lines: texts, takes };
	}
	const sum = widths.reduce((all, width) => all + width + rest * 0.93, 0);
	const single = sum <= frame.w - 10;
	const step = widest + rest * 0.93;
	const rows = single ? 1 : Math.ceil(texts.length / Math.max(1, Math.floor((frame.w - 10) / step)));
	const columns = Math.ceil(texts.length / rows);
	const [w, h] = [single ? sum : columns * step, rows * row + 1.6];
	let x = 0;
	const places = texts.map((_, i): [number, number] => {
		if (!single) return [(i % columns) * step, Math.floor(i / columns) * row];
		const at = x;
		x += widths[i]! + rest * 0.93;
		return [at, 0];
	});
	takes[side as 'top' | 'bottom'] = h + (side === 'top' ? 3 : 4);
	const y = side === 'top' ? top + EDGE : frame.y + frame.h - EDGE - h;
	return { ...base, box: { x: frame.x + (frame.w - w) / 2, y, w, h }, places, texts: texts.map((lines) => lines[0]!), lines: texts, takes };
}
/** `top` is where the chart starts below its title. */
export function earlierLegend(entries: readonly LegendEntry[], font: TextLook, side: LegendSide, frame: Box, top: number): EarlierLegend {
	if (font.graph) return graphLegend(entries, font, side, frame, top);
	const look = { ...font, size: font.size * LEGEND };
	const line = entries.some((entry) => entry.line);
	const flat = side === 'top' || side === 'bottom';
	const key = keyWidth(look, line);
	/** From the edge of an entry to its text, and what an entry needs beside its text. */
	const [start, rest] = line ? [2.61 * look.size, 3.26 * look.size] : [1.05 * look.size, 1.66 * look.size];
	const limit = flat ? frame.w * 0.9 : frame.w / 3 + 3;
	const texts = entries.map(({ text }) => fold(text, Math.max(8, limit - rest), look, 6));
	const widths = texts.map((lines) => Math.max(...lines.map((part) => widthOf(part, look))));
	const widest = Math.max(...widths);
	const pitch = tight(look);
	const row = EDGE + pitch * Math.max(...texts.map((lines) => lines.length));
	const old = oldLegendSize(entries, font, line, flat, frame.w);
	const takes: Room = { left: 0, top: 0, right: 0, bottom: 0 };
	const base = { key, row, pitch, look };
	if (!flat) {
		const shown = texts.slice(0, Math.max(1, Math.floor((frame.y + frame.h - top - (top > frame.y ? 0 : EDGE)) / row)));
		const w = widest + rest + (line ? 0 : 0);
		const h = shown.length * row;
		if (side === 'corner') {
			const tall = entries.length * old.row + (font.counted ? 5 / PIXELS : 3.5);
			// A legend that takes half of the chart stands beside the plot area only.
			if (tall < frame.h / 2) takes.top = tall;
		}
		takes[side === 'left' ? 'left' : 'right'] = old.width;
		const x = side === 'left' ? frame.x + EDGE : frame.x + frame.w - EDGE - w;
		const y = side === 'corner' ? top + (h > frame.h / 3 ? EDGE * 2 : EDGE) : (top + frame.y + frame.h - h) / 2;
		return { ...base, box: { x, y, w, h }, places: shown.map((_, i) => [0, i * row]), textAt: start + (line ? 1.9 : 1.5), texts: shown.map((lines) => lines[0]!), lines: shown, takes };
	}
	const all = widths.reduce((sum, width) => sum + width, 0);
	const [own, beside] = line ? [2.61 * look.size, 3.13 * look.size] : [1.005 * look.size, 1.207 * look.size];
	const wide = Math.min(limit, all * 1.2 + texts.length * beside);
	const gap = (wide - all - texts.length * own) / (texts.length + 1);
	const put = (box: Omit<Box, 'x' | 'y'>, places: [number, number][], shown: string[][]): EarlierLegend => {
		takes[side as 'top' | 'bottom'] = old.first + (old.rows - 1) * old.row;
		const y = side === 'top' ? top + EDGE : frame.y + frame.h - EDGE - box.h;
		return { ...base, box: { x: frame.x + (frame.w - box.w) / 2, y, ...box }, places, textAt: line ? 2.65 * look.size : 1.05 * look.size, texts: shown.map((lines) => lines[0]!), lines: shown, takes };
	};
	if (gap >= 0) {
		let x = 0;
		const places = widths.map((width): [number, number] => {
			x += gap;
			const at = x;
			x += own + width;
			return [at, 0];
		});
		return put({ w: wide, h: row }, places, texts);
	}
	const step = widest + own;
	const most = Math.max(1, Math.min(texts.length, Math.floor(limit / step)));
	const rows = Math.ceil(texts.length / most);
	const columns = Math.ceil(texts.length / rows);
	const shown = texts.slice(0, columns * Math.max(1, Math.floor((frame.h * 0.5) / row)));
	const lines = Math.ceil(shown.length / columns);
	return put({ w: columns * step, h: row * lines - 1.5 }, shown.map((_, i): [number, number] => [(i % columns) * step, Math.floor(i / columns) * row]), shown);
}
/** What the code of Excel 2003 reserves for a legend; in pixels of a screen of 96 dpi if `font` is counted. */
function oldLegendSize(entries: readonly LegendEntry[], font: TextLook, line: boolean, flat: boolean, wide: number): { width: number; first: number; row: number; rows: number } {
	if (!font.counted) {
		const size = Math.round(font.size * LEGEND * 2 + 0.2) / 2;
		const look = { ...font, size: size * HINTED };
		const beside = 9 + size * 1.23 + (line ? size * 1.42 : 0);
		const names = flat ? entries.map(({ text }) => [text]) : entries.map(({ text }) => fold(text, Math.max(8, wide / 3 + 4 - beside), look, 8));
		const widths = names.map((lines) => Math.max(...lines.map((part) => widthOf(part, look))));
		const own = size * 1.37 + (line ? size * 1.42 : 0);
		const total = widths.reduce((sum, width) => sum + width + own, 0);
		const columns = Math.max(1, Math.floor((wide * 0.9) / (Math.max(0, ...widths) + own)));
		const most = Math.max(...names.map((lines) => lines.length));
		return { width: Math.max(...widths) + beside, first: 7.25 + size * 1.24, row: size * 1.526 + (most - 1) * size * 1.21, rows: flat && total > wide * 0.95 ? Math.ceil(entries.length / columns) : 1 };
	}
	const size = Math.round(font.size * PIXELS);
	const height = Math.ceil(heightOf(font) * PIXELS + 0.4);
	const key = line ? Math.round(size * 1.46) : 0;
	const beside = size + 12 + key;
	const names = entries.map(({ text }) => fold(text, Math.max(10, flat ? wide * PIXELS - beside : (wide * PIXELS) / 3 - size - 6 - key), font, 8, pixelWidth));
	const widths = names.map((lines) => Math.max(...lines.map((part) => pixelWidth(part, font))));
	const own = size * 1.37 + key;
	const total = widths.reduce((sum, width) => sum + width + own, 0);
	const columns = Math.max(1, Math.floor((wide * PIXELS * 0.95) / (Math.max(0, ...widths) + own)));
	const most = Math.max(...names.map((lines) => lines.length));
	return { width: (Math.max(...widths) + beside) / PIXELS, first: (height * most + 12) / PIXELS, row: (height * most + 5) / PIXELS, rows: flat && total > wide * PIXELS * 0.95 ? Math.ceil(entries.length / columns) : 1 };
}

// --- axes ---------------------------------------------------------------------

/** From the edge of the plot area to that of the chart, or its legend, for the labels of a vertical axis. */
export const sideRoom = (width: number, look?: TextLook): number => (look?.graph ? 13 + look.size * 0.85 : MARGIN + 9.5) + width;
/** The same for texts in whole pixels, as flat charts count. */
export const besideRoom = (texts: readonly string[], look: TextLook): number => (15 + 2 * Math.floor(Math.round(look.size * PIXELS) / 2) + texts.reduce((most, text) => Math.max(most, pixelWidth(text, look)), 0)) / PIXELS;
/** The same below, for lines of level text. */
export const levelRoom = (look: TextLook, lines: number): number => look.graph ? 10.7 + look.size * (2.5 + (lines - 1) * 1.33) : MARGIN - 0.5 + heightOf(look) * 2 + (lines - 1) * (heightOf(look) + 1);
/** The title of an axis, on either side. */
export const axisTitleRoom = (look: TextLook): number => heightOf(look) * 1.32 + 3.2;
/** Labels of a vertical axis reach over its end by half a line. */
export const riseRoom = (look: TextLook): number => look.graph ? 11.5 + look.size * 0.93 : MARGIN + 0.5 + heightOf(look) * 0.7;
/** The last label of a horizontal axis reaches over its end by half its width. */
export const lastRoom = (width: number): number => Math.max(MARGIN, 11.5 + width / 2);
export const plainRoom = MARGIN;

export interface EarlierNames {
	angle: 0 | 45 | 90;
	every: number;
	lines: readonly (readonly string[])[];
	/** Room between the plot area and the edge. */
	room: number;
	/** Least distance of the axis from the left edge. */
	left: number;
}
const LEAN = Math.SQRT1_2;
/** Width in points of a text in whole pixels. */
const pointWidth = (text: string, look: TextLook): number => pixelWidth(text, look) / PIXELS;
/** Lines of a text on `slot` pixels, unless a word leaves less than `free` of them. */
function wholeWords(text: string, slot: number, free: number, look: TextLook): string[] | undefined {
	const lines = [''];
	for (const word of text.slice(0, 400).split(/\s+/)) {
		const last = lines.at(-1)!;
		if (last && pixelWidth(`${last} ${word}`, look) <= slot - Math.min(4, free)) lines[lines.length - 1] = `${last} ${word}`;
		else if (pixelWidth(word, look) > slot - free) return undefined;
		else if (last) lines.push(word);
		else lines[lines.length - 1] = word;
	}
	return lines;
}
/** Labels of a horizontal category axis: level if they fit, turned by 45 degrees if that leaves enough of the plot area, or upright.  */
export function levelNames(texts: readonly string[], look: TextLook, slot: number, between: boolean, box: Pick<Box, 'w' | 'h'>, interval: number | undefined, hanging: boolean, turn: boolean | ((left: number) => boolean) = true, scene = false): EarlierNames {
	const height = heightOf(look);
	const every = interval ?? 1;
	const own = slot * every;
	if (look.graph) {
		// Graph never turns these labels: it leaves out as many as the longest word needs.
		const word = Math.max(0, ...texts.flatMap((text) => text.split(/\s+/).map((part) => widthOf(part, look))));
		const step = interval && interval > 1 ? interval : Math.max(1, Math.ceil(word / slot - 0.02));
		const lines = texts.map((text, i) => (i % step ? [''] : fold(text, Math.max(slot * (interval ?? 1) - 2, word + 0.5), look, 6)));
		return { angle: 0, every: step, lines, room: levelRoom(look, Math.max(1, ...lines.map((item) => item.length))), left: 0 };
	}
	const shown = texts.map((text, i) => (i % every ? '' : text));
	const fit = (room: number): (string[] | undefined)[] => shown.map((text) => wrap(text, room, look));
	const free = scene || !look.counted;
	const single = free ? fit(own - 2.5) : shown.map((text) => wholeWords(text, own * PIXELS, between ? 4 : 6, look));
	const level = !free || single.every((lines) => lines?.length === 1) ? single : fit(own - 3.4);
	const most = Math.max(1, ...level.map((lines) => lines?.length ?? 1));
	if (level.every((lines) => lines !== undefined) && (most <= 1 || most * height <= (scene ? box.h * (most > 3 ? 0.31 : 0.27) : box.h * 0.5 - 3))) return { angle: 0, every, lines: level as string[][], room: levelRoom(look, most), left: 0 };
	const apart = (size: number): number => interval ?? Math.max(1, Math.ceil(size / slot - 0.02));
	const leaning = apart(height * Math.SQRT2);
	// Labels that are left out do not count.
	const drawn = shown.map((text, i) => (i % leaning ? '' : text));
	const measure = free ? widthOf : pointWidth;
	const long = Math.max(0, ...drawn.map((text) => measure(text, look)));
	const room = MARGIN - 0.5 + height * (free ? 1.65 : 1.78) + long * LEAN;
	// No turned label may start outside the chart; an axis that starts with a point is moved by the longest one.
	const left = 21.7 + (between ? Math.max(...drawn.slice(0, 60).map((text, i) => widthOf(text, look) * LEAN - slot * (i + 0.5))) : long * LEAN);
	if (room <= (free ? box.h * 0.535 : box.h / 2 + 5.2) && left <= box.w * 0.453 && (typeof turn === 'function' ? turn(left) : turn)) return { angle: 45, every: leaning, lines: shown.map((text) => [text]), room, left };
	const fits = Math.max(1, Math.floor((own - 2.5) / height));
	const each = apart(height + 5);
	const upright = shown.map((text, i) => (i % each ? '' : text));
	// Labels of up to two fifths of the chart keep their length, and longer ones are broken at the length of their longest word.
	// Flat charts counted in pixels keep less in low charts and more in tall ones.
	// Those that hang into the plot area may take half of the chart.
	const half = Math.max(10, box.h * 0.5 - (free || hanging ? 11 : 15));
	const parts = upright.flatMap((text) => (hanging ? fold(text, half, look) : long <= (scene ? box.h * 0.45 : free ? box.h * 0.39 : box.h * (box.h < 315 ? 0.34 : 0.55)) ? [text] : text.split(/\s+/)));
	const length = Math.min(half, Math.max(0, ...parts.map((part) => measure(part, look))));
	const lines = upright.map((text) => (text ? fitLines(text, length, look, fits) : ['']));
	const drawnLength = free || hanging ? length : lines.flat().reduce((most, line) => Math.max(most, measure(line, look)), 0);
	return { angle: 90, every: each, lines, room: (free ? 15.5 : 19.5) + drawnLength, left: 0 };
}
/** At most `most` lines of a text; what does not fit is left out with "...". */
export function fitLines(text: string, room: number, look: TextLook, most: number): string[] {
	const lines = fold(text, room, look);
	if (lines.length <= most) return lines;
	let last = lines[most - 1]!;
	while (last.length > 1 && widthOf(`${last}…`, look) > room + 4.5) last = last.slice(0, -1);
	return [...lines.slice(0, most - 1), `${last}…`];
}

export interface SideNames {
	every: number;
	lines: readonly (readonly string[])[];
	/** Width of the widest line, or of all labels when they are turned by 45 degrees. */
	width: number;
	turned?: boolean;
	/** The labels stand upright, `lines` beside each other. */
	upright?: boolean;
}
/** Labels of a vertical category axis: narrow if the bars leave room for several lines, and wider if not. */
export function sideNames(texts: readonly string[], look: TextLook, slot: number, box: Pick<Box, 'w'>, interval: number | undefined): SideNames {
	const height = heightOf(look);
	const own = slot * (interval ?? 1);
	if (look.graph) {
		const every = interval && interval > 1 ? interval : Math.max(1, Math.ceil((look.size * 1.2) / slot));
		// Names get a quarter of the chart, given as `box`; lines without room above each other are left out.
		const most = Math.max(1, Math.floor((slot * every) / (look.size * 1.2)));
		const lines = texts.map((text, i) => (i % every ? [''] : fold(text, box.w * 0.25, look, 6).slice(0, most)));
		return { every, lines, width: Math.max(0, ...lines.flat().map((text) => widthOf(text, look))) };
	}
	const widest = (lines: readonly (readonly string[])[]): number => Math.max(0, ...lines.flat().map((text) => widthOf(text, look)));
	const [narrow, wide] = [box.w * 0.25 - 5.2, box.w * 0.5];
	const least = (lines: readonly (readonly string[])[]): number => Math.max(1, ...lines.map((item) => item.length)) * height + 5;
	const tight = texts.map((text) => wrap(text, narrow, look));
	if (tight.every((lines) => lines !== undefined) && least(tight as string[][]) <= own) return { every: interval ?? 1, lines: tight as string[][], width: widest(tight as string[][]) };
	// A word that is too long for that is turned, together with all other labels. Labels without room for one line do not count.
	const single = interval ?? Math.max(1, Math.ceil((height + 5) / slot - 0.02));
	const [longest, words] = [widest(texts.map((text) => [text])), texts.flatMap((text, i) => (i % single ? [] : text.split(/\s+/)))];
	const word = Math.max(0, ...words.map((part) => widthOf(part, look)));
	if (word > narrow + 2 && longest * LEAN < box.w * 0.4) return { every: 1, lines: texts.map((text) => [text]), width: longest * LEAN + 9, turned: true };
	// Where that would take too much of the width they stand upright, broken into as many lines as the narrow room holds.
	if (word > narrow + 2) {
		const every = interval ?? Math.max(1, Math.ceil((word + 5) / slot - 0.02));
		const most = Math.max(1, Math.floor(narrow / height));
		const lines = texts.map((text) => fitLines(text, Math.max(word, slot * every - 5), look, most));
		return { every, lines, width: Math.max(...lines.map((parts) => parts.length)) * height + 3, upright: true };
	}
	const lines = texts.map((text) => fitLines(text, wide, look, 2));
	const every = interval ?? Math.max(1, Math.ceil(least(lines) / slot - 0.02));
	return { every, lines, width: widest(lines.filter((_, i) => i % every === 0)) };
}

/** Shares of a whole get room for two more digits. */
export const shareWidth = (width: number, look: TextLook, percent: boolean): number => width + (percent ? look.size * 1.11 : 0);
/** Least distance of the values on an axis; those side by side must not touch. */
export const valueSpacing = (look: TextLook, level: boolean, widest = ''): number => (look.graph ? (level ? widthOf(widest, look) * 2.7 : look.size * 1.2) : level ? Math.max(heightOf(look) * 3.65, widthOf(widest, look)) : heightOf(look) * 0.9);
/** Where the key of a legend starts within an entry whose text starts at `textAt`. */
export const keyAt = (textAt: number, key: number, look: TextLook): number => Math.min(PAD, textAt - key - heightOf(look) * KEY_GAP);

// --- plots without axes ---------------------------------------------------------

/** Diameter of a pie or doughnut. */
export const pieSize = ({ w, h }: Pick<Box, 'w' | 'h'>, squash = 1): number => Math.min(w * 0.88 - 18.5, (h * 0.8667 - 15) / squash);
/** Diameter of the web of a radar chart with labels around it. Excel breaks them for a first web, and keeps the room they need then; `low` is how far too little height pushes the web down. */
export function radarSize({ w, h }: Pick<Box, 'w' | 'h'>, look: TextLook, labels: readonly string[]): { size: number; low: number } {
	if (look.counted) {
		// Counted in pixels: the lines above the web, which is never smaller than a line, and those beside it.
		const [wide, tall, line] = [w * PIXELS, h * PIXELS, Math.ceil(heightOf(look) * PIXELS + 0.4)];
		const broken = (room: number): string[][] => labels.map((text) => fold(text, Math.max(line, room), look, 20, pixelWidth));
		const rows = Math.min(Math.floor(Math.max(0, tall * 0.62 - 44) / (line + 1)) + 1, broken(wide * 0.22 - 2).reduce((most, lines) => Math.max(most, lines.length), 1));
		const above = 11.8 + line * 2 + tall * 0.03 + (line + 1) * (rows - 1);
		// In narrow charts the lines beside the web are shorter than those it counted above it.
		const longest = broken(Math.min(wide * 0.22 - 2, wide * 0.25 - 15)).flat().reduce((most, part) => Math.max(most, pixelWidth(part, look)), 0);
		const least = Math.round(look.size * PIXELS);
		const size = Math.max(least, Math.min(wide - Math.min(77, 50.5 + wide * 0.0545) - longest * 2, tall - above * 2 + 1));
		return { size: size / PIXELS, low: Math.max(0, above + (size - tall) / 2) / PIXELS };
	}
	const broken = labels.map((text) => fold(text, w * 0.215, look));
	const widest = Math.max(0, ...broken.flat().map((line) => widthOf(line, look)));
	const most = Math.max(1, ...broken.map((lines) => lines.length));
	const line = heightOf(look);
	const [edge, side, first, next] = look.graph ? [28.5, 20 + line * 2, 3.1, 2.15] : [37.5, 44, 2, 2.2];
	const high = h * 0.9365 - edge - line * (first + (most - 1) * next);
	return { size: Math.max(10, Math.min(w - side - widest * 2, high)), low: Math.min(h * 0.3, Math.max(0, 10 - high) / 2) };
}
/** Lines of such a label beside a web of a size: broken again for the room that is left. */
export const webLabel = (text: string, wide: number, size: number, look: TextLook): string[] => fold(text, Math.max(look.size * 2, (wide - size) / 2 - 3), look);
