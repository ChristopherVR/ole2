/**
 * Where the title, the legend and the plot area of a chart go. The distances
 * were measured in Excel 16 on charts of several sizes, fonts and legends.
 *
 * @module chart-picture/layout
 */

import type { XlsChart, XlsChartAxis, XlsChartPlace } from '../legacy-excel-chart-read.js';
import { lineHeight, textWidth } from './emf-canvas.js';

export interface Box {
	x: number;
	y: number;
	w: number;
	h: number;
}
export interface TextLook {
	size: number;
	bold?: boolean;
	italic?: boolean;
	face?: string;
	rgb?: string;
}
export type LegendSide = 'right' | 'left' | 'top' | 'bottom' | 'corner';
export interface LegendEntry {
	text: string;
	/** Samples of lines are wider than those of areas. */
	line: boolean;
}

/** Distances in points. */
const EDGE = 6;
const GAP = 11;
/** Axis labels may reach this far out of the plot area; a title of the axis takes that away. */
const OVERHANG = 4.5;
const TITLED = 1.5;

export const heightOf = (look: TextLook): number => lineHeight(look.face) * look.size;
export const widthOf = (text: string, look: TextLook): number => textWidth(text, look.size, look.bold, look.face);

/** Room beside a vertical axis for labels of a width, or below a horizontal one for some lines of text. */
export const labelRoom = (look: TextLook, extent: { width: number } | { lines: number }, titled: boolean): number =>
	('width' in extent ? extent.width + heightOf(look) * 0.75 : (extent.lines + 0.5) * heightOf(look)) + (titled ? TITLED : -OVERHANG);
/** Distance from a vertical axis to its labels, and from a horizontal one to their base line. */
export const labelGap = (look: TextLook): number => heightOf(look) * 0.75;
export const labelBase = (look: TextLook): number => heightOf(look) * 0.5 + ascent(look);
/** From the top of a line of text to its base line. */
export const ascent = (look: TextLook): number => heightOf(look) * 0.79;
/** How far the topmost label of a vertical axis reaches above the plot area. */
export const labelRise = (look: TextLook): number => Math.max(0, heightOf(look) / 2 - 6.3);
export const titleHeight = (look: TextLook, lines = 1): number => heightOf(look) * lines + 3;

export const keyWidth = (look: TextLook, line: boolean): number => heightOf(look) * (line ? 1.66 : 0.45);
/** Points between the edge of a legend and its first sample, and between a sample and its text in heights of the text. */
export const PAD = 4.6;
export const KEY_GAP = 0.21;
/** Least distance of entries in one row, in heights of the text. */
const TIGHTEST = 0.45;
export interface LegendLayout {
	box: Box;
	/** Top left corner of each entry, in relation to the box. */
	places: readonly (readonly [x: number, y: number])[];
	key: number;
	row: number;
	/** Entries that found room. */
	texts: readonly string[];
}
/** Size and inner layout of a legend. */
export function legendLayout(entries: readonly LegendEntry[], look: TextLook, side: LegendSide, room: Box): LegendLayout {
	const height = heightOf(look);
	const line = entries.some((entry) => entry.line);
	const key = keyWidth(look, line);
	const row = height + 5.7;
	const flat = side === 'top' || side === 'bottom';
	const rest = key + height * 0.43 + 6;
	const most = room.w * (flat ? 0.9 : 0.45);
	const texts = entries.map(({ text }) => clip(text, most - rest, look));
	const widest = Math.max(...texts.map((text) => widthOf(text, look)));
	if (!flat) {
		const shown = texts.slice(0, Math.max(1, Math.floor((room.h + 1) / row)));
		return { box: { x: 0, y: 0, w: widest + rest, h: shown.length * row }, places: shown.map((_, i) => [0, i * row]), key, row, texts: shown };
	}
	// One row: all entries are the same distance apart, which follows from the width of the legend.
	const all = texts.reduce((sum, text) => sum + widthOf(text, look), 0);
	const wide = Math.min(most, all * 1.2 + texts.length * (key + height * (line ? 0.865 : 0.615)));
	const gap = (wide - all - texts.length * key + height * 0.43) / (texts.length + 1);
	if (gap >= height * TIGHTEST) {
		let x = -PAD - height * KEY_GAP;
		const places = texts.map((text): [number, number] => {
			x += gap;
			const at = x;
			x += key + widthOf(text, look);
			return [at, 0];
		});
		return { box: { x: 0, y: 0, w: wide, h: row }, places, key, row, texts };
	}
	const step = widest * 1.2 + key + height * (line ? 0.865 : 0.615);
	const columns = Math.max(1, Math.min(texts.length, Math.floor(most / step) || 1));
	const rows = Math.min(Math.ceil(texts.length / columns), Math.max(1, Math.floor(room.h / 2 / row)));
	const shown = texts.slice(0, rows * columns);
	return { box: { x: 0, y: 0, w: columns * step, h: rows * row }, places: shown.map((_, i) => [(i % columns) * step + (step - widest - key - height * KEY_GAP) / 2 - PAD, Math.floor(i / columns) * row]), key, row, texts: shown };
}

export interface ChartLayout {
	title?: { x: number; y: number };
	legend?: LegendLayout;
	/** The plot area with the labels and titles of its axes. */
	plot: Box;
}
/** `title` is the size of the title; the plot area gets what the title and the legend leave. */
export function layOut(
	frame: Box,
	title: { width: number; height: number; place?: XlsChartPlace | undefined } | undefined,
	legend: { entries: readonly LegendEntry[]; look: TextLook; side: LegendSide | undefined; place?: XlsChartPlace | undefined } | undefined,
	earlier = false,
): ChartLayout {
	const out: ChartLayout = { plot: { x: 0, y: 0, w: 0, h: 0 } };
	let [left, top, right, bottom] = [frame.x + GAP, frame.y + GAP, frame.x + frame.w - GAP, frame.y + frame.h - GAP];
	let under = frame.y + EDGE;
	const more = title && earlier ? frame.h * 0.04 - 1.2 : 0;
	if (title) {
		const start = { x: frame.x + (frame.w - title.width) / 2, y: under };
		out.title = placed(start, title.place, frame);
		under += title.height;
		top = under + GAP + more;
		under += EDGE;
	}
	if (legend?.entries.length) {
		const { entries, look, side, place } = legend;
		const own = legendLayout(entries, look, side ?? 'right', { x: 0, y: 0, w: frame.w, h: bottom - top });
		const { box } = own;
		if (side === 'right' || side === 'corner') {
			box.x = frame.x + frame.w - EDGE - box.w;
			right = box.x - GAP;
		} else if (side === 'left') {
			box.x = frame.x + EDGE;
			left = box.x + box.w + GAP;
		} else box.x = frame.x + (frame.w - box.w) / 2;
		if (side === 'top' || side === 'corner') {
			box.y = under;
			top = under + more + box.h + (side === 'top' ? GAP : GAP - EDGE);
		} else if (side === 'bottom') {
			box.y = frame.y + frame.h - EDGE - box.h;
			bottom = box.y - GAP + (earlier ? 4 : 0);
		} else box.y = (top + bottom - box.h) / 2;
		Object.assign(box, placed(box, place, frame));
		out.legend = own;
	}
	out.plot = { x: left, y: top, w: Math.max(0, right - left), h: Math.max(0, bottom - top) };
	return out;
}
/** A part that was moved by hand. */
export function placed({ x, y }: { x: number; y: number }, place: XlsChartPlace | undefined, frame: Box): { x: number; y: number } {
	if (!place) return { x, y };
	const [dx, dy] = [place.x * frame.w, place.y * frame.h];
	return place.from === 'chart' ? { x: frame.x + dx, y: frame.y + dy } : { x: x + dx, y: y + dy };
}

interface Room {
	left: number;
	top: number;
	right: number;
	bottom: number;
}
/**
 * How much smaller Excel 16 makes the plot area of a chart that no Excel from
 * 2007 on saved, in points as measured over 60 charts.
 */
export function earlierRoom(upright: XlsChartAxis | undefined, level: XlsChartAxis | undefined, { legend, groups }: XlsChart, flat: boolean): Room {
	const side = legend && (legend.position === 'manual' ? legend.side : legend.position);
	return {
		left: upright?.title ? 2 : side === 'left' ? 1.7 : 4.1,
		top: side === 'top' || side === 'corner' ? 3.7 : flat ? -0.4 : 7.6,
		right: (side === 'right' || side === 'corner' ? -1.5 : 1) - (groups[0]?.type === 'scatter' ? 17 : 0),
		bottom: 11 - (level?.title ? 1.8 : 0),
	};
}
export function shrink(box: Box, { left, top, right, bottom }: Room): void {
	Object.assign(box, { x: box.x + left, y: box.y + top, w: box.w - left - right, h: box.h - top - bottom });
}

export function clip(text: string, room: number, look: TextLook): string {
	if (widthOf(text, look) <= room) return text;
	let end = Math.min(text.length, 400);
	while (end > 1 && widthOf(`${text.slice(0, end)}...`, look) > room) end--;
	return `${text.slice(0, end)}...`;
}
/** Lines of a text that is broken between its words; undefined when a word does not fit. */
export function wrap(text: string, room: number, look: TextLook): string[] | undefined {
	const lines: string[] = [];
	for (const word of text.slice(0, 400).split(/\s+/)) {
		const last = lines.at(-1);
		if (last !== undefined && widthOf(`${last} ${word}`, look) <= room) lines[lines.length - 1] = `${last} ${word}`;
		else if (widthOf(word, look) <= room) lines.push(word);
		else return undefined;
	}
	return lines;
}
