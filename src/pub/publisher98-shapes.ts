/**
 * Contents of Publisher 98 and 2000 files: fixed records of a type byte, two
 * sizes, then values at fixed places, found through a directory. The places
 * were learned from documents saved in every format.
 *
 * @module pub/publisher98-shapes
 */

import { FT, joinBytes, parseBlock, PubFormatError, u16, utf16Of, viewOf, type PubField } from './fields.js';
import { decodeControl, type PubFormControl } from './form-controls.js';
import { isSideways } from './geometry.js';
import { guidesFrom, type PubLayoutGuides } from './layout-guides.js';
import { readReference } from './object-reference.js';
import { holdsDrawing } from './publisher98-drawing.js';
import { placesOf, PRESETS, proportionsOf, strandsOf, UPWARD } from './publisher98-forms.js';
import type { Pub98Arrow, Pub98Cell, Pub98Color, Pub98Fill, Pub98Line, Pub98Shape, Pub98ShapeType, Pub98Table } from './publisher98-types.js';
import type { PubQuill } from './quill.js';
import { readCellEnds } from './tokens.js';

export const EMU = 12700;
const FIRST = 256;
const MAX_DEPTH = 32;
/** Record types. */
export const T = {
	picture: 0x02, object: 0x03, line: 0x04, rectangle: 0x05, shape: 0x06, ellipse: 0x07, textBox: 0x08, control: 0x09, table: 0x0a, group: 0x0f,
	page: 0x14, document: 0x15, borderArt: 0x1f, pictureData: 0x21, reference: 0x22, guides: 0x2c, settings: 0x33, mixedColors: 0x37, publication: 0x47, cellLooks: 0x4e, cells: 0x4f, description: 0x55,
} as const;
const SHAPES: Readonly<Record<number, Pub98ShapeType>> = {
	[T.picture]: 'picture', [T.line]: 'line', [T.rectangle]: 'rectangle', [T.shape]: 'shape', [T.ellipse]: 'ellipse', [T.textBox]: 'textBox', [T.table]: 'table', [T.group]: 'group', [T.object]: 'object', [T.control]: 'formControl',
};

export interface Item {
	readonly id: number;
	readonly owner: number;
	readonly type: number;
	readonly data: Uint8Array;
	readonly view: DataView;
}
export const round = (value: number): number => Math.round(value * 1000) / 1000;
export const need = (item: Item, end: number): void => {
	if (end > item.data.length) throw new PubFormatError('Publisher record is too short');
};

export function readItems(bytes: Uint8Array): Map<number, Item> {
	const view = viewOf(bytes);
	const at = view.getUint32(0x16, true);
	if (view.getUint32(8, true) !== bytes.length || at < 0x20 || at + 8 > bytes.length) throw new PubFormatError('Invalid Publisher Contents header');
	const count = view.getUint16(at, true);
	const end = at + 8 + count * 10;
	if (view.getUint16(at + 4, true) !== FIRST || end - 4 > bytes.length) throw new PubFormatError('Invalid Publisher object directory');
	// Number, owner, position and flags of every object.
	const entries = Array.from({ length: count }, (_, i) => {
		const entry = at + 4 + i * 10;
		return { id: view.getUint16(entry, true), owner: view.getUint16(entry + 2, true), position: view.getUint32(entry + 4, true) };
	});
	const starts = [...new Set(entries.map((entry) => entry.position))].sort((a, b) => a - b);
	const next = new Map(starts.map((start, i) => [start, starts[i + 1] ?? bytes.length]));
	const items = new Map<number, Item>();
	for (const { id, owner, position } of entries) {
		if (position < at + 4 + count * 10 || position + 4 > bytes.length || items.has(id)) throw new PubFormatError('Invalid Publisher directory entry');
		const data = bytes.subarray(position, next.get(position));
		items.set(id, { id, owner, type: data[0]!, data, view: viewOf(data) });
	}
	return items;
}
/** The list at the end of a record: count, room, size of an entry and four unused bytes. */
function listOf(item: Item, size: number): number[] {
	const at = item.data[3]!;
	need(item, at + 10);
	const count = item.view.getUint16(at, true);
	if (item.view.getUint16(at + 4, true) !== size) throw new PubFormatError('Unexpected Publisher list');
	need(item, at + 10 + count * size);
	return Array.from({ length: count }, (_, i) => at + 10 + i * size);
}
export const handles = (item: Item): number[] => listOf(item, 2).map((at) => item.view.getUint16(at, true));

/** Colours that others refer to by number: those of the scheme and those that were tinted or shaded. */
export interface OldPalette {
	readonly scheme: readonly (string | undefined)[];
	/** As the current format stores them. */
	readonly mixed: readonly (number | undefined)[];
}
/** The scheme has colours that are stored as RGB. Others have a value of unknown meaning. */
export function readPalette(items: ReadonlyMap<number, Item>): OldPalette {
	const find = (type: number): Item | undefined => [...items.values()].find((found) => found.type === type);
	const own = (value: number): number | undefined => {
		const color = translateColor(value);
		return color === undefined || color >= SCHEME ? undefined : color;
	};
	const item = find(T.publication);
	const at = item ? item.data[3]! + 10 : 0;
	const scheme = Array.from({ length: item ? 8 : 0 }, (_, i) => {
		const slot = at + 4 * i;
		const color = slot + 4 <= item!.data.length ? own(item!.view.getUint32(slot, true)) : undefined;
		return color === undefined ? undefined : rgbOf(color);
	});
	const list = find(T.mixedColors);
	return { scheme, mixed: list ? listOf(list, 6).map((entry) => own(list.view.getUint32(entry, true))) : [] };
}
const SCHEME = 0x08000000;
const rgbOf = (color: number): string => [0, 8, 16].map((shift) => ((color >>> shift) & 255).toString(16).padStart(2, '0')).join('').toUpperCase();
const storedOf = (rgb: number): number => ((rgb & 255) << 16) | (rgb & 0xff00) | (rgb >>> 16);
/** Fixed colours by the numbers that are stored for them. Publisher shows higher numbers in black. */
const BLACK = '000000';
const PALETTE = (
	'000000 FFFFFF FF0000 00FF00 0000FF FFFF00 00FFFF FF00FF 808080 C0C0C0 800000 008000 000080 808000 ' +
	'008080 800080 FF9933 330033 000099 009900 999900 CC6600 990000 CC99CC 6666FF 66FF66 FFFF66 FFCC99 ' +
	'FF6666 FF9900 0066FF FFCC00 990033 663300 424242 FF9966 993300 FF6600 333300 99CC00 FFFF99 003300 ' +
	'339966 CCFFCC 003366 33CCCC CCFFFF 3366FF 00CCFF 99CCFF 333399 666699 993366 CC99FF 333333 969696'
).split(' ');
/** Per cent of the colour: from 128 on the rest is white, below it is black. */
const FULL = 100;
const TINT = 0x80;
const [OLD_BLACK, OLD_WHITE] = [0, 1];
/** Share of the first colour in patterns 3 to 8, where the other one is the black or the white of the palette. */
const SHARES: Readonly<Record<number, number>> = { 3: 0.8, 4: 0.5, 5: 0.4, 6: 0.3, 7: 0.2, 8: 0.1 };
interface Mixed {
	/** RGB as the current format stores it, or a number of the scheme. */
	readonly base: number;
	/** Undefined for the colour as it is. */
	readonly mix?: { readonly amount: number; readonly toward: 'black' | 'white' };
}
const mixOf = (share: number, white: boolean): NonNullable<Mixed['mix']> => ({ amount: Math.min(255, Math.ceil(share * 255 - 1e-9)) / 255, toward: white ? 'white' : 'black' });
function decode(value: number, palette?: OldPalette): Mixed | undefined {
	const [low, high, level] = [value & 0xffffff, value >>> 24, (value >>> 16) & 255];
	const slot = value & 0xffff;
	const mix = mixOf((level & 0x7f) / FULL, level >= TINT);
	const fixed = (): number => storedOf(parseInt(PALETTE[slot] ?? BLACK, 16));
	const kind = high & 0xe0;
	// A scheme has eight colours. Publisher shows whatever is in memory for a higher number.
	if (kind === 0xc0 && slot > 7) return { base: 0 };
	if (kind === 0xc0) return (level & 0x7f) === FULL ? { base: SCHEME + slot } : { base: SCHEME + slot, mix };
	if (kind === 0x80) return { base: high & 1 ? fixed() : (palette?.mixed[slot] ?? 0), mix };
	if (kind === 0) return { base: fixed() };
	if (kind === 0x20) return { base: low };
	// Publisher opens no file with a mark from 0x40 to 0x7f, and shows the others in black.
	return high < 0x80 ? undefined : { base: 0 };
}
/** The colour of the fill in patterns 3 to 8, which are a pattern no longer but one mixed colour. */
function blend(pattern: number, first: number, back: number, palette: OldPalette): Mixed | undefined {
	const share = SHARES[pattern];
	const [front, behind] = [first, back].map((value) => decode(value, palette));
	if (share === undefined || !front || !behind) return front;
	const plain = (value: number): boolean => value === OLD_BLACK || value === OLD_WHITE;
	if (plain(first)) return { base: behind.base, mix: mixOf(1 - share, first === OLD_WHITE) };
	if (!plain(back)) return front;
	const listed = first >>> 29 === 4;
	if (listed && back === OLD_BLACK) return front;
	return { base: front.base, mix: mixOf(share * (listed ? (front.mix?.amount ?? 1) : 1), back === OLD_WHITE) };
}
function shownAs({ base, mix }: Mixed, palette?: OldPalette): number {
	if (!mix) return base;
	const own = base >= SCHEME ? storedOf(parseInt(palette?.scheme[base - SCHEME] ?? BLACK, 16)) : base;
	const part = (value: number): number => (mix.toward === 'white' ? 255 - Math.round((255 - value) * mix.amount) : Math.round(value * mix.amount));
	return [0, 8, 16].reduce((sum, shift) => sum | (part((own >>> shift) & 255) << shift), 0);
}
/** As the current format stores colours: RGB, or a number of the scheme. */
export function translateColor(value: number, palette?: OldPalette): number | undefined {
	const color = decode(value, palette);
	return color && shownAs(color, palette);
}
function colorFrom(color: Mixed | undefined, palette: OldPalette): Pub98Color | undefined {
	if (!color) return undefined;
	const { base, mix } = color;
	const shown = shownAs(color, palette);
	if (shown < SCHEME) return Object.freeze({ rgb: rgbOf(shown), ...(mix ? { mix: Object.freeze({ ...(base >= SCHEME ? { scheme: base - SCHEME } : { rgb: rgbOf(base) }), ...mix }) } : {}) });
	const slot = shown - SCHEME;
	const rgb = palette.scheme[slot];
	return Object.freeze(rgb ? { scheme: slot, rgb } : { scheme: slot });
}
const colorOf = (value: number, palette: OldPalette): Pub98Color | undefined => colorFrom(decode(value, palette), palette);
/** Whole points; with the high bit set, 1 to 3 stand for the quarters up to 0.75, 4 to 6 for those up to 1.75 and so on. */
const widthOf = (value: number): number => {
	const step = (value & 0x7f) - 1;
	return value & 0x80 && step >= 0 ? Math.floor(step / 3) + ((step % 3) + 1) / 4 : value & 0x7f;
};

const FORM = { number: 0x31, flips: 0x33, adjustments: 0x35, end: 0x3d } as const;
const FLIP = { vertical: 1, horizontal: 2 } as const;
/**
 * How a form is mirrored once its quarter turns, in the next two bits, are
 * taken in. Publisher turns a form with an odd number of them the other way,
 * but shows it in the same frame.
 */
const isOdd = (flips: number): boolean => (flips & 4) !== 0;
function shownFlips(flips: number): number {
	const own = flips & 3;
	return (isOdd(flips) ? ((own & 1) << 1) | (own >> 1) : own) ^ [0, 1, 3, 2][(flips >> 2) & 3]!;
}
const isMirrored = (flips: number): boolean => (flips & 3) === FLIP.vertical || (flips & 3) === FLIP.horizontal;
const LINE_ENDS = 0x41;
const LINE_END = { right: 2, left: 4 } as const;
const arrow = (type: Pub98Arrow['type'], width: Pub98Arrow['width'], length: Pub98Arrow['length']): Pub98Arrow => Object.freeze({ type, width, length });
/**
 * Line ends by their stored number, as Publisher shows them: arrowheads, and
 * tails for the other end. The other even numbers, up to 26 for heads and 46
 * for tails, show nothing; Publisher opens no file with any other number.
 */
const HEADS: Readonly<Record<number, Pub98Arrow>> = {
	2: arrow('triangle', 'medium', 'large'), 4: arrow('triangle', 'medium', 'medium'), 6: arrow('triangle', 'medium', 'small'), 10: arrow('open', 'large', 'large'), 14: arrow('open', 'large', 'medium'),
	16: arrow('triangle', 'medium', 'large'), 18: arrow('triangle', 'medium', 'medium'), 20: arrow('diamond', 'small', 'small'), 22: arrow('stealth', 'medium', 'medium'), 26: arrow('stealth', 'medium', 'small'),
};
const [DIAMOND, WIDE] = [arrow('diamond', 'medium', 'medium'), arrow('diamond', 'large', 'medium')];
const TAILS: Readonly<Record<number, Pub98Arrow>> = { 2: DIAMOND, 10: DIAMOND, 14: arrow('diamond', 'large', 'small'), 20: arrow('diamond', 'small', 'small'), 22: DIAMOND, 26: DIAMOND, 30: WIDE, 32: WIDE, 34: WIDE, 40: DIAMOND };
const BORDER_ART = 0x31;
const NO_ART = 0xfffe;
const BOX = { top: 0x46, bottom: 0x48, left: 0x4a, right: 0x4c, spacing: 0x4e, columns: 0x56, vertical: 0x66 } as const;
/** Entry of the list with the looks of table cells. */
const WHITE = 1;
const LOOK = { size: 45, color: 2, pattern: 10, margins: 11, left: 20, top: 26, right: 32, bottom: 38 } as const;
const FAR = { right: 0x40, bottom: 0x80 } as const;
const VERTICAL = ['top', 'middle', 'bottom'] as const;
const TWIPS = 20;

interface BorderArt {
	readonly name: string;
	readonly picture: Uint8Array;
	readonly pictures: readonly Uint8Array[];
	readonly parts: readonly number[];
	readonly widthsPoints: readonly number[];
}
/** Name, three widths, then the places of the pictures: from the top left corner clockwise around the frame. */
const ART = { name: 2, widths: 0x56, parts: 0x5c, partCount: 8, pictures: 0x6c } as const;
/** Border art by the number shapes use; undefined for one that is damaged. */
function readBorderArts(items: ReadonlyMap<number, Item>): (BorderArt | undefined)[] {
	const item = [...items.values()].find((found) => found.type === T.borderArt);
	if (!item || item.data.length < 0x16) return [];
	const { data, view } = item;
	const count = view.getUint32(4, true);
	const base = 0x16;
	if (count > 1000 || base + (count + 1) * 4 > data.length) return [];
	return Array.from({ length: count }, (_, i) => {
		const [start, end] = [view.getUint32(base + i * 4, true) + base, Math.min(data.length, view.getUint32(base + i * 4 + 4, true) + base)];
		if (start + ART.pictures >= end) return undefined;
		const art = data.subarray(start, end);
		let stop: number = ART.name;
		while (stop < ART.widths && (art[stop] || art[stop + 1])) stop += 2;
		const name = utf16Of(art.subarray(ART.name, stop));
		const words = (at: number, length: number): number[] => Array.from({ length }, (_word, k) => view.getUint16(start + at + 2 * k, true));
		const places = words(ART.parts, ART.partCount);
		const starts = [...new Set(places)].sort((a, b) => a - b);
		if (!name || starts[0] !== ART.pictures || starts.at(-1)! >= art.length) return undefined;
		const pictures = starts.map((from, k) => new Uint8Array(art.subarray(from, starts[k + 1])));
		return { name, picture: pictures[0]!, pictures, parts: places.map((place) => starts.indexOf(place)), widthsPoints: words(ART.widths, 3).map((width) => width / TWIPS) };
	});
}
/** Size of a picture in pixels, the part of it that is shown in EMU, and its pixels per inch. */
const CROP = { width: 0x56, height: 0x5a, left: 0x5e, top: 0x62, right: 0x66, bottom: 0x6a, resolution: 0x6e, end: 0x70 } as const;
const INCH = 914400;
/** Part of a pixel that is lost when places are stored in whole EMU. */
const ROUNDING = 0.001;
/** Layout guides: size of the page, half the gaps, numbers of lines, then a list of places. */
const GUIDES = { width: 4, height: 8, columnGap: 12, rowGap: 16, columns: 20, rows: 22, size: 6 } as const;
/** Text follows the outline of a picture and not its frame. */
const OUTLINE = 8;
const CONTROL = { kind: 0x31, settings: 0x3d } as const;
/** The settings are fields as in the current format, counted from 0 and with texts as plain bytes. */
const currentFields = (fields: readonly PubField[], shift: number): PubField[] =>
	fields.map((field) => ({ ...field, id: field.id + shift, ...(field.type === FT.blob ? { type: FT.text } : {}), ...(field.fields ? { fields: currentFields(field.fields, 0) } : {}) }));

/** A metafile as a file: records from Publisher lack the header that states the size. */
export function pictureOf(data: Uint8Array, frame: { width: number; height: number }): { format: string; data: Uint8Array } | undefined {
	const starts = (...values: number[]): boolean => values.every((value, i) => data[i] === value);
	if (starts(1, 0, 9, 0, 0, 3)) {
		const sides = [frame.width, frame.height].map((side) => Math.max(1, Math.min(0x7fff, Math.round(side * TWIPS))));
		const words = [0xcdd7, 0x9ac6, 0, 0, 0, sides[0]!, sides[1]!, 72 * TWIPS, 0, 0];
		return { format: 'wmf', data: joinBytes([...words, words.reduce((sum, word) => sum ^ word, 0)].map(u16).concat(data)) };
	}
	const format = starts(0xd7, 0xcd, 0xc6, 0x9a) ? 'wmf' : starts(0x89, 0x50, 0x4e, 0x47) ? 'png' : starts(0xff, 0xd8, 0xff) ? 'jpeg' : starts(0x42, 0x4d) ? 'bmp' : undefined;
	return format && { format, data: new Uint8Array(data) };
}

/**
 * Frame of a turned group before its rotation. The file holds the box around
 * what is seen, so the frame follows from the frames of the shapes, turned back.
 */
function turnedFrame(members: readonly Pub98Shape[], angle: number): Pub98Shape['frame'] {
	const back = (-angle * Math.PI) / 180;
	const [cos, sin] = [Math.cos(back), Math.sin(back)];
	const boxes = members.map(({ type, frame, flipHorizontal, rotationDegrees }) => {
		const [x, y] = [frame.x + frame.width / 2, frame.y + frame.height / 2];
		// Lines are stored as they are seen, all others with their own rotation.
		const [halfWidth, halfHeight] = type === 'line'
			? [(frame.width * cos - (flipHorizontal ? -1 : 1) * frame.height * sin) / 2, (frame.width * sin + (flipHorizontal ? -1 : 1) * frame.height * cos) / 2].map(Math.abs)
			: isSideways((rotationDegrees - angle + 720) % 360) ? [frame.height / 2, frame.width / 2] : [frame.width / 2, frame.height / 2];
		const [middleX, middleY] = [x * cos - y * sin, x * sin + y * cos];
		return [middleX - halfWidth!, middleY - halfHeight!, middleX + halfWidth!, middleY + halfHeight!] as const;
	});
	const [left, top] = [Math.min(...boxes.map((box) => box[0])), Math.min(...boxes.map((box) => box[1]))];
	const [width, height] = [Math.max(...boxes.map((box) => box[2])) - left, Math.max(...boxes.map((box) => box[3])) - top];
	const [x, y] = [left + width / 2, top + height / 2];
	return Object.freeze({ x: round(x * cos + y * sin - width / 2), y: round(y * cos - x * sin - height / 2), width: round(width), height: round(height) });
}

export class Reader {
	readonly #items: ReadonlyMap<number, Item>;
	readonly #palette: OldPalette;
	readonly #shift: number;
	readonly #quill: PubQuill;
	readonly #size: { width: number; height: number };
	readonly #arts: readonly (BorderArt | undefined)[];
	readonly #seen = new Set<number>();
	/** Objects that belong to a shape, by its number and their type. */
	readonly #owned: ReadonlyMap<string, Item>;

	constructor(items: ReadonlyMap<number, Item>, palette: OldPalette, shift: number, quill: PubQuill, size: { width: number; height: number }) {
		this.#items = items;
		this.#palette = palette;
		this.#shift = shift;
		this.#quill = quill;
		this.#size = size;
		this.#arts = readBorderArts(items);
		this.#owned = new Map([...items.values()].map((item) => [`${item.owner}/${item.type}`, item]));
	}
	item(id: number): Item {
		const item = this.#items.get(id);
		if (!item) throw new PubFormatError(`Publisher object ${id} is missing`);
		return item;
	}
	/** Guides of a master page. */
	guides(page: number): PubLayoutGuides | undefined {
		const item = this.#owned.get(`${page}/${T.guides}`);
		if (!item) return undefined;
		need(item, 0x18);
		const { view } = item;
		const places = listOf(item, GUIDES.size).map((at) => view.getInt32(at, true));
		const columns = view.getUint16(GUIDES.columns, true);
		if (columns + view.getUint16(GUIDES.rows, true) !== places.length) return undefined;
		const long = (at: number): number => view.getUint32(at, true);
		return guidesFrom(places.slice(0, columns), places.slice(columns), { width: long(GUIDES.width), height: long(GUIDES.height) }, [long(GUIDES.columnGap), long(GUIDES.rowGap)]);
	}
	/** Shapes on a page count from its middle, those beside the pages from the nearest corner. */
	shape(id: number, beside: boolean, depth = 0): Pub98Shape {
		// Every shape lies on one page, so a second visit means a damaged file.
		if (depth > MAX_DEPTH || this.#seen.has(id)) throw new PubFormatError('Publisher shapes are nested in a loop');
		this.#seen.add(id);
		const item = this.item(id);
		const { view } = item;
		need(item, 0x18);
		const [left, top, right, bottom] = [6, 10, 14, 18].map((at) => view.getInt32(at, true) / EMU);
		const far = item.data[0x17]!;
		const [originX, originY] = beside ? [far & FAR.right ? this.#size.width : 0, far & FAR.bottom ? this.#size.height : 0] : [this.#size.width / 2, this.#size.height / 2];
		const type = SHAPES[item.type] ?? 'other';
		const turned = view.getUint16(4, true) % 3600;
		const shows = type === 'textBox' || type === 'table';
		if (shows) need(item, 0x74);
		const members = type === 'group' ? handles(item).map((child) => this.shape(child, beside, depth + 1)) : [];
		if (type === 'shape') need(item, FORM.end);
		const upward = type === 'shape' && UPWARD.includes(view.getUint16(FORM.number, true));
		const flips = type === 'shape' || type === 'line' ? this.#flips(item, type) : 0;
		// A form that is mirrored once ends up on its other side when it is laid down.
		const laid = isMirrored(flips) ? 90 : 270;
		const odd = type === 'shape' && isOdd(view.getUint16(FORM.flips, true));
		const rotation = (((odd ? turned : 3600 - turned) / 10) + (upward ? laid : 0)) % 360;
		// Counted up from 1; 0 stands for no text.
		const story = type === 'textBox' ? view.getUint16(0x58, true) : type === 'table' ? view.getUint16(0x66, true) : 0;
		const chain = type === 'textBox' ? view.getUint16(0x5c, true) : 0;
		// The stored height of a table can lag behind its rows.
		const table = type === 'table' && story ? this.#table(item, story) : undefined;
		const plain = type === 'textBox' || type === 'rectangle' || type === 'ellipse' || type === 'shape' || type === 'line';
		if (plain) need(item, 0x2f + this.#shift);
		const [width, height] = [Math.abs(right! - left!), table ? table.rowHeights.reduce((sum, row) => sum + row, 0) : Math.abs(bottom! - top!)];
		const swap = upward ? (width - height) / 2 : 0;
		return Object.freeze({
			id,
			type,
			...(type === 'shape' ? { form: view.getUint16(FORM.number, true), presetType: PRESETS[view.getUint16(FORM.number, true)] } : {}),
			...this.#description(id),
			frame: rotation && members.length ? turnedFrame(members, rotation) : Object.freeze({
				x: round(Math.min(left!, right!) + originX + swap),
				y: round(Math.min(top!, bottom!) + originY - swap),
				width: round(upward ? height : width),
				height: round(upward ? width : height),
			}),
			rotationDegrees: rotation,
			flipHorizontal: (flips & FLIP.horizontal) !== 0,
			flipVertical: (flips & FLIP.vertical) !== 0,
			...(story ? { storyId: story, ...(chain ? { chainIndex: chain } : type === 'textBox' ? { chainIndex: 0 } : {}) } : {}),
			...(plain && type !== 'line' ? this.#fill(item, 0x20 + this.#shift) : {}),
			...(plain ? (this.#borderArt(item, type).borderArt ? { line: null } : this.#line(item, type)) : {}),
			...(type === 'line' ? this.#ends(item, flips !== 0) : {}),
			...(type === 'textBox' ? this.#box(item) : {}),
			...(type === 'picture' ? this.#picture(id, { width: Math.abs(right! - left!), height: Math.abs(bottom! - top!) }) : {}),
			...(type === 'picture' ? this.#crop(item) : {}),
			wrap: this.#wrap(item, type),
			...(table ? { table } : {}),
			...(type === 'object' ? this.#object(id) : {}),
			...(type === 'formControl' ? this.#control(item) : {}),
			...this.#borderArt(item, type),
			...(type === 'shape' ? this.#adjustments(item) : {}),
			notRead: Object.freeze(this.#rest(item, type)),
			children: Object.freeze(members),
		});
	}
	#flips(item: Item, type: Pub98ShapeType): number {
		if (type === 'line') {
			need(item, LINE_ENDS + 2);
			return item.data[LINE_ENDS]! & 1 ? 0 : FLIP.horizontal;
		}
		need(item, FORM.end);
		return shownFlips(item.view.getUint16(FORM.flips, true));
	}
	#description(id: number): { alternativeText?: string } {
		const item = this.#owned.get(`${id}/${T.description}`);
		if (!item) return {};
		need(item, 0x10);
		const size = item.view.getUint32(8, true);
		if (size % 2) throw new PubFormatError('Invalid Publisher description');
		need(item, 0x10 + size);
		const text = utf16Of(item.data.subarray(0x10, 0x10 + size)).replace(/\0+$/, '');
		return text ? { alternativeText: text } : {};
	}
	#ends(item: Item, mirrored: boolean): { start?: Pub98Arrow; end?: Pub98Arrow } {
		const value = item.view.getUint16(LINE_ENDS, true);
		// One bit each for an arrowhead on the right and on the left. The number of a tail counts only beside one head.
		const [atRight, atLeft] = [(value & LINE_END.right) !== 0, (value & LINE_END.left) !== 0];
		const [head, tail] = [HEADS[(value >> 3) & 31], TAILS[value >> 8]];
		const [left, right] = [atLeft ? head : atRight ? tail : undefined, atRight ? head : atLeft ? tail : undefined];
		const [start, end] = mirrored ? [right, left] : [left, right];
		return { ...(start ? { start } : {}), ...(end ? { end } : {}) };
	}
	#box(item: Item): Pick<Pub98Shape, 'margins' | 'columns' | 'verticalAlignment'> {
		const read = (at: number): number => item.view.getUint16(at, true);
		const margin = (at: number): number => read(at) / TWIPS;
		return {
			margins: Object.freeze({ left: margin(BOX.left), top: margin(BOX.top), right: margin(BOX.right), bottom: margin(BOX.bottom) }),
			columns: Object.freeze({ count: Math.max(1, read(BOX.columns)), spacingPoints: margin(BOX.spacing) }),
			verticalAlignment: VERTICAL[read(BOX.vertical)] ?? 'top',
		};
	}
	#picture(id: number, frame: { width: number; height: number }): Pick<Pub98Shape, 'picture'> {
		const item = this.#owned.get(`${id}/${T.pictureData}`);
		if (!item) return {};
		need(item, 8);
		const size = item.view.getUint32(4, true);
		need(item, 8 + size);
		const picture = pictureOf(item.data.subarray(8, 8 + size), frame);
		return picture ? { picture: Object.freeze(picture) } : {};
	}
	/** Parts of a picture that are cut off. Publisher shows every pixel that is partly inside. */
	#crop(item: Item): Pick<Pub98Shape, 'crop'> {
		if (item.data.length < CROP.end) return {};
		const { view } = item;
		const resolution = view.getUint16(CROP.resolution, true);
		if (!resolution) return {};
		const cut = (low: number, high: number, side: number): [number, number] => {
			const pixels = view.getInt32(side, true);
			if (pixels <= 0) return [0, 0];
			const pixel = (at: number): number => (view.getInt32(at, true) * resolution) / INCH;
			return [Math.floor(pixel(low) + ROUNDING) / pixels, 1 - Math.ceil(pixel(high) - ROUNDING) / pixels];
		};
		const [left, right] = cut(CROP.left, CROP.right, CROP.width);
		const [top, bottom] = cut(CROP.top, CROP.bottom, CROP.height);
		if (![left, top, right, bottom].some((side) => side) || left + right >= 1 || top + bottom >= 1) return {};
		return { crop: Object.freeze({ left, top, right, bottom }) };
	}
	/** As Publisher opens these files: text runs over shapes without a fill. */
	#wrap(item: Item, type: Pub98ShapeType): Pub98Shape['wrap'] {
		if (type === 'picture') return item.data[0x16]! & OUTLINE ? 'through' : 'square';
		if (type === 'line') return 'none';
		return (type === 'rectangle' || type === 'ellipse' || type === 'shape') && item.data[0x28 + this.#shift] === 0 ? 'none' : 'through';
	}
	#object(id: number): Pick<Pub98Shape, 'object'> {
		const item = this.#owned.get(`${id}/${T.reference}`);
		if (!item) return {};
		need(item, 8);
		const reference = readReference(item.data.subarray(8));
		return reference ? { object: Object.freeze(reference) } : {};
	}
	#control(item: Item): { formControl?: PubFormControl } {
		need(item, CONTROL.settings + 4);
		const control = decodeControl(item.view.getUint32(CONTROL.kind, true), currentFields(parseBlock(item.data, CONTROL.settings).fields, 1));
		return control ? { formControl: control } : {};
	}
	#borderArt(item: Item, type: Pub98ShapeType): Pick<Pub98Shape, 'borderArt'> {
		if (type !== 'rectangle' && type !== 'textBox' && type !== 'picture') return {};
		need(item, 0x46);
		const index = item.view.getUint16(BORDER_ART, true);
		const art = index === NO_ART ? undefined : this.#arts[index];
		const [width, color] = [item.data[0x2a + this.#shift]!, item.view.getUint32(0x2b + this.#shift, true)];
		if (!art || !width) return {};
		// The text colour of the scheme and black stand for art in its own colours.
		const own = color && translateColor(color) !== 0x08000000 ? colorOf(color, this.#palette) : undefined;
		return { borderArt: Object.freeze({ ...art, widthPoints: widthOf(width), ...(own ? { color: own } : {}) }) };
	}
	#adjustments(item: Item): Pick<Pub98Shape, 'adjustments' | 'strands'> {
		const { view } = item;
		const at = (place: number): number => view.getInt32(place, true);
		const flips = view.getUint16(FORM.flips, true);
		const form = view.getUint16(FORM.number, true);
		const sides = [Math.abs(at(14) - at(6)), Math.abs(at(18) - at(10))];
		const [width, height] = (isOdd(flips) ? sides.reverse() : sides) as [number, number];
		const handles = placesOf(form, { first: at(FORM.adjustments), second: at(FORM.adjustments + 4), width, height }, isMirrored(flips));
		const values = proportionsOf(form, handles);
		const strands = strandsOf(form, handles);
		return { ...(values ? { adjustments: Object.freeze([...values]) } : {}), ...(strands ? { strands } : {}) };
	}
	#rest(item: Item, type: Pub98ShapeType): string[] {
		const picture = type === 'picture' ? this.#owned.get(`${item.id}/${T.pictureData}`) : undefined;
		const framed = type === 'rectangle' || type === 'textBox' || type === 'table' || type === 'picture';
		if (framed) need(item, BORDER_ART + 2);
		return [
			...(item.data.length > 0x16 && item.data[0x16]! & 1 ? ['shadow'] : []),
			...(picture && holdsDrawing(picture.data) ? ['stored drawing'] : []),
			...(framed && item.view.getUint16(BORDER_ART, true) !== NO_ART && !this.#borderArt(item, type).borderArt ? ['border art'] : []),
		];
	}
	#fill({ data, view }: Item, at: number): Pub98Fill {
		const pattern = data[at + 8]!;
		if (pattern === 0) return { fillColor: null };
		const [first, second] = [view.getUint32(at, true), view.getUint32(at + 4, true)];
		const color = colorFrom(blend(pattern, first, second, this.#palette), this.#palette);
		if (pattern === 2) return color ? { fillColor: color } : {};
		const back = colorOf(second, this.#palette);
		return { pattern, ...(color ? { patternColor: color } : {}), ...(back ? { patternBackColor: back } : {}) };
	}
	#lineOf({ width, color }: { width: number; color: number }): Pub98Line | null {
		const found = colorOf(color, this.#palette);
		return width ? Object.freeze({ widthPoints: widthOf(width), ...(found ? { color: found } : {}) }) : null;
	}
	#line(item: Item, type: Pub98ShapeType): Pick<Pub98Shape, 'line' | 'sideLines'> {
		const read = (at: number): { width: number; color: number } => ({ width: item.data[at]!, color: item.view.getUint32(at + 1, true) });
		const first = read(0x2a + this.#shift);
		if (type === 'rectangle' || type === 'textBox') {
			// The other three sides follow at the same place in both versions.
			need(item, 0x46);
			const sides = [0x35, 0x3b, 0x41].map(read);
			if (sides.some((side) => side.width !== first.width || side.color !== first.color))
				return { sideLines: Object.freeze([first, ...sides].map((side) => this.#lineOf(side))) };
		}
		return { line: this.#lineOf(first) };
	}
	#cellLook(looks: Item | undefined, at: number | undefined): Pub98Fill & Pick<Pub98Cell, 'margins' | 'verticalAlignment' | 'borders'> {
		if (!looks || at === undefined) throw new PubFormatError('Publisher table formatting is missing');
		const { data, view } = looks;
		const [left, top, right, bottom] = [0, 2, 4, 6].map((i) => view.getUint16(at + LOOK.margins + i, true) / TWIPS);
		const border = (side: 'left' | 'top' | 'right' | 'bottom'): { [K in typeof side]?: Pub98Line } => {
			const line = this.#lineOf({ width: data[at + LOOK[side]]!, color: view.getUint32(at + LOOK[side] + 1, true) });
			return line ? { [side]: line } : {};
		};
		return {
			// Publisher writes cells without a fill as white ones, and reads them back as such.
			...(data[at + LOOK.pattern] === 2 && view.getUint32(at + LOOK.color, true) === WHITE ? { fillColor: null } : this.#fill(looks, at + LOOK.color)),
			margins: Object.freeze({ left: left!, top: top!, right: right!, bottom: bottom! }),
			verticalAlignment: VERTICAL[(view.getUint16(at, true) >> 12) & 3] ?? 'top',
			borders: Object.freeze({ ...border('left'), ...border('top'), ...border('right'), ...border('bottom') }),
		};
	}
	#table(item: Item, story: number): Pub98Table {
		const columns = item.view.getUint16(0x50, true);
		const sizes = listOf(item, 8).map((at) => round(item.view.getUint32(at + 4, true) / EMU));
		if (!columns || columns >= sizes.length) throw new PubFormatError('Invalid Publisher table grid');
		const list = this.item(item.view.getUint16(0x6c, true));
		const index = this.#quill.stories.findIndex((found) => found.id === story);
		const base = this.#quill.stories[index]?.start;
		const ends = index < 0 ? undefined : (readCellEnds(this.#quill, index) ?? [this.#quill.stories[index]!.end - base! - 1]);
		if (list.type !== T.cells || !ends || base === undefined) throw new PubFormatError('Publisher table cells are missing');
		const looks = this.#owned.get(`${item.id}/${T.cellLooks}`);
		const looksAt = looks ? listOf(looks, LOOK.size) : [];
		const cells = listOf(list, 11).map((at) => {
			const [row, rowEnd, column, columnEnd] = [2, 3, 4, 5].map((i) => list.data[at + i]!);
			const place = list.view.getUint16(at, true);
			if (rowEnd! < row! || columnEnd! < column! || columnEnd! >= columns || rowEnd! >= sizes.length - columns || place >= ends.length)
				throw new PubFormatError('Invalid Publisher table cell');
			const start = place ? ends[place - 1]! + 1 : 0;
			return Object.freeze({
				row: row!,
				column: column!,
				rowSpan: rowEnd! - row! + 1,
				columnSpan: columnEnd! - column! + 1,
				text: this.#quill.text.slice(base + start, base + ends[place]!),
				start,
				end: ends[place]!,
				...this.#cellLook(looks, looksAt[place]),
			});
		});
		return Object.freeze({
			columnWidths: Object.freeze(sizes.slice(0, columns)),
			rowHeights: Object.freeze(sizes.slice(columns)),
			cells: Object.freeze(cells),
		});
	}
}
