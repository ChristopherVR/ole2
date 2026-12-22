/**
 * Contents of Publisher 98 and 2000 files: fixed records of a type byte, two
 * sizes, then values at fixed places, found through a directory. The places
 * were learned from documents saved in every format.
 *
 * @module pub/publisher98-shapes
 */

import { FT, joinBytes, parseBlock, PubFormatError, u16, utf16Of, viewOf, type PubField } from './fields.js';
import { decodeControl, type PubFormControl } from './form-controls.js';
import { readReference } from './object-reference.js';
import { holdsDrawing } from './publisher98-drawing.js';
import type { Pub98Arrow, Pub98Cell, Pub98Line, Pub98Shape, Pub98ShapeType, Pub98Table } from './publisher98-types.js';
import type { PubQuill } from './quill.js';
import type { PubColor } from './text-format.js';
import { readCellEnds } from './tokens.js';

export const EMU = 12700;
const FIRST = 256;
const MAX_DEPTH = 32;
/** Record types. */
export const T = {
	picture: 0x02, object: 0x03, line: 0x04, rectangle: 0x05, shape: 0x06, ellipse: 0x07, textBox: 0x08, control: 0x09, table: 0x0a, group: 0x0f,
	page: 0x14, document: 0x15, borderArt: 0x1f, pictureData: 0x21, reference: 0x22, settings: 0x33, publication: 0x47, cellLooks: 0x4e, cells: 0x4f, description: 0x55,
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

/** The scheme: colours that are stored as RGB. Others have a value of unknown meaning. */
export function readScheme(items: ReadonlyMap<number, Item>): (string | undefined)[] {
	const item = [...items.values()].find((found) => found.type === T.publication);
	if (!item) return [];
	const at = item.data[3]! + 10;
	return Array.from({ length: 8 }, (_, i) => {
		const slot = at + 4 * i;
		const color = slot + 4 <= item.data.length ? translateColor(item.view.getUint32(slot, true)) : undefined;
		return color === undefined || color >= 0x08000000 ? undefined : rgbOf(color);
	});
}
const rgbOf = (color: number): string => [0, 8, 16].map((shift) => ((color >>> shift) & 255).toString(16).padStart(2, '0')).join('').toUpperCase();
/** Fixed colours by the numbers that are stored for them; one number was never seen. */
const PALETTE = (
	'000000 FFFFFF FF0000 00FF00 0000FF FFFF00 00FFFF FF00FF 808080 C0C0C0 800000 008000 000080 808000 ' +
	'008080 800080 FF9933 330033 000099 009900 999900 CC6600 990000 CC99CC 6666FF 66FF66 FFFF66 FFCC99 ' +
	'FF6666 FF9900 0066FF FFCC00 990033 663300 - FF9966 993300 FF6600 333300 99CC00 FFFF99 003300 ' +
	'339966 CCFFCC 003366 33CCCC CCFFFF 3366FF 00CCFF 99CCFF 333399 666699 993366 CC99FF 333333'
).split(' ');
/** As the current format stores colours. */
export function translateColor(value: number): number | undefined {
	const [low, high] = [value & 0xffffff, value >>> 24];
	const slot = value & 0xff;
	if ((low & 0xffff00) === 0xe40000 && (high === 0xc0 || high === 0xe0) && slot < 8) return 0x08000000 + slot;
	if (!high) {
		const rgb = parseInt(PALETTE[value] ?? '', 16);
		if (Number.isNaN(rgb)) return undefined;
		return ((rgb & 255) << 16) | (rgb & 0xff00) | (rgb >>> 16);
	}
	return high === 0x20 || high === 0x80 || high === 0x90 ? low : undefined;
}
function colorOf(value: number, scheme: readonly (string | undefined)[]): PubColor | undefined {
	const color = translateColor(value);
	if (color === undefined) return undefined;
	if (color >= 0x08000000) {
		const slot = color & 0xff;
		return Object.freeze(scheme[slot] ? { scheme: slot, rgb: scheme[slot] } : { scheme: slot });
	}
	return Object.freeze({ rgb: rgbOf(color) });
}
/** Whole points; with the high bit set, 1 to 3 stand for the quarters up to 0.75, 4 to 6 for those up to 1.75 and so on. */
const widthOf = (value: number): number => {
	const step = (value & 0x7f) - 1;
	return value & 0x80 && step >= 0 ? Math.floor(step / 3) + ((step % 3) + 1) / 4 : value & 0x7f;
};

/** Forms of the `shape` type by their stored number. */
const FORMS: Readonly<Record<number, string>> = {
	0: 'roundedRectangle', 1: 'rightTriangle', 3: 'upArrow', 4: 'star5', 5: 'heart', 6: 'triangle', 7: 'parallelogram', 9: 'upDownArrow',
	10: 'star16', 11: 'wave', 12: 'diamond', 13: 'trapezoid', 14: 'chevron', 15: 'bentArrow', 16: 'star24', 18: 'pentagon',
	19: 'pentagonArrow', 21: 'uTurnArrow', 22: 'explosion1', 24: 'hexagon', 27: 'notchedCircularArrow', 28: 'explosion2', 29: 'blockArc',
	30: 'octagon', 32: 'cube', 33: 'notchedCircularArrow', 34: 'lightningBolt',
};
/** Forms that point up in the file and to the right in the current format. */
const UPWARD = [14, 19];
const FORM = { number: 0x31, flips: 0x33, adjustments: 0x35, end: 0x3d } as const;
const FLIP = { vertical: 1, horizontal: 2 } as const;
const LINE_ENDS = 0x41;
const arrow = (type: NonNullable<Pub98Arrow['type']>, length: NonNullable<Pub98Arrow['length']>): Pub98Arrow =>
	Object.freeze({ type, width: type === 'open' ? 'large' : type === 'diamond' ? 'small' : 'medium', length });
/** Arrowheads by their stored number. */
const ARROWS: Readonly<Record<number, Pub98Arrow>> = {
	2: arrow('triangle', 'large'), 4: arrow('triangle', 'medium'), 6: arrow('triangle', 'small'), 10: arrow('open', 'large'), 14: arrow('open', 'medium'),
	18: arrow('triangle', 'medium'), 20: arrow('diamond', 'small'), 22: arrow('stealth', 'medium'), 26: arrow('stealth', 'small'),
};
const UNKNOWN_ARROW: Pub98Arrow = Object.freeze({});
const BORDER_ART = 0x31;
const NO_ART = 0xfffe;
const BOX = { top: 0x46, bottom: 0x48, left: 0x4a, right: 0x4c, spacing: 0x4e, columns: 0x56, vertical: 0x66 } as const;
/** Entry of the list with the looks of table cells. */
const WHITE = 1;
const LOOK = { size: 45, color: 2, pattern: 10, margins: 11, left: 20, top: 26, right: 32, bottom: 38 } as const;
const VERTICAL = ['top', 'middle', 'bottom'] as const;
const TWIPS = 20;

interface BorderArt {
	readonly name: string;
	readonly picture: Uint8Array;
}
/** Eight equal parts and one metafile, as every art seen so far has them. */
const ART_PARTS = [...Array.from({ length: 8 }, () => [0x6c, 0]).flat(), 1, 0, 9, 0];
/** Border art by the number shapes use; undefined for one that is not a single repeated picture. */
function readBorderArts(items: ReadonlyMap<number, Item>): (BorderArt | undefined)[] {
	const item = [...items.values()].find((found) => found.type === T.borderArt);
	if (!item || item.data.length < 0x16) return [];
	const { data, view } = item;
	const count = view.getUint32(4, true);
	const base = 0x16;
	if (count > 1000 || base + (count + 1) * 4 > data.length) return [];
	return Array.from({ length: count }, (_, i) => {
		const [start, end] = [view.getUint32(base + i * 4, true) + base, Math.min(data.length, view.getUint32(base + i * 4 + 4, true) + base)];
		if (start + 4 > end) return undefined;
		const art = data.subarray(start, end);
		let stop = 2;
		while (stop + 1 < art.length && (art[stop] || art[stop + 1])) stop += 2;
		const at = art.findIndex((_byte, from) => ART_PARTS.every((byte, k) => art[from + k] === byte));
		const name = utf16Of(art.subarray(2, stop));
		return name && at >= 0 ? { name, picture: new Uint8Array(art.subarray(at + ART_PARTS.length - 4)) } : undefined;
	});
}
const CONTROL = { kind: 0x31, settings: 0x3d } as const;
/** The settings are fields as in the current format, counted from 0 and with texts as plain bytes. */
const currentFields = (fields: readonly PubField[], shift: number): PubField[] =>
	fields.map((field) => ({ ...field, id: field.id + shift, ...(field.type === FT.blob ? { type: FT.text } : {}), ...(field.fields ? { fields: currentFields(field.fields, 0) } : {}) }));

/** Where the handles of a form lie by default, as parts of its sides. */
const HANDLES: Readonly<Record<number, readonly number[]>> = {
	3: [0.75, 0.75], 6: [0.5], 7: [0.25], 9: [0.8, 0.75], 13: [0.75], 14: [0.75], 19: [0.75], 24: [0.25], 27: [0.9375], 29: [0.75, 0.5], 30: [0.7929], 32: [0.75], 33: [0.9375],
};
const ROUNDED = 0;
/** Forms whose one handle is the same part of the width in both formats. */
const ALONG_WIDTH = [6, 7, 24];
const UNIT = 21600;
const DEFAULT_ROUNDING = 3600;
const close = (value: number, wanted: number, side: number): boolean => Math.abs(value - wanted) <= side * 0.005;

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
	const boxes = members.map(({ frame }) => {
		const [x, y] = [frame.x + frame.width / 2, frame.y + frame.height / 2];
		const [left, top] = [x * cos - y * sin - frame.width / 2, x * sin + y * cos - frame.height / 2];
		return [left, top, left + frame.width, top + frame.height] as const;
	});
	const [left, top] = [Math.min(...boxes.map((box) => box[0])), Math.min(...boxes.map((box) => box[1]))];
	const [width, height] = [Math.max(...boxes.map((box) => box[2])) - left, Math.max(...boxes.map((box) => box[3])) - top];
	const [x, y] = [left + width / 2, top + height / 2];
	return Object.freeze({ x: round(x * cos + y * sin - width / 2), y: round(y * cos - x * sin - height / 2), width: round(width), height: round(height) });
}

export class Reader {
	readonly #items: ReadonlyMap<number, Item>;
	readonly #scheme: readonly (string | undefined)[];
	readonly #shift: number;
	readonly #quill: PubQuill;
	readonly #size: { width: number; height: number };
	readonly #arts: readonly (BorderArt | undefined)[];
	readonly #seen = new Set<number>();
	/** Objects that belong to a shape, by its number and their type. */
	readonly #owned: ReadonlyMap<string, Item>;

	constructor(items: ReadonlyMap<number, Item>, scheme: readonly (string | undefined)[], shift: number, quill: PubQuill, size: { width: number; height: number }) {
		this.#items = items;
		this.#scheme = scheme;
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
	/** `centre` is the horizontal place on the page that positions count from. */
	shape(id: number, centre: number, depth = 0): Pub98Shape {
		// Every shape lies on one page, so a second visit means a damaged file.
		if (depth > MAX_DEPTH || this.#seen.has(id)) throw new PubFormatError('Publisher shapes are nested in a loop');
		this.#seen.add(id);
		const item = this.item(id);
		const { view } = item;
		need(item, 0x16);
		const [left, top, right, bottom] = [6, 10, 14, 18].map((at) => view.getInt32(at, true) / EMU);
		const type = SHAPES[item.type] ?? 'other';
		const turned = view.getUint16(4, true) % 3600;
		const shows = type === 'textBox' || type === 'table';
		if (shows) need(item, 0x74);
		const members = type === 'group' ? handles(item).map((child) => this.shape(child, centre, depth + 1)) : [];
		if (type === 'shape') need(item, FORM.end);
		const upward = type === 'shape' && UPWARD.includes(view.getUint16(FORM.number, true));
		const rotation = (((3600 - turned) / 10) + (upward ? 270 : 0)) % 360;
		// Counted up from 1; 0 stands for no text.
		const story = type === 'textBox' ? view.getUint16(0x58, true) : type === 'table' ? view.getUint16(0x66, true) : 0;
		const chain = type === 'textBox' ? view.getUint16(0x5c, true) : 0;
		// The stored height of a table can lag behind its rows.
		const table = type === 'table' && story ? this.#table(item, story) : undefined;
		const plain = type === 'textBox' || type === 'rectangle' || type === 'ellipse' || type === 'shape' || type === 'line';
		if (plain) need(item, 0x2f + this.#shift);
		const flips = type === 'shape' || type === 'line' ? this.#flips(item, type) : 0;
		const [width, height] = [Math.abs(right! - left!), table ? table.rowHeights.reduce((sum, row) => sum + row, 0) : Math.abs(bottom! - top!)];
		const swap = upward ? (width - height) / 2 : 0;
		return Object.freeze({
			id,
			type,
			...(type === 'shape' ? { presetType: FORMS[view.getUint16(FORM.number, true)] } : {}),
			...this.#description(id),
			frame: rotation && members.length ? turnedFrame(members, rotation) : Object.freeze({
				x: round(Math.min(left!, right!) + centre + swap),
				y: round(Math.min(top!, bottom!) + this.#size.height / 2 - swap),
				width: round(upward ? height : width),
				height: round(upward ? width : height),
			}),
			rotationDegrees: rotation,
			flipHorizontal: (flips & FLIP.horizontal) !== 0,
			flipVertical: (flips & FLIP.vertical) !== 0,
			...(story ? { storyId: story, ...(chain ? { chainIndex: chain } : type === 'textBox' ? { chainIndex: 0 } : {}) } : {}),
			...(plain && type !== 'line' ? this.#fill(item) : {}),
			...(plain ? (this.#borderArt(item, type).borderArt ? { line: null } : this.#line(item, type)) : {}),
			...(type === 'line' ? this.#ends(item, flips !== 0) : {}),
			...(type === 'textBox' ? this.#box(item) : {}),
			...(type === 'picture' ? this.#picture(id, { width: Math.abs(right! - left!), height: Math.abs(bottom! - top!) }) : {}),
			...(table ? { table } : {}),
			...(type === 'object' ? this.#object(id) : {}),
			...(type === 'formControl' ? this.#control(item) : {}),
			...this.#borderArt(item, type),
			...(type === 'shape' ? this.#adjustments(item, Math.abs(right! - left!) * EMU, Math.abs(bottom! - top!) * EMU) : {}),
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
		return item.view.getUint16(FORM.flips, true);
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
		// The ends are stored as the left and the right one.
		const [left, right] = [(value >> 8) & 31, (value >> 3) & 31].map((code) => (code ? (ARROWS[code] ?? UNKNOWN_ARROW) : undefined));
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
		const own = color && translateColor(color) !== 0x08000000 ? colorOf(color, this.#scheme) : undefined;
		return { borderArt: Object.freeze({ ...art, widthPoints: widthOf(width), ...(own ? { color: own } : {}) }) };
	}
	/** Undefined adjustments stand for the default; `null` for handles that cannot be translated. */
	#handles(item: Item, width: number, height: number): readonly number[] | null | undefined {
		const form = item.view.getUint16(FORM.number, true);
		const [first, second] = [item.view.getInt32(FORM.adjustments, true), item.view.getInt32(FORM.adjustments + 4, true)];
		if (!first && !second && form !== ROUNDED) return undefined;
		if (form === ROUNDED) {
			const side = Math.min(width, height);
			const value = side ? Math.round((1 - first / side) * UNIT) : DEFAULT_ROUNDING;
			return Math.abs(value - DEFAULT_ROUNDING) < 60 ? undefined : value >= 0 && value <= UNIT / 2 ? [value] : null;
		}
		const parts = HANDLES[form];
		if (!parts) return null;
		// Forms that point down or sideways are stored with their sides exchanged.
		if ([[width, height], [height, width]].some(([a, b]) => close(first, parts[0]! * a!, a!) && close(second, (parts[1] ?? 0) * b!, b!))) return undefined;
		return ALONG_WIDTH.includes(form) && width && first >= 0 && first <= width ? [Math.round((first / width) * UNIT)] : null;
	}
	#adjustments(item: Item, width: number, height: number): Pick<Pub98Shape, 'adjustments'> {
		const values = this.#handles(item, width, height);
		return values ? { adjustments: Object.freeze(values) } : {};
	}
	#rest(item: Item, type: Pub98ShapeType): string[] {
		const picture = type === 'picture' ? this.#owned.get(`${item.id}/${T.pictureData}`) : undefined;
		const framed = type === 'rectangle' || type === 'textBox' || type === 'table' || type === 'picture';
		if (framed) need(item, BORDER_ART + 2);
		return [
			...(item.data.length > 0x16 && item.data[0x16]! & 1 ? ['shadow'] : []),
			...(picture && holdsDrawing(picture.data) ? ['stored drawing'] : []),
			...(framed && item.view.getUint16(BORDER_ART, true) !== NO_ART && !this.#borderArt(item, type).borderArt ? ['border art'] : []),
			...(type === 'shape' && this.#handles(item, item.view.getInt32(14, true) - item.view.getInt32(6, true), item.view.getInt32(18, true) - item.view.getInt32(10, true)) === null ? ['adjusted form'] : []),
		];
	}
	#fill(item: Item): Pick<Pub98Shape, 'fillColor' | 'patternColor' | 'patternBackColor' | 'pattern'> {
		const pattern = item.data[0x28 + this.#shift];
		if (pattern === 0) return { fillColor: null };
		const color = colorOf(item.view.getUint32(0x20 + this.#shift, true), this.#scheme);
		if (pattern === 2) return color ? { fillColor: color } : {};
		const back = colorOf(item.view.getUint32(0x24 + this.#shift, true), this.#scheme);
		return { ...(pattern === undefined ? {} : { pattern }), ...(color ? { patternColor: color } : {}), ...(back ? { patternBackColor: back } : {}) };
	}
	#lineOf({ width, color }: { width: number; color: number }): Pub98Line | null {
		const found = colorOf(color, this.#scheme);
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
	#cellLook(looks: Item | undefined, at: number | undefined): Pick<Pub98Cell, 'fillColor' | 'margins' | 'verticalAlignment' | 'borders'> {
		if (!looks || at === undefined) throw new PubFormatError('Publisher table formatting is missing');
		const { data, view } = looks;
		const color = colorOf(view.getUint32(at + LOOK.color, true), this.#scheme);
		const pattern = data[at + LOOK.pattern];
		const [left, top, right, bottom] = [0, 2, 4, 6].map((i) => view.getUint16(at + LOOK.margins + i, true) / TWIPS);
		const border = (side: 'left' | 'top' | 'right' | 'bottom'): { [K in typeof side]?: Pub98Line } => {
			const line = this.#lineOf({ width: data[at + LOOK[side]]!, color: view.getUint32(at + LOOK[side] + 1, true) });
			return line ? { [side]: line } : {};
		};
		return {
			// Publisher writes cells without a fill as white ones, and reads them back as such.
			...(pattern === 0 || view.getUint32(at + LOOK.color, true) === WHITE ? { fillColor: null } : pattern === 2 && color ? { fillColor: color } : {}),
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
