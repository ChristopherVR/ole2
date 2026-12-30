/**
 * Tabs, panels, buttons, column headers and images of the common controls of
 * Windows as plain data, and the rules their controls have for them.
 *
 * @module vba-form-library-items
 */

import { imagePixelSize } from './doc-blip.js';
import { pictureOf, storePicture } from './ppt/edit/control-picture.js';
import { newLibraryItem, PICTURE_CLASS, type LibraryItem, type LibraryListKind } from './vba-form-library-contents.js';
import { checkText, invalid, named, toMetric, toPoints } from './vba-form-values.js';

export const PANEL_STYLES = { text: 0, capsLock: 1, numLock: 2, insert: 3, scrollLock: 4, time: 5, date: 6, kanaLock: 7 } as const;
export const PANEL_ALIGNS = { left: 0, center: 1, right: 2 } as const;
export const PANEL_BEVELS = { none: 0, inset: 1, raised: 2 } as const;
export const PANEL_SIZES = { fixed: 0, spring: 1, contents: 2 } as const;
export const BUTTON_STYLES = { default: 0, check: 1, buttonGroup: 2, separator: 3, placeholder: 4, dropDown: 5 } as const;
export const COLUMN_ALIGNS = { left: 0, right: 1, center: 2 } as const;

interface Keyed {
	/** Name for code; upper and lower case differ, and a number is not a key. */
	readonly key: string;
	readonly tag: string;
}
interface WithImage {
	/** Image of the image list: its number, counted from 1, or its key. */
	readonly image?: number | string;
}
/** A tab of a TabStrip of the common controls. */
export interface VbaLibraryTab extends Keyed, WithImage {
	readonly caption: string;
	readonly tip: string;
}
/** A panel of a StatusBar. */
export interface VbaStatusPanel extends Keyed {
	readonly text: string;
	readonly tip: string;
	/** What the panel shows: its text, the state of a key, the time or the date. */
	readonly style: keyof typeof PANEL_STYLES;
	readonly align: keyof typeof PANEL_ALIGNS;
	readonly bevel: keyof typeof PANEL_BEVELS;
	readonly autoSize: keyof typeof PANEL_SIZES;
	readonly enabled: boolean;
	readonly visible: boolean;
	/** Points. */
	readonly width: number;
	readonly minWidth: number;
	readonly picture?: Uint8Array;
}
/** A line of the menu of a button. */
export interface VbaToolbarMenu extends Keyed {
	readonly text: string;
	readonly enabled: boolean;
	readonly visible: boolean;
}
/** A button of a Toolbar. */
export interface VbaToolbarButton extends Keyed, WithImage {
	readonly caption: string;
	readonly description: string;
	readonly tip: string;
	readonly style: keyof typeof BUTTON_STYLES;
	readonly pressed: boolean;
	/** Neither pressed nor not. */
	readonly mixed: boolean;
	readonly enabled: boolean;
	readonly visible: boolean;
	/** Points, for a placeholder; the control works out the width of other buttons. */
	readonly width: number;
	/** The control shows them for the style `dropDown`. */
	readonly menus: readonly VbaToolbarMenu[];
}
/** A column header of a ListView. */
export interface VbaListColumn extends Keyed, WithImage {
	/** Only characters of the code page of the project. */
	readonly text: string;
	/** Points. */
	readonly width: number;
	/** The first column is always `left`. */
	readonly align: keyof typeof COLUMN_ALIGNS;
}
/** An image of an ImageList. */
export interface VbaListImage extends Keyed {
	/** A bitmap or icon file. A PNG becomes a bitmap when it is stored. */
	readonly picture: Uint8Array;
}
export type VbaLibraryItem = VbaLibraryTab | VbaStatusPanel | VbaToolbarButton | VbaListColumn | VbaListImage;

/** Bits of an item that stand for one setting. */
type Bits = readonly [shift: number, count: number, names?: Readonly<Record<string, number>>];
type BitFields = Readonly<Record<string, Bits>>;
interface Kind {
	readonly texts: readonly string[];
	readonly bits?: BitFields;
	/** Settings with a number of their own; `points` are hundredths of a millimetre. */
	readonly numbers?: Readonly<Record<string, 'points' | Readonly<Record<string, number>>>>;
	readonly image?: true;
	/** What a new item has besides empty texts. */
	readonly fresh: Readonly<Record<string, unknown>>;
	readonly most: number;
}

const MENU: Kind = { texts: ['text', 'key', 'tag'], bits: { enabled: [0, 1], visible: [1, 1] }, fresh: { enabled: true, visible: true }, most: 0x7fff };
const KINDS: Readonly<Record<LibraryListKind, Kind>> = {
	tabs: { texts: ['caption', 'key', 'tag', 'tip'], image: true, fresh: {}, most: 0x7fff },
	panels: {
		texts: ['text', 'key', 'tag', 'tip'],
		bits: { style: [0, 3, PANEL_STYLES], align: [3, 2, PANEL_ALIGNS], bevel: [5, 2, PANEL_BEVELS], enabled: [7, 1], autoSize: [8, 2, PANEL_SIZES], visible: [10, 1] },
		numbers: { width: 'points', minWidth: 'points' },
		fresh: { style: 'text', align: 'left', bevel: 'inset', enabled: true, autoSize: 'fixed', visible: true, width: 72, minWidth: 72 },
		most: 16,
	},
	buttons: {
		texts: ['caption', 'key', 'tag', 'description', 'tip'],
		bits: { enabled: [0, 1], visible: [1, 1], mixed: [2, 1] },
		numbers: { style: BUTTON_STYLES },
		image: true,
		fresh: { enabled: true, visible: true, mixed: false, style: 'default', pressed: false, width: 0 },
		most: 255,
	},
	columns: { texts: ['text', 'key', 'tag'], numbers: { width: 'points', align: COLUMN_ALIGNS }, image: true, fresh: { width: 72, align: 'left' }, most: 0x7fff },
	images: { texts: ['key', 'tag'], fresh: {}, most: 0x7fff },
};
/** What a panel shows that does not have its text. The control works out the time and the date. */
const SHOWN = ['', 'CAPS', 'NUM', 'INS', 'SCRL', '', '', 'KANA'];

const float = new DataView(new ArrayBuffer(4));
const toFloat = (bits: number): number => (float.setUint32(0, bits), float.getFloat32(0));
const fromFloat = (value: number): number => (float.setFloat32(0, value), float.getUint32(0));

// ---- Reading ----

function readItem({ texts, bits = {}, numbers = {}, image }: Kind, item: LibraryItem): Record<string, unknown> {
	const result: Record<string, unknown> = {};
	for (const name of texts) result[name] = item.texts[name] ?? '';
	for (const [name, [shift, count, names]] of Object.entries(bits)) {
		const stored = (item.flags >>> shift) & (2 ** count - 1);
		result[name] = names ? named('', names).read(stored) : stored !== 0;
	}
	for (const [name, kind] of Object.entries(numbers)) result[name] = kind === 'points' ? toPoints(item.numbers[name]!) : named('', kind).read(item.numbers[name]);
	if (image) result['image'] = item.texts['imageKey'] ?? (item.image || undefined);
	if (item.picture) result['picture'] = pictureOf(new Uint8Array([...PICTURE_CLASS, ...item.picture]));
	return result;
}
const frozen = (values: Record<string, unknown>): Record<string, unknown> => Object.freeze(Object.fromEntries(Object.entries(values).filter(([, value]) => value !== undefined)));

export const readLibraryItems = (kind: LibraryListKind, items: readonly LibraryItem[]): readonly Record<string, unknown>[] =>
	Object.freeze(
		items.map((item) => {
			const result = readItem(KINDS[kind], item);
			if (kind === 'buttons') {
				// The value has 16 bits; the control leaves anything in the other half.
				Object.assign(result, { pressed: (item.numbers['value']! & 0xffff) !== 0 && item.numbers['style']! <= BUTTON_STYLES.buttonGroup, width: Math.round(toFloat(item.numbers['width']!) * 100) / 100 });
				result['menus'] = Object.freeze(item.menus.map((menu) => frozen(readItem(MENU, menu))));
			}
			return frozen(result);
		}),
	);

// ---- Changing ----

/** The controls take no key that reads as a number. */
const NUMERIC = /^[\s$(+-]*(?:&h[\da-f]+|&?o[0-7]+|(?=[.,]*\d)[\d.,]+(?:[ed][+-]?\d+)?)[\s$)+-]*$/i;

function writeItem({ texts, bits = {}, numbers = {}, image, fresh }: Kind, given: unknown, what: string, keys: Set<string>, others: readonly string[] = []): { item: LibraryItem; values: Record<string, unknown> } {
	if (typeof given !== 'object' || given === null) return invalid(`${what} must be an object`);
	const values: Record<string, unknown> = { ...fresh, ...Object.fromEntries(Object.entries(given).filter(([, value]) => value !== undefined)) };
	const item = newLibraryItem();
	const known = [...texts, ...Object.keys(bits), ...Object.keys(numbers), ...(image ? ['image'] : []), ...others];
	const unknown = Object.keys(values).find((name) => !known.includes(name));
	if (unknown) invalid(`${what} has no ${unknown}`);
	for (const name of texts) {
		const text = checkText(values[name] ?? '', `${name} of ${what}`);
		if (text) item.texts[name] = text;
	}
	const key = item.texts['key'];
	if (key) {
		if (NUMERIC.test(key)) invalid(`The key ${key} of ${what} is a number, which the control does not take`);
		if (keys.has(key)) invalid(`Two items have the key ${key}`);
		keys.add(key);
	}
	for (const [name, [shift, , names]] of Object.entries(bits)) {
		const value = values[name];
		const stored = names ? named('', names).write(value, `${name} of ${what}`, undefined)! : typeof value === 'boolean' ? Number(value) : invalid(`${name} of ${what} must be true or false`);
		item.flags |= stored << shift;
	}
	for (const [name, kind] of Object.entries(numbers)) item.numbers[name] = kind === 'points' ? points(values[name], `${name} of ${what}`) : named('', kind).write(values[name], `${name} of ${what}`, undefined)!;
	if (image) {
		const value = values['image'];
		if (typeof value === 'string' && value) item.texts['imageKey'] = checkText(value, `image of ${what}`);
		else if (value !== undefined && value !== '') item.image = Number.isInteger(value) && (value as number) >= 0 && (value as number) <= 0x7fff ? (value as number) : invalid(`image of ${what} must be a number from 1, or a key`);
	}
	return { item, values };
}
const points = (value: unknown, name: string): number => (typeof value === 'number' && value >= 0 && value <= 7200 ? toMetric(value) : invalid(`${name} must lie between 0 and 7200 points`));

/** The items that are stored for `given`. `background` fills what a PNG leaves open. */
export function writeLibraryItems(kind: LibraryListKind, given: unknown, background: string): LibraryItem[] {
	const rules = KINDS[kind];
	if (!Array.isArray(given) || given.length > rules.most) return invalid(`${kind} must be a list of at most ${rules.most}`);
	const keys = new Set<string>();
	return given.map((entry: unknown, i) => {
		const what = `${kind}[${i}]`;
		const { item, values } = writeItem(rules, entry, what, keys, kind === 'buttons' ? ['pressed', 'width', 'menus'] : kind === 'panels' || kind === 'images' ? ['picture'] : []);
		if (kind === 'panels') {
			if (!item.numbers['width'] || !item.numbers['minWidth']) invalid(`width and minWidth of ${what} must be more than 0`);
			const shown = SHOWN[item.flags & 7] || (item.flags & 7 ? '' : item.texts['text']);
			if (shown) item.texts['shown'] = shown;
		} else if (kind === 'columns') {
			item.numbers['index'] = i;
			if (i === 0 && item.numbers['align']) invalid('The first column must have align left');
		} else if (kind === 'buttons') {
			const { pressed, width, menus = [] } = values;
			if (typeof pressed !== 'boolean') invalid(`pressed of ${what} must be true or false`);
			if (pressed && item.numbers['style']! > BUTTON_STYLES.buttonGroup) invalid(`A button of the style ${String(values['style'])} cannot be pressed`);
			if (typeof width !== 'number' || !(width >= 0 && width <= 7200)) invalid(`width of ${what} must lie between 0 and 7200 points`);
			Object.assign(item.numbers, { value: Number(pressed), width: fromFloat(width as number) });
			if (!Array.isArray(menus)) return invalid(`menus of ${what} must be a list`);
			const names = new Set<string>();
			item.menus = menus.map((menu: unknown, k) => writeItem(MENU, menu, `menus[${k}] of ${what}`, names).item);
		}
		const { picture } = values;
		if (picture !== undefined && picture !== null) item.picture = storeItemPicture(picture, background, what);
		else if (kind === 'images') invalid(`${what} needs a picture`);
		return item;
	});
}

/** The controls take bitmaps, JPEG, GIF, icons and cursors here, and no metafiles. */
function storeItemPicture(file: unknown, background: string, what: string): Uint8Array {
	const stored = storePicture(file, background).subarray(PICTURE_CLASS.length);
	const size = pictureSize(stored.subarray(8));
	if (!size?.[0] || !size[1]) invalid(`picture of ${what} must be PNG, JPEG, BMP, GIF, ICO or CUR`);
	return stored;
}
/** Pixels of a bitmap or icon file. */
function pictureSize(file: Uint8Array): readonly [number, number] | undefined {
	const [a, b] = file;
	if (a === 0x42 && b === 0x4d) return imagePixelSize(file, 'bmp');
	if (a === 0xff && b === 0xd8) return imagePixelSize(file, 'jpeg');
	if (a === 0x47 && b === 0x49) return [file[6]! | (file[7]! << 8), file[8]! | (file[9]! << 8)];
	return a === 0 && b === 0 ? [file[6]! || 256, file[7]! || 256] : undefined;
}
/** Pixels of the first image, which an ImageList takes for all when it has no size yet. */
export const firstImageSize = (items: readonly LibraryItem[]): readonly [number, number] => (items[0]?.picture && pictureSize(items[0].picture.subarray(8))) ?? [0, 0];
