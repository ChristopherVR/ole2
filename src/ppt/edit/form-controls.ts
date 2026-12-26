/**
 * State of the ActiveX controls of Microsoft Forms ([MS-OFORMS] 2.2). Each
 * stream holds a mask of the properties that differ from their defaults, the
 * short values, the long ones, and then pictures and the font.
 *
 * @module ppt/edit/form-controls
 */

import { EmfCanvas, textWidth, type Point } from '../../chart-picture/emf-canvas.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { alignOf, changeAlign, changeFont, fontOf, readText, writeText, type PptControlFont, type PptControlTextAlign, type TextState } from './control-font.js';
import { bitmapOf, type Bitmap, isPreview, pictureOf, storedPictureSize, storeMouseIcon, storePicture } from './control-picture.js';
import { viewOf } from './record-node.js';
import { refuse } from './text-body.js';
import { rgbOf } from './text-styles.js';

/** Bytes a value takes; `text` keeps its length here and its characters behind the short values. */
type Kind = 1 | 2 | 4 | 'text' | 'size' | 'flag';
type Field = readonly [name: string, bit: number, kind: Kind];

const BUTTON: readonly Field[] = [
	['textColor', 0, 4],
	['fillColor', 1, 4],
	['bits', 2, 4],
	['caption', 3, 'text'],
	['picturePosition', 4, 4],
	['size', 5, 'size'],
	['pointer', 6, 1],
	['picture', 7, 2],
	['accelerator', 8, 2],
	['takeFocus', 9, 'flag'],
	['mouseIcon', 10, 2],
];
const LABEL: readonly Field[] = [
	...BUTTON.slice(0, 7),
	['borderColor', 7, 4],
	['borderStyle', 8, 2],
	['effect', 9, 2],
	['picture', 10, 2],
	['accelerator', 11, 2],
	['mouseIcon', 12, 2],
];
/** Text boxes, lists and the buttons that keep a state share one form with a mask of 64 bits. */
const MORPH: readonly Field[] = [
	['bits', 0, 4],
	['fillColor', 1, 4],
	['textColor', 2, 4],
	['maxLength', 3, 4],
	['borderStyle', 4, 1],
	['scrollBars', 5, 1],
	['style', 6, 1],
	['pointer', 7, 1],
	['size', 8, 'size'],
	['passwordChar', 9, 2],
	['listWidth', 10, 4],
	['boundColumn', 11, 2],
	['textColumn', 12, 2],
	['columnCount', 13, 2],
	['listRows', 14, 2],
	['columnInfo', 15, 2],
	['matchEntry', 16, 1],
	['listStyle', 17, 1],
	['dropButtonWhen', 18, 1],
	['dropButtonStyle', 20, 1],
	['multiSelect', 21, 1],
	['value', 22, 'text'],
	['caption', 23, 'text'],
	['picturePosition', 24, 4],
	['borderColor', 25, 4],
	['effect', 26, 4],
	['mouseIcon', 27, 2],
	['picture', 28, 2],
	['accelerator', 29, 2],
	['reserved', 31, 'flag'],
	['groupName', 32, 'text'],
];
const RANGE: readonly Field[] = [
	['textColor', 0, 4],
	['fillColor', 1, 4],
	['bits', 2, 4],
	['size', 3, 'size'],
];
const SPIN: readonly Field[] = [
	...RANGE,
	['min', 5, 4],
	['max', 6, 4],
	['position', 7, 4],
	['previousEnabled', 8, 4],
	['nextEnabled', 9, 4],
	['smallChange', 10, 4],
	['orientation', 11, 4],
	['delay', 12, 4],
	['mouseIcon', 13, 2],
	['pointer', 14, 1],
];
const SCROLL: readonly Field[] = [
	...RANGE,
	['pointer', 4, 1],
	['min', 5, 4],
	['max', 6, 4],
	['position', 7, 4],
	['previousEnabled', 9, 4],
	['nextEnabled', 10, 4],
	['smallChange', 11, 4],
	['largeChange', 12, 4],
	['orientation', 13, 4],
	['proportionalThumb', 14, 2],
	['delay', 15, 4],
	['mouseIcon', 16, 2],
];
const IMAGE: readonly Field[] = [
	['autoSize', 2, 'flag'],
	['borderColor', 3, 4],
	['fillColor', 4, 4],
	['borderStyle', 5, 1],
	['pointer', 6, 1],
	['pictureSizeMode', 7, 1],
	['effect', 8, 1],
	['size', 9, 'size'],
	['picture', 10, 2],
	['pictureAlignment', 11, 1],
	['tiling', 12, 'flag'],
	['bits', 13, 4],
	['mouseIcon', 14, 2],
];

/** Where a picture stands and the caption next to it. */
const POSITIONS = {
	leftTop: 0x00020000,
	leftCenter: 0x00050003,
	leftBottom: 0x00080006,
	rightTop: 0x00000002,
	rightCenter: 0x00030005,
	rightBottom: 0x00060008,
	aboveLeft: 0x00060000,
	aboveCenter: 0x00070001,
	aboveRight: 0x00080002,
	belowLeft: 0x00000006,
	belowCenter: 0x00010007,
	belowRight: 0x00020008,
	center: 0x00040004,
} as const;
const SIZE_MODES = { clip: 0, stretch: 1, zoom: 3 } as const;
const PICTURE_ALIGN = { topLeft: 0, topRight: 1, center: 2, bottomLeft: 3, bottomRight: 4 } as const;
export type PptControlPicturePosition = keyof typeof POSITIONS;
export type PptControlPictureSizeMode = keyof typeof SIZE_MODES;
export type PptControlPictureAlign = keyof typeof PICTURE_ALIGN;
const CUSTOM_POINTER = 99;

const ENABLED = 0x2;
const LOCKED = 0x4;
const WORD_WRAP = 0x800000;
const MULTI_LINE = 0x80000000;
const COMPRESSED = 0x80000000;
const MAX_TEXT = 30000;

interface ControlClass {
	readonly name: string;
	readonly clsid: string;
	readonly fields: readonly Field[];
	/** Flags a control has while it stores none. */
	readonly bits: number;
	/** Values of a new control. */
	readonly initial: Readonly<Record<string, number | string>>;
}
const MORPH_BUTTON = 0x2c80081b;
const MORPH_TEXT = 0x2c80481b;
const CLASSES = {
	commandButton: { name: 'CommandButton', clsid: '403205d769cecd11a77700dd01143c57', fields: BUTTON, bits: 0x1b, initial: {} },
	label: { name: 'Label', clsid: '239e8c97b0d4ce11bf2d00aa003f40d0', fields: LABEL, bits: 0x1b, initial: { textColor: 0x80000008, fillColor: 0x80000005 } },
	textBox: { name: 'TextBox', clsid: '101dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_TEXT, initial: { bits: MORPH_TEXT } },
	checkBox: { name: 'CheckBox', clsid: '401dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_BUTTON, initial: { style: 4, value: '0' } },
	optionButton: { name: 'OptionButton', clsid: '501dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_BUTTON, initial: { style: 5, value: '0' } },
	toggleButton: { name: 'ToggleButton', clsid: '601dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_BUTTON, initial: { fillColor: 0x8000000f, textColor: 0x80000012, style: 6, value: '0' } },
	comboBox: { name: 'ComboBox', clsid: '301dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_TEXT, initial: { bits: MORPH_TEXT, style: 3, matchEntry: 1, dropButtonWhen: 2 } },
	listBox: { name: 'ListBox', clsid: '201dd28b42ecce119e0d00aa006002f3', fields: MORPH, bits: MORPH_BUTTON, initial: { scrollBars: 3, style: 2 } },
	spinButton: { name: 'SpinButton', clsid: 'b06f1779f2b7ce1197ef00aa006d2776', fields: SPIN, bits: 0x1b, initial: { orientation: 0xffffffff } },
	scrollBar: { name: 'ScrollBar', clsid: 'e081d1df2f5ece11a44900aa004a803d', fields: SCROLL, bits: 0x1b, initial: { orientation: 0xffffffff } },
	image: { name: 'Image', clsid: '4192594c26691b10999200000b65c6f9', fields: IMAGE, bits: 0x1b, initial: {} },
} as const satisfies Record<string, ControlClass>;

export type PptControlType = keyof typeof CLASSES;
export const pptControlTypes = (): PptControlType[] => Object.keys(CLASSES) as PptControlType[];
export const isControlType = (type: string): type is PptControlType => Object.hasOwn(CLASSES, type);
export const controlClass = (type: PptControlType): ControlClass => CLASSES[type];
/** Kind of control behind a class name such as `Forms.TextBox.1`, or behind a class identifier when there is no name. */
export const controlType = (progId: string | undefined, clsid?: string): PptControlType | undefined =>
	pptControlTypes().find((type) => (progId === undefined ? clsid === CLASSES[type].clsid : progId === `Forms.${CLASSES[type].name}.1`));
const SIZES: Partial<Record<PptControlType, readonly [width: number, height: number]>> = {
	commandButton: [72, 24],
	listBox: [96, 60],
	spinButton: [13.5, 27],
	scrollBar: [13.5, 72],
	image: [72, 72],
};
/** Points a new control takes when nobody says otherwise. */
export const controlSize = (type: PptControlType): readonly [width: number, height: number] => SIZES[type] ?? [96, 24];

const TEXT_TYPES: readonly PptControlType[] = ['textBox', 'comboBox'];
const STATE_TYPES: readonly PptControlType[] = ['checkBox', 'optionButton', 'toggleButton'];
const RANGE_TYPES: readonly PptControlType[] = ['spinButton', 'scrollBar'];

/** What an ActiveX control of Microsoft Forms shows and holds. */
export interface PptControl {
	readonly type: PptControlType;
	/** Words on a button, label, check box, option button or toggle button. */
	readonly caption?: string;
	/** Content of a text box or combo box. */
	readonly text?: string;
	/** State of a check box, option button or toggle button; undefined when neither on nor off. */
	readonly checked?: boolean;
	/** Position and limits of a spin button or scroll bar. */
	readonly value?: number;
	readonly min?: number;
	readonly max?: number;
	readonly enabled: boolean;
	/** Whether the user can change the content; labels and other controls without content have no lock. */
	readonly locked?: boolean;
	readonly multiLine?: boolean;
	/** Longest text a text box or combo box takes; undefined without a limit. */
	readonly maxLength?: number;
	/** Option buttons with the same name switch each other off. */
	readonly groupName?: string;
	/** RRGGBB; undefined for the control's own or a system colour. */
	readonly textColor?: string;
	readonly fillColor?: string;
	/** Font of the text a control shows. */
	readonly font?: PptControlFont;
	readonly textAlign?: PptControlTextAlign;
	/** Picture on a button, label, check box or image: a BMP, JPEG, GIF, ICO, EMF or placeable WMF file. */
	readonly picture?: Uint8Array;
	/** Place of the picture next to the caption; undefined for the usual one, above it. */
	readonly picturePosition?: PptControlPicturePosition;
	/** How an image control fits its picture, places it and repeats it; undefined for the usual clipped picture in the centre. */
	readonly pictureSizeMode?: PptControlPictureSizeMode;
	readonly pictureAlign?: PptControlPictureAlign;
	readonly pictureTiling?: boolean;
	/** Mouse pointer above the control: an ICO or CUR file. */
	readonly mouseIcon?: Uint8Array;
}
/** Pictures may also be PNG files, which are stored as bitmaps. `null` removes a picture, and gives back the usual font. */
export interface PptControlChange extends Partial<Omit<PptControl, 'type' | 'font' | 'picture' | 'mouseIcon'>> {
	readonly font?: Partial<PptControlFont> | null;
	readonly picture?: Uint8Array | null;
	readonly mouseIcon?: Uint8Array | null;
}

/** Stored values of a control, for a codec that knows more of them than `PptControl` shows. */
export interface PptControlState {
	values: Map<string, number | string | Uint8Array>;
	/** Pictures and the font. */
	rest: Uint8Array;
}
const maskSize = (type: PptControlType): number => (CLASSES[type].fields === MORPH ? 8 : 4);
const align = (at: number, size: number): number => Math.ceil(at / size) * size;

export function decodeControlState(type: PptControlType, data: Uint8Array): PptControlState {
	const view = viewOf(data);
	const fields = CLASSES[type].fields;
	const start = 4 + maskSize(type);
	if (data.length < start || view.getUint16(0, true) !== 0x0200) refuse('Control has an unknown state');
	const end = 4 + view.getUint16(2, true);
	if (end > data.length || end < start) refuse('Control state is damaged');
	const masks = [view.getUint32(4, true), start === 12 ? view.getUint32(8, true) : 0];
	const present = fields.filter(([, bit]) => (masks[bit >> 5]! >>> (bit & 31)) & 1);
	const known = fields.reduce((sum, [, bit]) => sum + 2 ** bit, 0);
	const stored = masks[0]! + masks[1]! * 2 ** 32;
	if (present.reduce((sum, [, bit]) => sum + 2 ** bit, 0) !== stored || stored > known) refuse('Control state has unknown values');
	let at = start;
	const take = (size: number): number => {
		const from = align(at, Math.min(size, 4));
		if (from + size > end) refuse('Control state is damaged');
		at = from + size;
		return from;
	};
	const values: PptControlState['values'] = new Map();
	for (const [name, , kind] of present) {
		if (kind === 'flag' || kind === 'size') continue;
		const size = kind === 'text' ? 4 : kind;
		const from = take(size);
		values.set(name, size === 4 ? view.getUint32(from, true) : size === 2 ? view.getUint16(from, true) : data[from]!);
	}
	at = align(at, 4);
	for (const [name, , kind] of present) {
		if (kind === 'flag') values.set(name, 1);
		if (kind === 'size') {
			const from = take(8);
			values.set(name, new Uint8Array(data.subarray(from, from + 8)));
		}
		if (kind !== 'text') continue;
		const length = values.get(name) as number;
		const count = length % COMPRESSED;
		if (count > end - at) refuse('Control state is damaged');
		const from = align(at, 4);
		at = from + count;
		if (at > end) refuse('Control state is damaged');
		const wide = length < COMPRESSED;
		let text = '';
		for (let i = 0; i + (wide ? 1 : 0) < count; i += wide ? 2 : 1) text += String.fromCharCode(wide ? view.getUint16(from + i, true) : data[from + i]!);
		values.set(name, text);
	}
	return { values, rest: new Uint8Array(data.subarray(end)) };
}
export function encodeControlState(type: PptControlType, { values, rest }: PptControlState): Uint8Array {
	const masks = [0, 0];
	const short = new ByteWriter();
	const long = new ByteWriter();
	const pad = (w: ByteWriter, size: number): void => {
		while (w.size % size) w.u8(0);
	};
	for (const [name, bit, kind] of CLASSES[type].fields) {
		const value = values.get(name);
		if (value === undefined) continue;
		masks[bit >> 5] = (masks[bit >> 5]! | (1 << (bit & 31))) >>> 0;
		if (value instanceof Uint8Array) long.bytes(value);
		else if (typeof value === 'string') {
			const wide = /[^\u0000-\u00ff]/u.test(value);
			const bytes = wide ? new ByteWriter().utf16(value).toBytes() : Uint8Array.from(value, (char) => char.charCodeAt(0));
			pad(short, 4);
			short.u32(wide ? bytes.length : COMPRESSED + bytes.length);
			long.bytes(bytes);
			pad(long, 4);
		} else if (kind !== 'flag') {
			pad(short, kind as number);
			if (kind === 4) short.u32(value);
			else if (kind === 2) short.u16(value);
			else short.u8(value);
		}
	}
	pad(short, 4);
	const wide = maskSize(type) === 8;
	const size = maskSize(type) + short.size + long.size;
	if (size > 0xffff) refuse('Control holds too much text');
	const w = new ByteWriter().u16(0x0200).u16(size).u32(masks[0]!);
	if (wide) w.u32(masks[1]!);
	return w.bytes(short.toBytes()).bytes(long.toBytes()).bytes(rest).toBytes();
}

type PictureName = 'picture' | 'mouseIcon';
interface Rest {
	pictures: Map<PictureName, Uint8Array>;
	text: TextState | undefined;
	/** The font as it is stored, and bytes that nothing describes. */
	stored: Uint8Array;
	tail: Uint8Array;
}
/** The parts behind the values; undefined when they are of another form. */
function splitRest(type: PptControlType, { values, rest }: PptControlState): Rest | undefined {
	const pictures: Rest['pictures'] = new Map();
	let at = 0;
	// Pictures stand in the order of their values.
	for (const [name] of CLASSES[type].fields) {
		if ((name !== 'picture' && name !== 'mouseIcon') || !values.has(name)) continue;
		const size = storedPictureSize(rest, at);
		if (size === undefined) return undefined;
		pictures.set(name, rest.subarray(at, at + size));
		at += size;
	}
	const text = HAS_FONT(type) ? readText(rest.subarray(at)) : undefined;
	if (!text && HAS_FONT(type) && at < rest.length) return undefined;
	const end = at + (text?.size ?? 0);
	return { pictures, text: text?.state, stored: rest.subarray(at, end), tail: rest.subarray(end) };
}
function joinRest(type: PptControlType, { pictures, stored, tail }: Rest): Uint8Array {
	const w = new ByteWriter();
	for (const [name] of CLASSES[type].fields) {
		const picture = pictures.get(name as PictureName);
		if (picture) w.bytes(picture);
	}
	return w.bytes(stored).bytes(tail).toBytes();
}
const nameOf = <T extends string>(names: Readonly<Record<T, number>>, value: unknown): T | undefined =>
	(Object.keys(names) as T[]).find((name) => names[name] === value);
const valueOf = <T extends string>(names: Readonly<Record<T, number>>, name: unknown, property: string): number =>
	typeof name === 'string' && Object.hasOwn(names, name) ? names[name as T] : refuse(`Control ${property} must be one of ${Object.keys(names).join(', ')}`);

/** Properties that a kind of control has. */
function properties(type: PptControlType): ReadonlySet<keyof PptControlChange> {
	const has = (name: string): boolean => CLASSES[type].fields.some(([field]) => field === name);
	const text = TEXT_TYPES.includes(type);
	const state = STATE_TYPES.includes(type);
	const range = RANGE_TYPES.includes(type);
	const image = type === 'image';
	const caption = state || type === 'commandButton' || type === 'label';
	const all: ReadonlyArray<readonly [keyof PptControlChange, boolean]> = [
		['caption', caption],
		['text', text],
		['checked', state],
		['value', range],
		['min', range],
		['max', range],
		['enabled', true],
		['locked', type === 'commandButton' || text || state || type === 'listBox'],
		['multiLine', type === 'textBox'],
		['maxLength', text],
		['groupName', type === 'checkBox' || type === 'optionButton'],
		['textColor', has('textColor')],
		['fillColor', has('fillColor')],
		['font', HAS_FONT(type)],
		['textAlign', HAS_FONT(type)],
		['picture', caption || image],
		['picturePosition', caption],
		['pictureSizeMode', image],
		['pictureAlign', image],
		['pictureTiling', image],
		['mouseIcon', true],
	];
	return new Set(all.flatMap(([name, own]) => (own ? [name] : [])));
}

export function readControl(type: PptControlType, data: Uint8Array): PptControl {
	const state = decodeControlState(type, data);
	const { values } = state;
	const rest = splitRest(type, state);
	const file = (name: PictureName): Uint8Array | undefined => {
		const stored = rest?.pictures.get(name);
		return stored && pictureOf(stored);
	};
	const own = properties(type);
	const bits = (values.get('bits') as number | undefined) ?? CLASSES[type].bits;
	const text = (name: string): string => (values.get(name) as string | undefined) ?? '';
	const number = (name: string, fallback: number): number => ((values.get(name) as number | undefined) ?? fallback) | 0;
	const color = (name: string): string | undefined => {
		const value = values.get(name) as number | undefined;
		return value === undefined || value >= 0x01000000 ? undefined : rgbOf(value);
	};
	const content = text('value');
	const maxLength = number('maxLength', 0);
	const result: PptControl = {
		type,
		caption: text('caption'),
		text: text('value'),
		checked: content === '1' ? true : content === '0' ? false : undefined,
		value: number('position', 0),
		min: number('min', 0),
		max: number('max', type === 'scrollBar' ? 32767 : 100),
		enabled: (bits & ENABLED) !== 0,
		locked: (bits & LOCKED) !== 0,
		multiLine: (bits & MULTI_LINE) !== 0,
		maxLength: maxLength || undefined,
		groupName: text('groupName'),
		textColor: color('textColor'),
		fillColor: color('fillColor'),
		font: rest && fontOf(rest.text ?? {}),
		textAlign: rest && alignOf(rest.text ?? {}),
		picture: file('picture'),
		picturePosition: nameOf(POSITIONS, values.get('picturePosition')),
		pictureSizeMode: nameOf(SIZE_MODES, values.get('pictureSizeMode')),
		pictureAlign: nameOf(PICTURE_ALIGN, values.get('pictureAlignment')),
		pictureTiling: values.has('tiling') || undefined,
		mouseIcon: file('mouseIcon'),
	};
	return Object.freeze(Object.fromEntries(Object.entries(result).filter(([name, value]) => name === 'type' || (own.has(name as keyof PptControlChange) && value !== undefined)))) as unknown as PptControl;
}

const checkText = (value: unknown, name: string): string =>
	typeof value !== 'string' || value.length > MAX_TEXT || /[\0-\x08\x0b\x0c\x0e-\x1f]/.test(value) ? refuse(`Control ${name} must be a string of at most ${MAX_TEXT} characters without control characters`) : value;
const checkNumber = (value: unknown, name: string): number =>
	!Number.isInteger(value) || Math.abs(value as number) > 0x7fffffff ? refuse(`Control ${name} must be an integer`) : (value as number);

export function changeControl(type: PptControlType, data: Uint8Array, change: PptControlChange): Uint8Array {
	if (Object.values(change).every((value) => value === undefined)) return new Uint8Array(data);
	const state = decodeControlState(type, data);
	const { values } = state;
	const own = properties(type);
	const old = readControl(type, data);
	let parts: Rest | undefined;
	const rest = (): Rest => (parts ??= splitRest(type, state) ?? refuse('Control has a font or picture of an unknown form'));
	const setText = (text: TextState): void => void Object.assign(rest(), { text, stored: writeText(text) });
	const setFile = (name: PictureName, stored: Uint8Array | undefined): void => {
		if (stored) {
			rest().pictures.set(name, stored);
			values.set(name, 0xffff);
		} else {
			rest().pictures.delete(name);
			values.delete(name);
		}
	};
	let bits = (values.get('bits') as number | undefined) ?? CLASSES[type].bits;
	const flag = (mask: number, on: unknown, name: string): void => {
		if (typeof on !== 'boolean') refuse(`Control ${name} must be true or false`);
		bits = (on ? bits | mask : bits & ~mask) >>> 0;
	};
	const put = (name: string, value: number | string): void => void (value === '' ? values.delete(name) : values.set(name, typeof value === 'number' ? value >>> 0 : value));
	for (const name of Object.keys(change) as (keyof PptControlChange)[]) {
		const value = change[name];
		if (value === undefined) continue;
		if (!own.has(name)) refuse(`A ${type} control has no ${name}`);
		switch (name) {
			case 'caption':
			case 'groupName':
				put(name, checkText(value, name));
				break;
			case 'text':
				put('value', checkText(value, name));
				break;
			case 'checked':
				if (typeof value !== 'boolean') refuse('Control checked must be true or false');
				put('value', value ? '1' : '0');
				break;
			case 'value':
			case 'min':
			case 'max':
				put(name === 'value' ? 'position' : name, checkNumber(value, name));
				break;
			case 'maxLength':
				if (checkNumber(value, name) < 0) refuse('Control maxLength must not be negative');
				put(name, value as number);
				break;
			case 'enabled':
				flag(ENABLED, value, name);
				// A disabled range has both of its arrows switched off; PowerPoint rejects the file otherwise.
				if (own.has('value'))
					for (const arrow of ['previousEnabled', 'nextEnabled']) value ? values.delete(arrow) : values.set(arrow, 0);
				break;
			case 'locked':
				flag(LOCKED, value, name);
				break;
			case 'multiLine':
				flag(MULTI_LINE | WORD_WRAP, value, name);
				break;
			case 'textColor':
			case 'fillColor':
				if (typeof value !== 'string' || !/^[0-9a-f]{6}$/i.test(value)) refuse(`Control ${name} must be RRGGBB`);
				put(name, Number.parseInt((value as string).replace(/(..)(..)(..)/, '$3$2$1'), 16));
				break;
			case 'font':
				setText(changeFont(rest().text ?? {}, value as PptControlChange['font'] & object));
				break;
			case 'textAlign':
				setText(changeAlign(rest().text ?? {}, value));
				break;
			case 'picture':
				setFile(name, value === null ? undefined : storePicture(value, colorOf(change.fillColor) ?? old.fillColor ?? faceOf(type)));
				break;
			case 'mouseIcon':
				setFile(name, value === null ? undefined : storeMouseIcon(value));
				if (value !== null) values.set('pointer', CUSTOM_POINTER);
				else if (values.get('pointer') === CUSTOM_POINTER) values.delete('pointer');
				break;
			case 'picturePosition':
				put(name, valueOf(POSITIONS, value, name));
				break;
			case 'pictureSizeMode':
				put(name, valueOf(SIZE_MODES, value, name));
				break;
			case 'pictureAlign':
				put('pictureAlignment', valueOf(PICTURE_ALIGN, value, name));
				break;
			case 'pictureTiling':
				if (typeof value !== 'boolean') refuse('Control pictureTiling must be true or false');
				if (value) values.set('tiling', 1);
				else values.delete('tiling');
				break;
		}
	}
	const next = { ...old, ...change };
	if (own.has('value')) {
		const [low, high] = [Math.min(next.min!, next.max!), Math.max(next.min!, next.max!)];
		if (next.value! < low || next.value! > high) refuse('Control value must lie between min and max');
	}
	if (next.maxLength && next.text !== undefined && next.text.length > next.maxLength) refuse('Control text is longer than maxLength');
	if (bits !== CLASSES[type].bits || values.has('bits')) values.set('bits', bits);
	if (parts) state.rest = joinRest(type, parts);
	return encodeControlState(type, state);
}
const colorOf = (value: unknown): string | undefined => (typeof value === 'string' && /^[0-9a-f]{6}$/i.test(value) ? value : undefined);

/** Arial, 14 points, left aligned or centred. */
const font = (center: boolean): Uint8Array => writeText({ name: 'Arial', height: 280, charset: 0, pitch: 2, ...(center ? { align: 3 } : {}) });
const HAS_FONT = (type: PptControlType): boolean => ![...RANGE_TYPES, 'image'].includes(type);
/** State of a new control; the size is in master units. */
export function newControl(type: PptControlType, width: number, height: number, change: PptControlChange): Uint8Array {
	const metric = (value: number): number => Math.round((value * 2540) / 576);
	const { fields, initial } = CLASSES[type] as ControlClass;
	const values: PptControlState['values'] = new Map(Object.entries(initial));
	values.set('size', new ByteWriter().u32(metric(width)).u32(metric(height)).toBytes());
	if (fields === MORPH) values.set('reserved', 1);
	const rest = HAS_FONT(type) ? font(type === 'commandButton' || type === 'toggleButton') : new Uint8Array(0);
	return changeControl(type, encodeControlState(type, { values, rest }), change);
}

/** Colour of a control that has none of its own. */
const faceOf = (type: PptControlType): string => (HAS_FONT(type) && type !== 'commandButton' && type !== 'toggleButton' ? 'FFFFFF' : 'F0F0F0');
const POINTS = 72 / 96;

/** Draw a control as Windows shows it, for the picture in the document; the size is in points. */
export function drawControl(control: PptControl, width: number, height: number): Uint8Array {
	const { type, caption = '', text = '', checked = false, enabled, picture } = control;
	if (type === 'image' && picture && control.pictureSizeMode === 'stretch' && isPreview(picture)) return picture;
	const canvas = new EmfCanvas(width, height);
	const ink = enabled ? (control.textColor ?? '000000') : '808080';
	const face = control.fillColor ?? faceOf(type);
	const edge = { rgb: '808080', width: 0.75 };
	const { size: points = 14, name, ...effects } = control.font ?? { size: 14 };
	const size = Math.max(4, Math.min(points, height * 0.7));
	const style = { size, rgb: ink, ...effects, ...(name ? { face: name } : {}) };
	const base = (height + size * 0.7) / 2;
	const triangle = (x: number, y: number, r: number, down: boolean): void => {
		const sign = down ? 1 : -1;
		const points: Point[] = [[x - r, y - (sign * r) / 2], [x + r, y - (sign * r) / 2], [x, y + (sign * r) / 2]];
		canvas.polygon(points, ink);
	};
	canvas.rect(0, 0, width, height, face, type === 'label' || type === 'checkBox' || type === 'optionButton' ? undefined : edge);
	const lines = (value: string, left: number, room: number, align = control.textAlign ?? 'left'): void => {
		const at = align === 'center' ? left + room / 2 : align === 'right' ? left + room : left;
		// Long lines are cut, as a control does with text that does not fit.
		value.split(/\r\n|\r|\n/).slice(0, Math.max(1, Math.floor(height / (size * 1.2)))).forEach((line, i, all) => {
			let shown = line;
			while (shown && textWidth(shown, size) > room) shown = shown.slice(0, -1);
			canvas.text(shown, at, all.length > 1 || control.multiLine ? size * (1.1 + i * 1.2) : base, { ...style, align });
		});
	};
	const image = picture && bitmapOf(picture);
	if (image && type === 'image') drawImage(canvas, image, control, width, height);
	else if (image) {
		// The picture and the caption stand in the middle together.
		const position = control.picturePosition ?? 'aboveCenter';
		const beside = /^(left|right)/.test(position);
		const [room, tall] = [width - 6, height - 4];
		const words = position === 'center' ? 0 : beside ? (caption ? textWidth(caption, size) + 4 : 0) : caption ? size * 1.3 : 0;
		const scale = Math.min(1, room / (image.width * POINTS), tall / (image.height * POINTS));
		const [w, h] = [image.width * POINTS * scale, image.height * POINTS * scale];
		const lead = position.startsWith('right') || position.startsWith('below') ? words : 0;
		const x = beside ? Math.max(3, (width - w - words) / 2) + lead : (width - w) / 2;
		const y = beside || position === 'center' ? (height - h) / 2 : Math.max(2, (height - h - words) / 2) + lead;
		canvas.image(image, [0, 0, image.width, image.height], x, y, w, h);
		if (beside) canvas.text(caption, lead ? x - 4 : x + w + 4, base, { ...style, align: lead ? 'right' : 'left' });
		else canvas.text(caption, width / 2, position === 'center' ? base : lead ? y - size * 0.3 : y + h + size, { ...style, align: 'center' });
	} else if (type === 'commandButton' || type === 'toggleButton') canvas.text(caption, width / 2, base, { ...style, align: 'center' });
	else if (type === 'checkBox' || type === 'optionButton') {
		const r = Math.min(5, height / 3);
		const [x, y] = [r + 1, height / 2];
		if (type === 'optionButton') {
			canvas.ellipse(x, y, r, r, 'FFFFFF', edge);
			if (checked) canvas.ellipse(x, y, r / 2, r / 2, ink);
		} else {
			canvas.rect(x - r, y - r, 2 * r, 2 * r, 'FFFFFF', edge);
			if (checked) canvas.polyline([[x - r * 0.6, y], [x - r * 0.1, y + r * 0.5], [x + r * 0.6, y - r * 0.6]], { rgb: ink, width: 1.5 });
		}
		lines(caption, 2 * r + 5, width - 2 * r - 5);
	} else if (type === 'spinButton' || type === 'scrollBar') {
		const across = width > height;
		const r = Math.min(width, height) / 4;
		if (across) {
			canvas.polygon([[r * 1.5, height / 2 - r], [r * 1.5, height / 2 + r], [r / 2, height / 2]], ink);
			canvas.polygon([[width - r * 1.5, height / 2 - r], [width - r * 1.5, height / 2 + r], [width - r / 2, height / 2]], ink);
		} else {
			triangle(width / 2, r * 1.5, r, false);
			triangle(width / 2, height - r * 1.5, r, true);
		}
	} else if (type !== 'image') lines(type === 'label' ? caption : text, 3, width - (type === 'comboBox' ? 20 : 5));
	if (type === 'comboBox' && width > 24) {
		canvas.rect(width - 16, 1, 15, height - 2, 'F0F0F0', edge);
		triangle(width - 8.5, height / 2, 4, true);
	}
	return canvas.toBytes();
}
/** Picture of an image control, cut at its edges. */
function drawImage(canvas: EmfCanvas, image: Bitmap, control: PptControl, width: number, height: number): void {
	const { pictureSizeMode: mode = 'clip', pictureAlign: align = 'center' } = control;
	const [w, h] = [image.width * POINTS, image.height * POINTS];
	if (mode === 'stretch') return canvas.image(image, [0, 0, image.width, image.height], 0, 0, width, height);
	const scale = mode === 'zoom' ? Math.min(width / w, height / h) : 1;
	const place = (room: number, size: number, last: boolean): number => (align === 'center' ? (room - size) / 2 : last ? room - size : 0);
	const x = place(width, w * scale, /Right$/.test(align));
	const y = place(height, h * scale, /^bottom/.test(align));
	const [left, top] = [Math.max(0, x), Math.max(0, y)];
	const [right, bottom] = [Math.min(width, x + w * scale), Math.min(height, y + h * scale)];
	const per = POINTS * scale;
	canvas.image(image, [(left - x) / per, (top - y) / per, (right - left) / per, (bottom - top) / per], left, top, right - left, bottom - top);
}
