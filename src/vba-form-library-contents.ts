/**
 * What the common controls of Windows (MSCOMCTL.OCX) hold on a form: tabs,
 * panels, buttons, column headers and images, with the names of the image
 * lists they take pictures from, the font and the mouse picture. The format is
 * not documented. Each of these was changed alone in the designer of Excel 16
 * and found in the bytes that changed with it. A state that does not come out
 * the same when it is written again counts as unknown, and is left alone.
 *
 * @module vba-form-library-contents
 */

import { storedPictureSize } from './ppt/edit/control-picture.js';
import { ByteWriter } from './ppt/writer/byte-writer.js';
import { decodeVbaText, encodeVbaText } from './vba-codepage.js';
import { FormReader, malformed } from './vba-form-block.js';
import { STANDARD_FONT } from './vba-form-tree.js';
import { VbaError } from './vba-limits.js';

export type LibraryListKind = 'tabs' | 'panels' | 'buttons' | 'columns' | 'images';
/** A text of a control or of an item, and the bit that tells it is there. */
type Texts = readonly (readonly [name: string, bit: number])[];

/** One tab, panel, button, menu, column or image as it is stored. */
export interface LibraryItem {
	flags: number;
	numbers: Record<string, number>;
	texts: Record<string, string>;
	/** Number of an image, from 1; the text `imageKey` stands in its place when it is named by its key. */
	image: number;
	menus: LibraryItem[];
	/** A picture without its class. */
	picture?: Uint8Array;
}
export interface LibraryContents {
	/** Names of image lists and other texts of the control. */
	texts: Record<string, string>;
	items: LibraryItem[];
	/** Font, mouse picture and background picture, each with its class. */
	font?: Uint8Array;
	mouseIcon?: Uint8Array;
	picture?: Uint8Array;
	/** Bits of the end of the state that mean nothing. */
	tail: number;
}

const TAB: Texts = [['caption', 1], ['key', 2], ['tag', 4], ['tip', 8], ['imageKey', 16]];
/** `shown` is what the panel displays, such as the time. */
const PANEL: Texts = [['text', 1], ['shown', 2], ['key', 4], ['tag', 8], ['tip', 16]];
const BUTTON: Texts = [['caption', 1], ['key', 2], ['tag', 16], ['description', 4], ['tip', 8], ['imageKey', 32]];
const MENU: Texts = [['text', 1], ['key', 2], ['tag', 4]];
const IMAGE: Texts = [['key', 1], ['tag', 2]];

const TAIL = 0xbdecde1f;
const TAIL_VERSION = 0x00050001;
const HAS_FONT = 1;
const HAS_MOUSE_ICON = 2;
const COLUMN_SIZE = 32;
const MAX_ITEMS = 0x7fff;
/** Class of a stored picture, which the pictures of items go without. */
export const PICTURE_CLASS = Uint8Array.from([0x04, ...STANDARD_FONT.subarray(1)]);

export const newLibraryItem = (): LibraryItem => ({ flags: 0, numbers: {}, texts: {}, image: 0, menus: [] });
const join = (...parts: Uint8Array[]): Uint8Array => parts.reduce((w, part) => w.bytes(part), new ByteWriter()).toBytes();

// ---- Parts ----

function readTexts(stream: FormReader, texts: Texts, item: LibraryItem, mask = stream.number(4)): void {
	if (mask & ~texts.reduce((all, [, bit]) => all | bit, 0)) malformed('texts of an unknown kind');
	for (const [name, bit] of texts) if (mask & bit) item.texts[name] = stream.text(stream.number(4) * 2);
}
const textMask = (texts: Texts, item: LibraryItem): number => texts.reduce((mask, [name, bit]) => (item.texts[name] ? mask | bit : mask), 0);
const writeText = (w: ByteWriter, text: string): ByteWriter => w.u32(text.length).utf16(text);
function writeTexts(w: ByteWriter, texts: Texts, item: LibraryItem): void {
	for (const [name] of texts) if (item.texts[name]) writeText(w, item.texts[name]);
}

function readPicture(stream: FormReader): Uint8Array {
	const start = stream.at;
	stream.take(4);
	stream.take(stream.number(4));
	const picture = stream.bytes.slice(start, stream.at);
	const whole = join(PICTURE_CLASS, picture);
	return storedPictureSize(whole, 0) === whole.length ? picture : malformed('a damaged picture');
}
function readPictures(stream: FormReader, items: readonly LibraryItem[]): void {
	const count = stream.number(4);
	for (let i = 0; i < count; i++) {
		const item = items[stream.number(4) - 1] ?? malformed('a picture of nothing');
		item.picture = readPicture(stream);
	}
}
function writePictures(w: ByteWriter, items: readonly LibraryItem[]): void {
	w.u32(items.filter(({ picture }) => picture).length);
	items.forEach(({ picture }, i) => picture && w.u32(i + 1).bytes(picture));
}

function readTail(stream: FormReader, to: LibraryContents): void {
	if (stream.number(4) !== TAIL || stream.number(4) !== TAIL_VERSION) malformed('an end of an unknown kind');
	to.tail = stream.number(4);
	if (to.tail & HAS_FONT) {
		const start = stream.at;
		if (!stream.take(16).every((byte, i) => byte === STANDARD_FONT[i]) || stream.number(1) !== 1) malformed('a font of an unknown kind');
		stream.take(9);
		stream.take(stream.number(1));
		to.font = stream.bytes.slice(start, stream.at);
	}
	if (to.tail & HAS_MOUSE_ICON) to.mouseIcon = stream.take(storedPictureSize(stream.bytes, stream.at) ?? malformed('a damaged picture')).slice();
}
function writeTail(w: ByteWriter, { tail, font, mouseIcon }: LibraryContents): void {
	const flags = (tail & ~(HAS_FONT | HAS_MOUSE_ICON)) | (font ? HAS_FONT : 0) | (mouseIcon ? HAS_MOUSE_ICON : 0);
	w.u32(TAIL).u32(TAIL_VERSION).u32(flags);
	if (font) w.bytes(font);
	if (mouseIcon) w.bytes(mouseIcon);
}

const counted = (stream: FormReader, read: () => LibraryItem, size: 2 | 4 = 4): LibraryItem[] => {
	const count = stream.number(size);
	return count > MAX_ITEMS || count > stream.left ? malformed('too many items') : Array.from({ length: count }, read);
};

// ---- Controls ----

/** What follows the common part of a state. `flags` belong to the control itself. */
interface Form {
	readonly read: (stream: FormReader, to: LibraryContents, flags: FormFlags) => void;
	/** `sized` gets what the size in the head of the state counts. */
	readonly write: (sized: ByteWriter, rest: ByteWriter, from: LibraryContents, codePage: number) => void;
}
/** Bits that tell whether an optional text or picture is there. */
export interface FormFlags {
	readonly helpFile: boolean;
	readonly imageList: boolean;
	readonly pathSeparator: boolean;
	readonly picture: boolean;
	readonly codePage: number;
}

const NOTHING: Form = { read: readTail, write: (_sized, rest, from) => writeTail(rest, from) };
const text = (stream: FormReader): string => stream.text(stream.number(4) * 2);

const FORMS: Readonly<Record<string, Form>> = {
	ProgressBar: NOTHING,
	Slider: NOTHING,
	TabStrip: {
		read: (stream, to) => {
			to.texts['imageList'] = text(stream);
			to.items = counted(stream, () => {
				const item = newLibraryItem();
				item.flags = stream.number(4);
				readTexts(stream, TAB, item);
				if (!item.texts['imageKey']) item.image = stream.number(2);
				return item;
			});
			readTail(stream, to);
		},
		write: (sized, rest, from) => {
			writeText(sized, from.texts['imageList'] ?? '').u32(from.items.length);
			for (const item of from.items) {
				sized.u32(item.flags).u32(textMask(TAB, item));
				writeTexts(sized, TAB, item);
				if (!item.texts['imageKey']) sized.u16(item.image);
			}
			writeTail(rest, from);
		},
	},
	StatusBar: {
		read: (stream, to) => {
			to.texts['simpleText'] = text(stream);
			to.items = counted(stream, () => {
				const item = newLibraryItem();
				item.flags = stream.number(4);
				item.numbers = { width: stream.number(4), minWidth: stream.number(4) };
				readTexts(stream, PANEL, item);
				return item;
			});
			readPictures(stream, to.items);
			readTail(stream, to);
		},
		write: (sized, rest, from) => {
			writeText(sized, from.texts['simpleText'] ?? '').u32(from.items.length);
			for (const item of from.items) {
				sized.u32(item.flags).u32(item.numbers['width']!).u32(item.numbers['minWidth']!).u32(textMask(PANEL, item));
				writeTexts(sized, PANEL, item);
			}
			writePictures(rest, from.items);
			writeTail(rest, from);
		},
	},
	Toolbar: {
		read: (stream, to, flags) => {
			if (flags.helpFile) to.texts['helpFile'] = text(stream);
			for (const name of ['imageList', 'disabledImageList', 'hotImageList']) to.texts[name] = text(stream);
			to.items = counted(stream, () => {
				const item = newLibraryItem();
				item.flags = stream.number(4);
				item.image = stream.number(2);
				item.numbers = { style: stream.number(2), value: stream.number(4), width: stream.number(4) };
				readTexts(stream, BUTTON, item);
				item.menus = counted(stream, () => {
					const menu = newLibraryItem();
					menu.flags = stream.number(4);
					readTexts(stream, MENU, menu);
					return menu;
				});
				return item;
			});
			readTail(stream, to);
		},
		write: (sized, rest, from) => {
			if (from.texts['helpFile']) writeText(sized, from.texts['helpFile']);
			for (const name of ['imageList', 'disabledImageList', 'hotImageList']) writeText(sized, from.texts[name] ?? '');
			sized.u32(from.items.length);
			for (const item of from.items) {
				sized.u32(item.flags).u16(item.image).u16(item.numbers['style']!).u32(item.numbers['value']!).u32(item.numbers['width']!).u32(textMask(BUTTON, item));
				writeTexts(sized, BUTTON, item);
				sized.u32(item.menus.length);
				for (const menu of item.menus) {
					sized.u32(menu.flags).u32(textMask(MENU, menu));
					writeTexts(sized, MENU, menu);
				}
			}
			writeTail(rest, from);
		},
	},
	ListView: {
		read: (stream, to, { picture, codePage }) => {
			for (const name of ['iconList', 'smallIconList', 'headerIconList']) to.texts[name] = stream.text(stream.number(4));
			readTail(stream, to);
			to.items = counted(stream, () => readColumn(stream, codePage), 2);
			if (picture) to.picture = join(PICTURE_CLASS, readPicture(stream));
		},
		write: (_sized, rest, from, codePage) => {
			for (const name of ['iconList', 'smallIconList', 'headerIconList']) rest.u32((from.texts[name] ?? '').length * 2).utf16(from.texts[name] ?? '');
			writeTail(rest, from);
			rest.u16(from.items.length);
			for (const item of from.items) writeColumn(rest, item, codePage);
			if (from.picture) rest.bytes(from.picture.subarray(PICTURE_CLASS.length));
		},
	},
	TreeView: {
		read: (stream, to, flags) => {
			if (flags.imageList) to.texts['imageList'] = text(stream);
			if (flags.pathSeparator) to.texts['pathSeparator'] = text(stream);
			readTail(stream, to);
		},
		write: (sized, rest, { texts, ...from }) => {
			if (texts['imageList']) writeText(sized, texts['imageList']);
			if (texts['pathSeparator'] !== undefined) writeText(sized, texts['pathSeparator']);
			writeTail(rest, { texts, ...from });
		},
	},
	ImageCombo: {
		read: (stream, to) => {
			to.texts['text'] = text(stream);
			to.texts['imageList'] = text(stream);
			readTail(stream, to);
		},
		write: (sized, rest, from) => {
			writeText(writeText(sized, from.texts['text'] ?? ''), from.texts['imageList'] ?? '');
			writeTail(rest, from);
		},
	},
	ImageList: {
		read: (stream, to) => {
			to.items = counted(stream, () => {
				const item = newLibraryItem();
				readTexts(stream, IMAGE, item, stream.number(1));
				return item;
			});
			readPictures(stream, to.items);
		},
		write: (sized, rest, from) => {
			sized.u32(from.items.length);
			for (const item of from.items) {
				sized.u8(textMask(IMAGE, item));
				writeTexts(sized, IMAGE, item);
			}
			writePictures(rest, from.items);
		},
	},
};

/** The only texts that are not Unicode are those of column headers, which end with a zero. */
function readColumn(stream: FormReader, codePage: number): LibraryItem {
	if (stream.number(2) !== COLUMN_SIZE) malformed('a column of an unknown kind');
	const item = newLibraryItem();
	item.numbers = { index: stream.number(2), align: stream.number(2) };
	item.image = stream.number(2);
	item.numbers['width'] = stream.number(4);
	const [caption, key, tag, imageKey, all] = [stream.number(4), stream.number(4), stream.number(4), stream.number(4), stream.number(4)];
	if (caption! + key! + tag! + imageKey! !== all) malformed('a damaged column');
	const texts = { key: stream.text(key!), text: decodeVbaText(stream.take(caption!).subarray(0, -1), codePage), tag: stream.text(tag!), imageKey: stream.text(imageKey!) };
	item.texts = Object.fromEntries(Object.entries(texts).filter(([, value]) => value));
	return item;
}
function writeColumn(w: ByteWriter, { numbers, image, texts }: LibraryItem, codePage: number): void {
	const caption = texts['text'] ? join(encodeVbaText(texts['text'], codePage), Uint8Array.of(0)) : new Uint8Array(0);
	const { key = '', tag = '', imageKey = '' } = texts;
	w.u16(COLUMN_SIZE).u16(numbers['index']!).u16(numbers['align']!).u16(image).u32(numbers['width']!);
	w.u32(caption.length).u32(key.length * 2).u32(tag.length * 2).u32(imageKey.length * 2).u32(caption.length + (key.length + tag.length + imageKey.length) * 2);
	w.utf16(key).bytes(caption).utf16(tag).utf16(imageKey);
}

/** The state of a control again: `head` reaches to the end of the common part. */
export function writeLibraryContents(name: string, head: Uint8Array, contents: LibraryContents, codePage: number): Uint8Array {
	const [sized, rest] = [new ByteWriter(), new ByteWriter()];
	FORMS[name]!.write(sized, rest, contents, codePage);
	const result = join(head, sized.toBytes(), rest.toBytes());
	new DataView(result.buffer).setUint32(24, COMMON_SIZE + sized.size, true);
	return result;
}
export const COMMON_SIZE = 28;

/** Read what a control holds; undefined when it is of a form that is not known. */
export function readLibraryContents(name: string, state: Uint8Array, start: number, flags: FormFlags): LibraryContents | undefined {
	const contents: LibraryContents = { texts: {}, items: [], tail: 0 };
	try {
		const stream = new FormReader(state);
		stream.take(start);
		FORMS[name]!.read(stream, contents, flags);
		const again = writeLibraryContents(name, state.subarray(0, start), contents, flags.codePage);
		return again.length === state.length && again.every((byte, i) => byte === state[i]) ? contents : undefined;
	} catch (error) {
		if (error instanceof VbaError) return undefined;
		throw error;
	}
}
