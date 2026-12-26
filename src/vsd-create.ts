/** A new binary Visio v11 drawing with one page, built from the same parts that Visio writes for a
 * blank drawing: colours, styles, fonts, a window, the page and the drawing's own sheet. */
import { buildCompoundFile, type CompoundFileNode } from './ole2-tree-write.js';
import { createOlePropertySetStream } from './ole-property-sets.js';
import { FMTID_DOCUMENT_SUMMARY_INFORMATION } from './ole-property-types.js';
import { compressVsdBlock } from './vsd-compression.js';
import { buildVsdStyles, GUIDE_STYLE } from './vsd-create-styles.js';
import { encodeVsdNameEntries, encodeVsdUsedList, validateVsdName, type VsdNameEntry } from './vsd-edit.js';
import { addVsdPage, newVsdPageStream, type VsdNewPage, type VsdPageUnit } from './vsd-pages.js';
import { VsdError } from './vsd-reader.js';
import { f64, joinBytes, u32, vsdChunk, vsdList } from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';

export interface VsdCreateOptions {
	/** Pages in order. By default one Letter page, `Page-1`. At least one must be a foreground page. */
	readonly pages?: readonly VsdNewPage[];
	/** Unit of the pages that do not name one of their own. Default `in`. Sizes are inches in every case. */
	readonly unit?: VsdPageUnit;
	/** Font of text that no shape sets otherwise. Default Calibri. */
	readonly font?: string;
}

/** A block to write; the children of a table are given by pointer index. */
interface Node {
	readonly type: number;
	readonly format: number;
	readonly data: Uint8Array;
	readonly table?: { readonly children: readonly (Node | undefined)[]; readonly order: readonly number[] };
}

/** {00021A14-0000-0000-C000-000000000046} */
const VISIO_CLSID = Uint8Array.of(0x14, 0x1a, 2, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46);
const POINTER = 18;
/** Bytes that a pointer counts for in the size of its table. */
const POINTER_COST = 27;
const NONE = 0xffffffff;
const FONT_NAME = 32;
const TEXT_FONT = 4;
const MAX_NEW_PAGES = 1_000;
const GESTURE_SHEET = 2;
/** Indexes in the table of strings; the first string is empty. */
const GUIDE_NAME = 1;
const DOCUMENT_NAME = 2;
const GESTURE_NAME = 3;
const SHEET_NAMES = ['', 'Guide', 'TheDoc', 'Gesture Format'];
/** Offset of five times in the head of the top table. */
const TIMES = 180;
const ACTIVE_PAGE = 12;
/** Offset of the id of the page in a window. */
const WINDOW_PAGE = 6;
/** The colours of every Visio drawing, then the grey of guides. */
const COLOURS = [
	0x000000, 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0xffff00, 0xff00ff, 0x00ffff, 0x800000, 0x008000, 0x000080, 0x808000,
	0x800080, 0x008080, 0xc0c0c0, 0xe6e6e6, 0xcdcdcd, 0xb3b3b3, 0x9a9a9a, 0x808080, 0x666666, 0x4d4d4d, 0x333333, 0x1a1a1a, 0x7f7f7f,
];

const leaf = (type: number, format: number, data: Uint8Array): Node => ({ type, format, data });

/** A table whose header starts with its size, which counts the word behind the header too. `order` lists the children that have an order. */
function table(type: number, format: number, headSize: number, children: readonly (Node | undefined)[] = [], order: readonly number[] = [], head?: Uint8Array): Node {
	const data = new Uint8Array(headSize - 4);
	if (head) data.set(head);
	data.set(u32(headSize, children.length * POINTER_COST + order.length * 4));
	return { type, format, data, table: { children, order } };
}

const utf16 = (text: string): Uint8Array => {
	const bytes = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i++) bytes.set([text.charCodeAt(i) & 0xff, text.charCodeAt(i) >>> 8], i * 2);
	return bytes;
};

const string = (text: string): Node => leaf(0x33, 0x41, joinBytes([u32(0), utf16(text ? `${text}\0` : '')]));

/** A TrueType font in the default character set. Visio looks the rest up in the system. */
const font = (name: string): Node => {
	const data = new Uint8Array(4 + FONT_NAME * 2 + 38);
	data.set([4, 1]);
	data.set(utf16(name), 4);
	return leaf(0xd7, 0x42, data);
};

const usedStrings = (strings: readonly number[], fonts: readonly number[]): Node =>
	table(0x40, 0x52, 0x34, [leaf(0x0b, 0x41, encodeVsdUsedList(strings)), leaf(0x0b, 0x41, encodeVsdUsedList(fonts))], [0, 1]);
const pageData = (): Node => {
	const head = new Uint8Array(0x38);
	head[18] = 4;
	return table(0x45, 0x52, 0x3c, [], [], head);
};

/** Sheet of the drawing itself, and the one with the format of new shapes. */
export function newVsdDocumentSheets(documentName: number, gestureName: number): Uint8Array {
	const head = new Uint8Array(0x44);
	head[0] = 1;
	head.fill(0xff, 2, 26);
	for (const at of [30, 38]) head.fill(0xff, at, at + 4);
	const gesture = new Uint8Array(head);
	// Its line, fill and text follow the style Normal.
	for (const at of [26, 34, 42]) gesture[at] = 3;
	const settings = new Uint8Array(43);
	settings.set([9, 4], 5);
	settings.set([1, 0xff, 6, 8, 0], 38);
	return joinBytes([
		vsdList(0x31, NONE, 0, [0, 1, 2], 3, 0, new Uint8Array(28)),
		vsdList(0x4f, 0, 1, [], 1, 0x51, head),
		vsdList(0x68, 0, 2, [0]),
		newVsdRecord(0xbc, 0, settings),
		vsdChunk(0xc9, 1, 1, encodeVsdNameEntries([
			{ name: documentName, universal: documentName, owner: 0, flag: 0 },
			{ name: gestureName, universal: gestureName, owner: GESTURE_SHEET, flag: 0 },
		]), 0x51),
		vsdList(0x48, GESTURE_SHEET, 1, [], 1, 0x51, gesture),
		vsdList(0x68, 0, 2, [0]),
		newVsdRecord(0x9b, 0, new Uint8Array(69)),
	]);
}

/** The window that shows a page, zoomed to fit. */
function drawingWindow(width: number, height: number, page: number): Uint8Array {
	const data = new Uint8Array(227);
	data.set([1, 0, 0x15]);
	data.set(u32(page), WINDOW_PAGE);
	// Position on the screen, and that no other window belongs to it.
	data.set([0, 0, 0, 0, 0, 4, 0, 3, 4, 0, 0xff, 0xff, 0xff, 0xff], 14);
	data.set(f64(-1, width / 2, height / 2), 30);
	// Rulers, grid and what shapes snap to.
	data[54] = 1;
	data.set([1, 0, 1, 0, 1, 0, 0x77, 1, 1, 0, 9, 0, 0, 0, 0x22], 76);
	data.set([0xff, 0x3f, 1], 175);
	return data;
}

/** Header of the top table: default styles and page counters. */
function rootHead(defaults: readonly number[], foreground: number, background: number): Uint8Array {
	const head = new Uint8Array(252);
	head.set(u32(0x10000, ...defaults, 9, 0x10177, 0x22), 20);
	head.set(u32(0x100, foreground, background), 132);
	// Times of creation and so on are dates that are not set.
	for (let i = 0; i < 5; i++) head[TIMES + i * 9] = 0x28;
	head[225] = 0x40;
	head[244] = 4;
	return head;
}

/** A master or a page: its blocks, and the strings and fonts that they use. */
export interface VsdNewPart {
	readonly index: number;
	readonly name: VsdNameEntry | undefined;
	readonly strings: readonly number[];
	readonly fonts: readonly number[];
}

/** A window: it shows a page, or belongs to a stencil. */
export interface VsdNewWindow {
	readonly index: number;
	readonly data: Uint8Array;
	readonly page?: number;
}

/** What a drawing has beside its pages, in the form of the file. */
export interface VsdDrawingSettings {
	/** Settings of the printer driver, and the names of driver, printer and port. */
	readonly printer?: readonly [device: Uint8Array, names: Uint8Array];
	/** What add-ons are called for. */
	readonly events?: readonly { readonly index: number; readonly data: Uint8Array }[];
	/** Windows in place of the one that shows the first page, and the size of the program's window. */
	readonly windows?: readonly VsdNewWindow[];
	readonly frame?: Uint8Array;
	/** Texts of headers and footers, and their margins and font. */
	readonly headings?: readonly Uint8Array[];
	/** Data that programs keep in the drawing. */
	readonly solution?: Uint8Array;
}

export interface VsdDrawingContent {
	/** The first string is empty; none stands there twice. */
	readonly strings: readonly string[];
	/** Names by font id. */
	readonly fonts: readonly (string | undefined)[];
	/** Red, green and blue in the first three bytes of each colour. */
	readonly colors: readonly number[];
	readonly styles: Uint8Array;
	/** Strings and fonts that the styles use. */
	readonly styleUses: readonly [strings: readonly number[], fonts: readonly number[]];
	/** Styles of new text, lines, fills and guides. */
	readonly defaults: readonly number[];
	readonly sheets: Uint8Array;
	readonly sheetUses: readonly [strings: readonly number[], fonts: readonly number[]];
	readonly masters: readonly (VsdNewPart & {
		readonly head: Uint8Array;
		readonly blocks: readonly { readonly index: number; readonly type: number; readonly format: number; readonly data: Uint8Array }[];
	})[];
	readonly pages: readonly (VsdNewPart & { readonly stream: Uint8Array; readonly background: boolean })[];
	/** Foreground pages in order, by index. */
	readonly order: readonly number[];
	/** The page that the window shows. */
	readonly view: readonly [width: number, height: number, page: number];
	/** Five times of the drawing, such as the one of its creation. */
	readonly times?: Uint8Array;
	readonly settings?: VsdDrawingSettings;
}

function drawingTree(content: VsdDrawingContent): Node {
	const { strings, pages, masters, order, view, defaults, styleUses, sheetUses } = content;
	const empty = (type: number, size: number): Node => table(type, 0x50, size);
	const sparse = (entries: readonly (readonly [number, Node])[]): (Node | undefined)[] => {
		const children: (Node | undefined)[] = [];
		for (const [index, node] of entries) children[index] = node;
		return Array.from(children);
	};
	const parallel = (type: number, entries: readonly (readonly [number, Node])[]): Node => table(type, 0x50, 0x14, sparse(entries));
	/** Pages or masters with their names and the two tables beside them, which take the first free places. */
	const collection = (items: readonly VsdNewPart[], nodes: readonly (readonly [number, Node])[]): (Node | undefined)[] => {
		// Visio looks a name up by halving the list.
		const names = items.flatMap(({ name }) => name ?? []).sort((a, b) => a.owner - b.owner);
		const children = sparse(nodes);
		const place = (node: Node): void => {
			for (let i = 0; ; i++) if (!children[i] && !(i === 0 && items === pages)) return void (children[i] = node);
		};
		if (names.length) place(leaf(0xc9, 0x40, encodeVsdNameEntries(names)));
		place(parallel(0x3f, items.map(({ index, strings: used, fonts }) => [index, usedStrings(used, fonts)])));
		place(parallel(0x44, items.map(({ index }) => [index, pageData()])));
		return Array.from(children);
	};
	const windowHead = new Uint8Array(0x24);
	const { printer, events, headings, solution, frame = Uint8Array.of(0, 4, 0, 3), windows } = content.settings ?? {};
	const shown = windows ?? [{ index: 0, data: drawingWindow(...view) }];
	windowHead.set(frame, 8);
	const slots: (Node | undefined)[] = [];
	slots[0] = leaf(0x16, 0x42, joinBytes([Uint8Array.of(0, 3, content.colors.length, 0), ...content.colors.map((c) => Uint8Array.of(c >>> 16, (c >>> 8) & 0xff, c & 0xff, 0))]));
	slots[1] = empty(0x17, 0x18);
	slots[2] = empty(0x17, 0x18);
	slots[5] = leaf(0x1a, 0xd2, content.styles);
	slots[8] = table(
		0x1d,
		0x52,
		0x28,
		collection(
			masters,
			masters.map(({ index, head, blocks }) => [
				index,
				table(0x1e, 0x53, 0x48, sparse(blocks.map((block) => [block.index, leaf(block.type, block.format, block.data)])), [], head),
			]),
		),
		masters.map(({ index }) => index),
	);
	slots[9] = empty(0x24, 0x14);
	slots[11] = empty(0x21, 0x18);
	slots[12] = table(0x29, 0x52, 0x28, sparse(shown.map(({ index, data }) => [index, leaf(0x2a, 0x43, data)])), shown.map(({ index }) => index), windowHead);
	slots[13] = table(
		0x27,
		0x50,
		0x14,
		collection(pages, pages.map(({ index, stream, background }) => [index, leaf(0x15, background ? 0xd2 : 0xd3, stream)])),
		order,
	);
	slots[14] = leaf(0x31, 0xd2, content.sheets);
	slots[16] = table(0xd8, 0x50, 0x18, Array.from(content.fonts, (name) => (name === undefined ? undefined : font(name))));
	slots[18] = parallel(0x3f, [[5, usedStrings(...styleUses)], [14, usedStrings(...sheetUses)]]);
	slots[19] = parallel(0x44, [[5, pageData()], [14, pageData()]]);
	if (printer) printer.forEach((data, i) => (slots[6 + i] = leaf(0x1b + i, 0x42, data)));
	if (events) {
		const indexes = events.map(({ index }) => index);
		const eventHead = new Uint8Array(12);
		eventHead.set(u32(Math.max(...indexes) + 1), 8);
		slots[17] = table(0x2e, 0x50, 0x18, sparse(events.map(({ index, data }) => [index, leaf(0x2f, 0x43, data)])), indexes, eventHead);
	}
	if (solution) slots[20] = leaf(0xd1, 0x42, solution);
	if (headings) slots[24] = table(0xcb, 0x50, 0x18, headings.map((data, i) => leaf(0xcc + i, i ? 0x43 : 0x41, data)), headings.map((_, i) => i));
	slots[25] = table(0x32, 0x50, 0x18, strings.map(string), strings.map((_, i) => i));
	const head = rootHead(defaults, order.length, pages.length - order.length);
	head.set(u32(view[2]), ACTIVE_PAGE);
	if (content.times) head.set(content.times, TIMES);
	return table(0x14, 0x52, 256, Array.from(slots), [], head);
}

/** Lay out a tree: header, then every block behind its children. */
function writeStream(root: Node): Uint8Array {
	const header = new Uint8Array(54);
	header.set(new TextEncoder().encode('Visio (TM) Drawing\r\n'));
	header[26] = 11;
	header.set([0, 0x84, 1, 0], 32);
	const parts: Uint8Array[] = [header];
	let cursor = header.length;
	const write = (node: Node): Uint8Array => {
		const { type, format } = node;
		let data = node.data;
		if (node.table) {
			const { children, order } = node.table;
			const pointers = children.map((child) => (child ? write(child) : new Uint8Array(POINTER)));
			data = joinBytes([data, u32(order.length, children.length, 0), ...pointers, u32(...order)]);
			// A word follows the table; the stored length of one that is not compressed leaves it out.
			const size = data.length + 8 + children.length * (POINTER_COST - POINTER);
			data = format & 2 ? joinBytes([u32(size), data, u32(0)]) : data;
		} else if (format & 2 && format >>> 4 !== 0xd) {
			data = joinBytes([u32(data.length - (type === 0xd7 ? 4 : 0)), data]);
		}
		const stored = format & 2 ? compressVsdBlock(data) : data;
		const pointer = joinBytes([u32(type, 0, cursor, stored.length), Uint8Array.of(format, 0)]);
		parts.push(stored);
		cursor += stored.length;
		if (node.table && !(format & 2)) {
			parts.push(new Uint8Array(4));
			cursor += 4;
		}
		return pointer;
	};
	header.set(write(root), 36);
	header.set(u32(cursor), 28);
	return joinBytes(parts);
}

/** A file with the given content. `others` are streams and storages that stand beside the drawing. */
export function writeVsdDrawing(content: VsdDrawingContent, others: readonly CompoundFileNode[] = []): Uint8Array {
	const streams = [
		{ path: ['\u0005SummaryInformation'], data: createOlePropertySetStream() },
		{ path: ['\u0005DocumentSummaryInformation'], data: createOlePropertySetStream(FMTID_DOCUMENT_SUMMARY_INFORMATION) },
	];
	return buildCompoundFile(
		[
			{ path: ['VisioDocument'], data: writeStream(drawingTree(content)) },
			...streams.map((stream) => others.find(({ path }) => path[0] === stream.path[0]) ?? stream).map(({ path, data }) => ({ path: [...path], data })),
			...others.filter(({ path }) => !streams.some((stream) => stream.path[0] === path[0])),
		],
		{ rootClsid: VISIO_CLSID },
	);
}

/** Bytes of a new drawing. */
export function buildVsdDrawing(options: VsdCreateOptions = {}): Uint8Array {
	const { pages = [{ name: 'Page-1' }], unit = 'in', font: fontName = 'Calibri' } = options;
	validateVsdName(fontName);
	if (fontName.length >= FONT_NAME) throw new VsdError('invalid-name');
	if (!Array.isArray(pages) || !pages.length || pages.length > MAX_NEW_PAGES) throw new VsdError('invalid-page');
	const first = pages.findIndex((page) => !page?.background);
	if (first < 0) throw new VsdError('last-page');
	const { name, width = 8.5, height = 11, unit: own = unit } = pages[first] as VsdNewPage;
	validateVsdName(name);
	// Visio loses names whose text stands in the table twice.
	const strings = [...new Set([...SHEET_NAMES, name])];
	const title = strings.indexOf(name);
	const stream = newVsdPageStream(width, height, own);
	let bytes = writeVsdDrawing({
		strings,
		fonts: [undefined, 'Arial', 'Symbol', 'Wingdings', fontName],
		colors: COLOURS,
		styles: buildVsdStyles(TEXT_FONT, GUIDE_NAME),
		styleUses: [[GUIDE_NAME], [TEXT_FONT]],
		defaults: [3, 3, 3, GUIDE_STYLE],
		sheets: newVsdDocumentSheets(DOCUMENT_NAME, GESTURE_NAME),
		sheetUses: [[DOCUMENT_NAME, GESTURE_NAME], []],
		masters: [],
		pages: [{ index: 0, name: { name: title, universal: title, owner: 0, flag: 0 }, strings: [title], fonts: [], stream, background: false }],
		order: [0],
		view: [width, height, 0],
	});
	(pages as readonly VsdNewPage[]).forEach((page, i) => {
		if (i !== first) bytes = addVsdPage(bytes, { unit, ...page }).bytes;
	});
	return bytes;
}
