/**
 * Files that Publisher saves as "Publisher 98" and "Publisher 2000": reading
 * them and replacing their text. The text stream is close to the current one,
 * but Contents holds fixed records: a type byte, two sizes, then values at
 * fixed places, found through the 10 byte entries of a directory.
 *
 * There is no published specification. The places were found by saving one
 * publication in every format, and only values matched that way are returned;
 * `notRead` names the rest.
 *
 * @module pub/publisher98
 */

import { UnsupportedOle2EditError } from '../ole2-document-base.js';
import { readCompoundFileStream } from '../ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from '../ole2-tree-write.js';
import { PptEditRefusal } from '../ppt/edit/text-body.js';
import { replaceStoryText } from './edit-text.js';
import { encodeFields, FT, longField, numberOf, PubFormatError, QUILL, structField, viewOf, parseFields, textOf, fieldOf, type PubField } from './fields.js';
import { encodeQuill, parseQuill, withChunk, type PubQuill, type QuillRun } from './quill.js';
import { refusePub } from './refusal.js';
import { characterFormat, CP, effectiveCharacters, effectiveParagraph, paragraphFormat, readTextTables, type PubCharacterFormat, type PubColor, type PubParagraphFormat, type TextTables } from './text-format.js';
import { isLink, readCellEnds, readTokens, tokenText } from './tokens.js';

export { PubFormatError } from './fields.js';

export type Pub98ShapeType = 'textBox' | 'rectangle' | 'ellipse' | 'line' | 'picture' | 'table' | 'group' | 'other';
export interface Pub98Shape {
	readonly id: number;
	readonly type: Pub98ShapeType;
	/** Points from the top left corner of the page, before rotation. */
	readonly frame: { readonly x: number; readonly y: number; readonly width: number; readonly height: number };
	/** Clockwise. */
	readonly rotationDegrees: number;
	/** Story shown by a text box or table, and the place in the chain of linked frames. */
	readonly storyId?: number;
	readonly chainIndex?: number;
	/** Colour of a solid fill; `null` without a fill, undefined for a pattern. */
	readonly fillColor?: PubColor | null;
	/** `null` without a line, undefined when the sides differ. */
	readonly line?: { readonly widthPoints: number; readonly color?: PubColor } | null;
	readonly table?: Pub98Table;
	readonly children: readonly Pub98Shape[];
}
export interface Pub98Table {
	readonly columnWidths: readonly number[];
	readonly rowHeights: readonly number[];
	readonly cells: readonly { readonly row: number; readonly column: number; readonly rowSpan: number; readonly columnSpan: number; readonly text: string }[];
}
export interface Pub98Page {
	readonly id: number;
	readonly kind: 'page' | 'master' | 'other';
	readonly name?: string;
	/** Master page behind a page. With two masters, pages use them in turn. */
	readonly masterId?: number;
	readonly shapes: readonly Pub98Shape[];
}
export interface Pub98TextRun {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	readonly direct: PubCharacterFormat;
	readonly effective: PubCharacterFormat;
}
export interface Pub98Paragraph {
	readonly start: number;
	readonly end: number;
	readonly text: string;
	/** Without lists, which `notRead` names. */
	readonly direct: Omit<PubParagraphFormat, 'list'>;
	readonly effective: Omit<PubParagraphFormat, 'list'>;
}
export interface Pub98Story {
	readonly id: number;
	readonly text: string;
	readonly runs: readonly Pub98TextRun[];
	readonly paragraphs: readonly Pub98Paragraph[];
	readonly links: readonly { readonly start: number; readonly end: number; readonly url: string }[];
}
export interface Pub98Publication {
	readonly version: '98' | '2000';
	/** In points. */
	readonly pageSize: { readonly width: number; readonly height: number };
	readonly pages: readonly Pub98Page[];
	readonly stories: readonly Pub98Story[];
	/** What the file can hold that this reader does not return. */
	readonly notRead: readonly string[];
}

const NOT_READ = Object.freeze([
	'lists', 'arrowheads', 'line ends', 'fill patterns', 'border art', 'text wrapping', 'margins', 'columns',
	'vertical text alignment', 'table cell formatting', 'picture data', 'alternative text',
	'fields other than links',
]);
const TEXT_PATH = ['Quill', 'QuillSub', 'CONTENTS'] as const;
const LAYOUT = 'MCLD';
const EMU = 12700;
const FIRST = 256;
const MAX_DEPTH = 32;
const INTERNAL_PAGES = 3;
/** Record types. */
const T = {
	picture: 0x02, line: 0x04, rectangle: 0x05, ellipse: 0x07, textBox: 0x08, table: 0x0a, group: 0x0f,
	page: 0x14, document: 0x15, settings: 0x33, publication: 0x47, cells: 0x4f,
} as const;
const SHAPES: Readonly<Record<number, Pub98ShapeType>> = {
	[T.picture]: 'picture', [T.line]: 'line', [T.rectangle]: 'rectangle', [T.ellipse]: 'ellipse', [T.textBox]: 'textBox', [T.table]: 'table', [T.group]: 'group',
};
/** Number of record types, which tells the versions apart. */
const VERSIONS: Readonly<Record<number, { name: '98' | '2000'; shift: number }>> = {
	0x59: { name: '98', shift: 0 },
	// Two more bytes in front of the colours.
	0x5e: { name: '2000', shift: 2 },
};

interface Item {
	readonly id: number;
	readonly owner: number;
	readonly type: number;
	readonly data: Uint8Array;
	readonly view: DataView;
}
const round = (value: number): number => Math.round(value * 1000) / 1000;
const need = (item: Item, end: number): void => {
	if (end > item.data.length) throw new PubFormatError('Publisher record is too short');
};

function readItems(bytes: Uint8Array): Map<number, Item> {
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
const handles = (item: Item): number[] => listOf(item, 2).map((at) => item.view.getUint16(at, true));

/** The scheme: colours that are stored as RGB. Others have a value of unknown meaning. */
function readScheme(items: ReadonlyMap<number, Item>): (string | undefined)[] {
	const item = [...items.values()].find((found) => found.type === T.publication);
	if (!item) return [];
	const at = item.data[3]! + 10;
	return Array.from({ length: 8 }, (_, i) => {
		const slot = at + 4 * i;
		if (slot + 4 > item.data.length) return undefined;
		const kind = item.data[slot + 3];
		if (kind !== 0x20 && item.view.getUint32(slot, true) !== 0) return undefined;
		return [...item.data.subarray(slot, slot + 3)].map((part) => part.toString(16).padStart(2, '0')).join('').toUpperCase();
	});
}
/** As the current format stores colours. */
function translateColor(value: number): number | undefined {
	const [low, high] = [value & 0xffffff, value >>> 24];
	const slot = value & 0xff;
	if ((low & 0xffff00) === 0xe40000 && (high === 0xc0 || high === 0xe0) && slot < 8) return 0x08000000 + slot;
	return high === 0x20 || high === 0x80 || high === 0x90 ? low : undefined;
}
function colorOf(value: number, scheme: readonly (string | undefined)[]): PubColor | undefined {
	const color = translateColor(value);
	if (color === undefined) return undefined;
	if (color >= 0x08000000) {
		const slot = color & 0xff;
		return Object.freeze(scheme[slot] ? { scheme: slot, rgb: scheme[slot] } : { scheme: slot });
	}
	return Object.freeze({ rgb: [0, 8, 16].map((shift) => ((color >>> shift) & 255).toString(16).padStart(2, '0')).join('').toUpperCase() });
}
/** Whole points, or quarters when the high bit is set. */
const widthOf = (value: number): number => (value & 0x80 ? (value & 0x7f) / 4 : value);

class Reader {
	readonly #items: ReadonlyMap<number, Item>;
	readonly #scheme: readonly (string | undefined)[];
	readonly #shift: number;
	readonly #quill: PubQuill;
	readonly #size: { width: number; height: number };
	readonly #seen = new Set<number>();

	constructor(items: ReadonlyMap<number, Item>, scheme: readonly (string | undefined)[], shift: number, quill: PubQuill, size: { width: number; height: number }) {
		this.#items = items;
		this.#scheme = scheme;
		this.#shift = shift;
		this.#quill = quill;
		this.#size = size;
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
		// Counted up from 1; 0 stands for no text.
		const story = type === 'textBox' ? view.getUint16(0x58, true) : type === 'table' ? view.getUint16(0x66, true) : 0;
		const chain = type === 'textBox' ? view.getUint16(0x5c, true) : 0;
		const table = type === 'table' && story ? this.#table(item, story) : undefined;
		const plain = type === 'textBox' || type === 'rectangle' || type === 'ellipse' || type === 'line';
		if (plain) need(item, 0x2f + this.#shift);
		return Object.freeze({
			id,
			type,
			frame: Object.freeze({
				x: round(Math.min(left!, right!) + centre),
				y: round(Math.min(top!, bottom!) + this.#size.height / 2),
				width: round(Math.abs(right! - left!)),
				// The stored height of a table can lag behind its rows.
				height: round(table ? table.rowHeights.reduce((sum, row) => sum + row, 0) : Math.abs(bottom! - top!)),
			}),
			rotationDegrees: turned ? (3600 - turned) / 10 : 0,
			...(story ? { storyId: story, ...(chain ? { chainIndex: chain } : type === 'textBox' ? { chainIndex: 0 } : {}) } : {}),
			...(plain && type !== 'line' ? this.#fill(item) : {}),
			...(plain ? this.#line(item, type) : {}),
			...(table ? { table } : {}),
			children: Object.freeze(type === 'group' ? handles(item).map((child) => this.shape(child, centre, depth + 1)) : []),
		});
	}
	#fill(item: Item): { fillColor?: PubColor | null } {
		const pattern = item.data[0x28 + this.#shift];
		if (pattern === 0) return { fillColor: null };
		const color = pattern === 2 ? colorOf(item.view.getUint32(0x20 + this.#shift, true), this.#scheme) : undefined;
		return color ? { fillColor: color } : {};
	}
	#line(item: Item, type: Pub98ShapeType): { line?: { widthPoints: number; color?: PubColor } | null } {
		const read = (at: number): { width: number; color: number } => ({ width: item.data[at]!, color: item.view.getUint32(at + 1, true) });
		const first = read(0x2a + this.#shift);
		if (type === 'rectangle' || type === 'textBox') {
			// The other three sides follow at the same place in both versions.
			need(item, 0x46);
			const sides = [0x35, 0x3b, 0x41].map(read);
			if (sides.some((side) => side.width !== first.width || side.color !== first.color)) return {};
		}
		if (!first.width) return { line: null };
		const color = colorOf(first.color, this.#scheme);
		return { line: Object.freeze({ widthPoints: widthOf(first.width), ...(color ? { color } : {}) }) };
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
			});
		});
		return Object.freeze({
			columnWidths: Object.freeze(sizes.slice(0, columns)),
			rowHeights: Object.freeze(sizes.slice(columns)),
			cells: Object.freeze(cells),
		});
	}
}

/** Arrays are flat here: entry times eight plus the field. */
function grouped(fields: readonly PubField[]): Map<number, PubField[]> {
	const groups = new Map<number, PubField[]>();
	for (const field of fields) groups.set(field.id >> 3, [...(groups.get(field.id >> 3) ?? []), { ...field, id: field.id & 7 }]);
	return groups;
}
const OLD_COLOR = 0x2e;
const TABS = 0x32;
const TAB_ITEMS = 0x28;
/** Restate fonts, colours and tabs the way the current format does. */
function translate(fields: readonly PubField[], colors: number[]): PubField[] {
	return fields.flatMap((field): PubField[] => {
		if (field.id === CP.fonts && field.fields)
			return [structField(CP.fonts, [...grouped(field.fields)].map(([script, items]) => structField(script, items)), field.type)];
		return field.id === OLD_COLOR ? translatedColor(field, colors) : [field];
	});
}
function translatedColor(field: PubField, colors: number[]): PubField[] {
	const color = translateColor(numberOf([field], OLD_COLOR) ?? 0);
	if (color === undefined) return [];
	const known = colors.indexOf(color);
	const index = known >= 0 ? known : colors.push(color) - 1;
	return [structField(CP.color, [longField(0, index)], FT.struct | QUILL)];
}
function translateTabs(fields: readonly PubField[]): PubField[] {
	return fields.map((field) => {
		if (field.id !== TABS || !field.data) return field;
		const inner = parseFields(field.data).map((item) =>
			item.id === TAB_ITEMS && item.fields ? { ...item, fields: [...grouped(item.fields).values()].map((tab) => structField(0, tab)) } : item,
		);
		return { id: field.id, type: field.type, data: encodeFields(inner) };
	});
}

function readStories(quill: PubQuill, scheme: readonly (string | undefined)[]): Pub98Story[] {
	const colors: number[] = [];
	const characters: QuillRun[] = quill.characters.map((run) => ({ end: run.end, fields: translate(run.fields, colors) }));
	const paragraphs: QuillRun[] = quill.paragraphs.map((run) => ({ end: run.end, fields: translateTabs(run.fields) }));
	const stored = readTextTables(quill, scheme);
	const tables: TextTables = {
		...stored,
		styles: stored.styles.map((style) => ({ name: style.name, character: translate(style.character, colors), paragraph: translateTabs(style.paragraph) })),
		colors,
	};
	const paragraphLook = (fields: readonly PubField[]): Omit<PubParagraphFormat, 'list'> => {
		const { list: _list, ...rest } = paragraphFormat(fields, tables);
		return Object.freeze(rest);
	};
	return quill.stories.map((story, index) => {
		const text = quill.text.slice(story.start, story.end - 1);
		const rows: Pub98Paragraph[] = [];
		const runs: Pub98TextRun[] = [];
		let [row, run] = [story.start, story.start].map((at, i) => (i ? characters : paragraphs).findIndex((item) => item.end > at)) as [number, number];
		for (let start = story.start; start < story.end; ) {
			const mark = quill.text.indexOf('\r', start);
			const end = mark < 0 || mark >= story.end ? story.end - 1 : mark;
			while (paragraphs[row] && paragraphs[row]!.end <= end) row++;
			const look = paragraphs[row]?.fields ?? [];
			rows.push(
				Object.freeze({
					start: start - story.start,
					end: end - story.start,
					text: quill.text.slice(start, end),
					direct: paragraphLook(look),
					effective: paragraphLook(effectiveParagraph(look, tables)),
				}),
			);
			// Runs also end with their paragraph, whose style they build on.
			for (let at = start; at <= end && at < story.end - 1; ) {
				while (characters[run] && characters[run]!.end <= at) run++;
				const own = characters[run]?.fields ?? [];
				const stop = Math.min(characters[run]?.end ?? end + 1, end + 1, story.end - 1);
				runs.push(
					Object.freeze({
						start: at - story.start,
						end: stop - story.start,
						text: quill.text.slice(at, stop),
						direct: characterFormat(own, tables),
						effective: characterFormat(effectiveCharacters(own, look, tables), tables),
					}),
				);
				at = stop;
			}
			start = end + 1;
		}
		const links = (readTokens(quill, index)?.tokens ?? []).flatMap((token) => {
			const url = isLink(token) ? tokenText(token) : undefined;
			return url ? [Object.freeze({ start: token.start, end: token.start + token.length, url: url.replace(/\0+$/, '') })] : [];
		});
		return Object.freeze({ id: story.id, text, runs: Object.freeze(runs), paragraphs: Object.freeze(rows), links: Object.freeze(links) });
	});
}

/**
 * Read a Publisher 98 or 2000 publication. Returns undefined for any other
 * file and throws `PubFormatError` for a damaged one.
 */
export function readPublisher98(bytes: Uint8Array): Pub98Publication | undefined {
	const contents = readCompoundFileStream(bytes, ['Contents']);
	const text = readCompoundFileStream(bytes, TEXT_PATH);
	if (!contents || !text || contents.length < 0x30 || contents[0] !== 0xe8 || contents[1] !== 0xac || contents[2] !== 0x22 || contents[3] !== 0) return undefined;
	const version = VERSIONS[viewOf(contents).getUint16(0x22, true)];
	if (!version) throw new PubFormatError('Unknown version of the Publisher Contents stream');
	const items = readItems(contents);
	const document = [...items.values()].find((item) => item.type === T.document);
	if (!document) throw new PubFormatError('Publisher document object is missing');
	need(document, 0x1c);
	const size = { width: document.view.getUint32(0x14, true) / EMU, height: document.view.getUint32(0x18, true) / EMU };
	if (!size.width || !size.height) throw new PubFormatError('Publisher page size is missing');
	const scheme = readScheme(items);
	const quill = parseQuill(text);
	const reader = new Reader(items, scheme, version.shift, quill, size);
	const listed = handles(document).map((id) => reader.item(id));
	if (listed.some((page) => page.type !== T.page)) throw new PubFormatError('Invalid Publisher page list');
	const names = new Map<number, string>();
	for (const item of items.values()) {
		if (item.type !== T.settings || item.data.length <= 0x10 || names.has(item.owner)) continue;
		const name = fieldOf(parseFields(item.data, 0x10), 1);
		if (name?.data) names.set(item.owner, textOf([{ ...name, type: FT.text }], 1) ?? '');
	}
	// Masters have layout guides; an extra page in front of them and the last three belong to Publisher.
	const guides = listed.map((page) => page.view.getUint16(4, true) !== 0);
	const firstMaster = guides.indexOf(true);
	const masters = listed.filter((_, i) => guides[i]).map((page) => page.id);
	const middle = size.width / 2;
	const pages = listed.map((page, i): Pub98Page => {
		const kind = guides[i] ? 'master' : i > firstMaster && i < listed.length - INTERNAL_PAGES ? 'page' : 'other';
		const name = names.get(page.id);
		// Two masters are the right and the left half of one spread, whose middle is the origin.
		const centre = kind === 'master' && masters.length === 2 ? (page.id === masters[0] ? 0 : size.width) : middle;
		const turn = masters.length === 2 ? (listed.slice(firstMaster + masters.length, i).length + 1) % 2 : 0;
		const master = kind === 'page' && masters.length <= 2 ? masters[turn] : undefined;
		return Object.freeze({ id: page.id, kind, ...(name ? { name } : {}), ...(master ? { masterId: master } : {}), shapes: Object.freeze(handles(page).map((id) => reader.shape(id, centre))) });
	});
	return Object.freeze({
		version: version.name,
		pageSize: Object.freeze({ width: round(size.width), height: round(size.height) }),
		pages: Object.freeze(pages),
		stories: Object.freeze(readStories(quill, scheme)),
		notRead: NOT_READ,
	});
}

export interface Pub98TextEdit {
	readonly storyId: number;
	/** Replace this part of the text; both ends default to those of the story. */
	readonly start?: number;
	readonly end?: number;
	readonly text: string;
}
/**
 * Replace text of a Publisher 98 or 2000 file and return the new file. New
 * text looks like the text it replaces. Everything else is kept, including the
 * stored layout, which Publisher makes again when it opens the file.
 */
export function replacePublisher98Text(bytes: Uint8Array, edit: Pub98TextEdit): Uint8Array {
	try {
		if (!readPublisher98(bytes)) refusePub('The file is not a Publisher 98 or 2000 publication');
		const { nodes, options } = listCompoundFile(bytes);
		const stream = nodes.find((node) => node.path.join('/') === TEXT_PATH.join('/'));
		if (!stream?.data) return refusePub('The publication has no text');
		const quill = parseQuill(stream.data);
		const index = quill.stories.findIndex((story) => story.id === edit.storyId);
		const story = quill.stories[index] ?? refusePub('The publication has no story with this id');
		const range = { start: edit.start ?? 0, end: edit.end ?? story.end - story.start - 1 };
		const changed = replaceStoryText(quill, index, range, edit.text);
		const layout = quill.chunks.find((chunk) => chunk.name === LAYOUT);
		const data = encodeQuill(layout ? withChunk(changed, LAYOUT, layout.index, layout.data, layout.format) : changed);
		const result = buildCompoundFile(nodes.map((node) => (node === stream ? { ...node, data } : node)), options);
		const [before, after] = [bytes, result].map((file) => readPublisher98(file)!.stories);
		const others = (stories: readonly Pub98Story[]): string => JSON.stringify(stories.filter((item) => item.id !== edit.storyId));
		if (others(before!) !== others(after!)) throw new PubFormatError('The edit would change other text');
		return result;
	} catch (error) {
		if (error instanceof PptEditRefusal || error instanceof PubFormatError) throw new UnsupportedOle2EditError(error.message);
		throw error;
	}
}
