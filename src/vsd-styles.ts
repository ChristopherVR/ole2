/** Adds, applies and deletes styles and fonts of a binary Visio v11 drawing. */
import { isLocalVsdCell, readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	vsdDescendants,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	encodeVsdNameEntries,
	encodeVsdUsedList,
	readVsdNameEntries,
	readVsdUsedList,
	USED_LIST,
	validateVsdName,
	VsdEdit,
	vsdBlockData,
} from './vsd-edit.js';
import { VsdFormats } from './vsd-format.js';
import { VsdError, type VsdBlock, type VsdDrawingData } from './vsd-reader.js';
import {
	joinBytes,
	u32,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
} from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';
import { hasVsdMasterShape } from './vsd-sheet.js';
import { VsdPageChunks } from './vsd-structure.js';

const NONE = 0xffffffff;
const ROOT = 0x14;
const STYLES = 0x1a;
const STYLE = 0x4a;
const STYLE_PROPERTIES = 0x93;
const NAMES = 0xc9;
const FONTS = 0xd8;
const FONT = 0xd7;
const CHARACTER = 0x94;
/** Offsets in the data of a sheet header. */
const FILL_LINK = 34;
const LINE_LINK = 42;
const TEXT_LINK = 50;
const LINKS = { fill: FILL_LINK, line: LINE_LINK, text: TEXT_LINK } as const;
/** Default styles of new shapes and guides in the header of the drawing's top table. */
const DEFAULT_STYLES = [24, 28, 32, 36];
/** Styles that every drawing has, by id. A drawing stores a name only for renamed ones. */
const BUILT_IN_STYLES: readonly string[] = ['No Style', 'Text Only', 'None', 'Normal'];
const SHEETS = new Set([0x46, 0x47, 0x48, 0x4a, 0x4d, 0x4e]);
const MAX_STYLES = 10_000;
const FONT_NAME = 32;

export interface VsdStyleIds {
	readonly line?: number;
	readonly fill?: number;
	readonly text?: number;
}

export interface VsdStyle {
	readonly id: number;
	readonly name?: string;
	/** Styles that supply the values which this one does not set. */
	readonly basedOn: VsdStyleIds;
}

function styleBlock(drawing: VsdDrawingData): VsdBlock {
	const block = drawing.blocks.find((item) => item.type === STYLES);
	if (!block) throw new VsdError('missing-style-table');
	return block;
}

/** Style ids in the header of a shape or style. */
export function readVsdStyleIds(bytes: Uint8Array, header: { start: number; length: number }): VsdStyleIds {
	if (header.length < TEXT_LINK + 4) return {};
	const view = dataView(bytes);
	const at = (offset: number): number | undefined => {
		const id = view.getUint32(header.start + offset, true);
		return id >= NONE - 1 ? undefined : id;
	};
	const ids = { line: at(LINE_LINK), fill: at(FILL_LINK), text: at(TEXT_LINK) };
	return Object.freeze(
		Object.fromEntries(Object.entries(ids).filter(([, id]) => id !== undefined)) as VsdStyleIds,
	);
}

export function readVsdStyles(drawing: VsdDrawingData, formats: VsdFormats): readonly VsdStyle[] {
	const block = drawing.blocks.find((item) => item.type === STYLES);
	if (!block) return Object.freeze([]);
	const chunks = readVsdChunks(block.bytes);
	const names = chunks.find((chunk) => chunk.type === NAMES);
	const entries = names ? readVsdNameEntries(vsdChunkData(block.bytes, names)) : [];
	return Object.freeze(
		chunks
			.filter((chunk) => chunk.type === STYLE)
			.map((chunk) => {
				const entry = entries.find(({ owner }) => owner === chunk.id);
				const name = entry ? formats.string(entry.name) : BUILT_IN_STYLES[chunk.id];
				return Object.freeze({
					id: chunk.id,
					...(name === undefined ? {} : { name }),
					basedOn: readVsdStyleIds(block.bytes, chunk),
				});
			}),
	);
}

function checkStyles(styles: readonly VsdChunk[], ids: VsdStyleIds): void {
	for (const id of [ids.line, ids.fill, ids.text]) {
		if (id !== undefined && !styles.some((style) => style.id === id)) {
			throw new VsdError('missing-style');
		}
	}
}

/** Type and content of a record that a style has of its own. */
export type VsdStyleRecord = readonly [type: number, data: Uint8Array];

export interface VsdStyleRecords {
	readonly records?: readonly VsdStyleRecord[];
	readonly characters?: Uint8Array;
}

/** Content of a style of another drawing, with its own chunks already built. */
export interface VsdStyleCopy {
	readonly head: Uint8Array;
	readonly level: number;
	readonly content: Uint8Array;
	readonly next: number;
}

/** Add a style that takes every value from the styles it is based on, but for its own records. */
export function addVsdStyle(
	input: Uint8Array,
	name: string,
	basedOn: VsdStyleIds,
	own: VsdStyleRecords | VsdStyleCopy = {},
): { bytes: Uint8Array; id: number } {
	validateVsdName(name);
	const edit = new VsdEdit(input);
	const block = styleBlock(edit.drawing);
	const { bytes } = block;
	const chunks = readVsdChunks(bytes);
	const [root] = chunks;
	const styles = chunks.filter((chunk) => chunk.type === STYLE);
	const names = chunks.find((chunk) => chunk.type === NAMES);
	const last = styles.at(-1);
	if (root?.type !== STYLES || !names || !last) throw new VsdError('unsupported-style-layout');
	const entries = readVsdNameEntries(vsdChunkData(bytes, names));
	const lower = name.toLowerCase();
	if (
		BUILT_IN_STYLES.some((item) => item.toLowerCase() === lower) ||
		entries.some((entry) => edit.string(entry.name)?.toLowerCase() === lower)
	) {
		throw new VsdError('duplicate-name');
	}
	const { line = 0, fill = 0, text = 0 } = basedOn;
	checkStyles(styles, { line, fill, text });
	const id = root.list;
	if (id >= MAX_STYLES) throw new VsdError('style-budget');
	const index = edit.addString(name);
	const copy = 'content' in own ? own : undefined;
	if (copy && copy.level !== last.level) throw new VsdError('unsupported-style-layout');
	const head: Uint8Array<ArrayBuffer> = copy ? new Uint8Array(copy.head) : new Uint8Array(0x44);
	const view = dataView(head);
	if (!copy) {
		view.setUint16(0, 1, true);
		head.fill(0xff, 2, 46);
	}
	view.setUint32(FILL_LINK - 8, fill, true);
	view.setUint32(LINE_LINK - 8, line, true);
	view.setUint32(TEXT_LINK - 8, text, true);
	// The style sets line, fill and text values, and is not hidden.
	const properties = joinBytes([
		Uint8Array.of(1, 1, 1, 0, 1, 0, 0),
		...[1, 1, 1, 0].map((value, cell) => vsdFormula(cell, code.whole(value))),
	]);
	const below = vsdDescendants(chunks, chunks.indexOf(last));
	const { records = [], characters }: VsdStyleRecords = 'content' in own ? {} : own;
	const next = [...entries, { name: index, universal: index, owner: id, flag: 0 }];
	edit.splice(
		block,
		replaceVsdListIds(bytes, root, [], id + 1),
		replaceVsdChunkData(bytes, names, encodeVsdNameEntries(next.sort((a, b) => a.owner - b.owner))),
		{
			// Behind the names as well: Visio keeps all of them in the order of their ids.
			offset: Math.max(names.end, below.at(-1)?.end ?? last.end),
			remove: 0,
			insert: joinBytes([
				vsdList(STYLE, id, last.level, [], copy?.next ?? (characters ? 2 : 1), 0x50, head),
				...(copy
					? [copy.content]
					: [
							vsdList(0x68, 0, last.level + 1, [0, ...records.map((_, i) => i + 1)]),
							newVsdRecord(STYLE_PROPERTIES, 0, properties, last.level + 2),
							...records.map(([type, data], i) => newVsdRecord(type, i + 1, data, last.level + 2)),
							...(characters
								? [
										vsdList(0x69, 1, last.level + 1, [0]),
										newVsdRecord(0x94, 0, characters, last.level + 2),
									]
								: []),
						]),
			]),
		},
	);
	edit.markUsed(block.index, 0, index, ROOT);
	return { bytes: edit.apply(), id };
}

/** Delete a style that nothing uses. */
export function deleteVsdStyle(input: Uint8Array, id: number): Uint8Array {
	const edit = new VsdEdit(input);
	const block = styleBlock(edit.drawing);
	const { bytes } = block;
	const chunks = readVsdChunks(bytes);
	const style = chunks.find((chunk) => chunk.type === STYLE && chunk.id === id);
	const names = chunks.find((chunk) => chunk.type === NAMES);
	if (!style || !names) throw new VsdError('missing-style');
	const top = edit.drawing.blocks.find((item) => item.type === ROOT && !item.parent)!;
	const header = dataView(vsdBlockData(top));
	const isDefault = DEFAULT_STYLES.some(
		(at) => header.byteLength >= at + 4 && header.getUint32(at, true) === id,
	);
	if (!id || isDefault || usesStyle(edit.drawing, id)) throw new VsdError('style-in-use');
	const entries = readVsdNameEntries(vsdChunkData(bytes, names));
	const kept = entries.filter(({ owner }) => owner !== id);
	const removed = [style, ...vsdDescendants(chunks, chunks.indexOf(style))];
	edit.splice(
		block,
		replaceVsdChunkData(bytes, names, encodeVsdNameEntries(kept)),
		...removed.map(removeVsdChunk),
	);
	return edit.apply();
}

function* sheetChunks(drawing: VsdDrawingData): Generator<{ block: VsdBlock; chunk: VsdChunk }> {
	for (const block of drawing.blocks) {
		if (![8, 12, 13].includes(block.format >>> 4)) continue;
		for (const chunk of readVsdChunks(block.bytes)) yield { block, chunk };
	}
}

function usesStyle(drawing: VsdDrawingData, id: number): boolean {
	for (const { block, chunk } of sheetChunks(drawing)) {
		if (!SHEETS.has(chunk.type)) continue;
		const { line, fill, text } = readVsdStyleIds(block.bytes, chunk);
		if (line === id || fill === id || text === id) return true;
	}
	return false;
}

/** Record types whose values follow each style of a shape. */
const STYLED_RECORDS = { line: [0x85], fill: [0x86], text: [0x87, 0x94, 0x95] } as const;

/** Give a shape other styles. Values that the shape sets itself stay. */
export function setVsdShapeStyles(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	ids: VsdStyleIds,
): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find((item) => item.id === shapeId);
	if (!shape) throw new VsdError('missing-shape');
	const chunks = new VsdPageChunks(page);
	const { line, fill, text } = ids;
	const styles = readVsdChunks(styleBlock(edit.drawing).bytes);
	checkStyles(
		styles.filter((chunk) => chunk.type === STYLE),
		{ line, fill, text },
	);
	const header = chunks.header(shape);
	// The master's own values come before those of a style.
	if (hasVsdMasterShape(shape)) throw new VsdError('master-instance');
	const formats = new VsdFormats(edit.drawing);
	const splices: VsdSplice[] = [];
	const nested = chunks.below(header);
	const end = nested.findIndex((chunk) => SHEETS.has(chunk.type));
	const own = end < 0 ? nested : nested.slice(0, end);
	for (const [kind, id] of Object.entries({ line, fill, text })) {
		if (id === undefined) continue;
		const name = kind as keyof typeof LINKS;
		splices.push({ offset: header.start + LINKS[name], remove: 4, insert: u32(id) });
		for (const type of STYLED_RECORDS[name]) {
			for (const chunk of own.filter((item) => item.type === type)) {
				const data = vsdChunkData(chunks.bytes, chunk);
				const next = withInherited(type, data, formats.styleRecord(type, id));
				splices.push(replaceVsdChunkData(chunks.bytes, chunk, next));
			}
		}
	}
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

/** A record with the values that it inherits taken from another style. */
function withInherited(
	type: number,
	data: Uint8Array,
	style: Uint8Array | undefined,
): Uint8Array {
	if (!style) throw new VsdError('missing-style-values');
	const cells = readVsdRecordCells(type, data);
	const next = new Uint8Array(data);
	const own = (cell: number): boolean =>
		!cells.mask.length ||
		isLocalVsdCell(cells, cell) ||
		cells.blocks.some((block) => block.kind === 2 && block.cell === cell);
	const copy = (source: Uint8Array, wanted: boolean): void =>
		cells.layout.cells.forEach((place, cell) => {
			if (!place || own(cell) !== wanted) return;
			const [offset, length] = place;
			if (offset + length > Math.min(source.length, next.length)) return;
			next.set(source.subarray(offset, offset + length), offset);
		});
	copy(style, false);
	// A colour and its transparency share a byte, and one of them can be the shape's own.
	copy(data, true);
	return next;
}

export interface VsdFont {
	readonly id: number;
	readonly name: string;
}

export function readVsdFonts(drawing: VsdDrawingData, formats: VsdFormats): readonly VsdFont[] {
	return Object.freeze(
		drawing.blocks.flatMap((block) => {
			const name = block.type === FONT ? formats.fontName(block.index) : undefined;
			return name === undefined ? [] : [Object.freeze({ id: block.index, name })];
		}),
	);
}

/** Add a font by name, or find the one that is there, and return its id. */
export function addVsdFont(input: Uint8Array, name: string): { bytes: Uint8Array; id: number } {
	validateVsdName(name);
	if (name.length >= FONT_NAME) throw new VsdError('invalid-name');
	const edit = new VsdEdit(input);
	const lower = name.toLowerCase();
	const known = readVsdFonts(edit.drawing, new VsdFormats(edit.drawing));
	const existing = known.find((font) => font.name.toLowerCase() === lower);
	if (existing) return { bytes: input, id: existing.id };
	const table = edit.find(FONTS, ROOT);
	const id = edit.table(table).length;
	if (id > 0xffff) throw new VsdError('font-budget');
	const data = new Uint8Array(4 + FONT_NAME * 2 + 38);
	const view = dataView(data);
	// A TrueType font in the default character set. Visio looks the rest up in the system.
	view.setUint32(0, 0x0104, true);
	for (let i = 0; i < name.length; i++) view.setUint16(4 + i * 2, name.charCodeAt(i), true);
	edit.addBlock(table, id, FONT, 0x42, data);
	return { bytes: edit.apply(), id };
}

/** Delete a font that no text and no style uses. */
export function deleteVsdFont(input: Uint8Array, id: number): Uint8Array {
	const edit = new VsdEdit(input);
	const block = edit.drawing.blocks.find((item) => item.type === FONT && item.index === id);
	if (!block) throw new VsdError('missing-font');
	for (const { block: owner, chunk } of sheetChunks(edit.drawing)) {
		if (chunk.type !== CHARACTER || chunk.length < 6) continue;
		if (dataView(owner.bytes).getUint16(chunk.start + 4, true) === id) {
			throw new VsdError('font-in-use');
		}
	}
	edit.removeBlock(block);
	for (const list of edit.drawing.blocks) {
		if (list.type !== USED_LIST || list.index !== 1) continue;
		const used = readVsdUsedList(edit.data(list));
		if (used.includes(id)) edit.setData(list, encodeVsdUsedList(used.filter((font) => font !== id)));
	}
	return edit.apply();
}

/** Record that a page uses a font, as Visio does. */
export function markVsdFont(input: Uint8Array, pageId: number, id: number): Uint8Array {
	const edit = new VsdEdit(input);
	const list = edit.usedList(pageId, 1);
	if (!list || readVsdUsedList(edit.data(list)).includes(id)) return input;
	edit.markUsed(pageId, 1, id);
	return edit.apply();
}
