/** Line, fill, text block, character, paragraph and layer edits for binary Visio v11 shapes.
 *
 * A changed value becomes a constant on the shape. A shape that so far inherits the whole record
 * from its master or style first gets its own copy, with every other cell still inherited. */
import {
	changeVsdCells,
	inheritedVsdRecord,
	readVsdRecordCells,
	vsdChunkData,
	type VsdCellChange,
} from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	replaceVsdChunkData,
	replaceVsdListIds,
	vsdDescendants,
	VSD_CHUNK_HEADER,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	VSD_ALIGNMENTS,
	VSD_LETTER_CASES,
	VSD_TEXT_POSITIONS,
	VSD_VERTICAL_ALIGNMENTS,
	type VsdCharacterFormat,
	type VsdFillFormat,
	type VsdLayer,
	type VsdLineFormat,
	type VsdParagraphFormat,
	type VsdTextBlockFormat,
} from './vsd-format.js';
import { VSD_OBJECT_SECTION } from './vsd-formula.js';
import { rewriteVsdBlocks } from './vsd-rebuild.js';
import { readVsdDrawing, VsdError, type VsdBlock } from './vsd-reader.js';
import {
	applyVsdCellEdits,
	editVsdSheets,
	newVsdRecord,
	type VsdPageSheets,
} from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const ROW_LINE = 2;
const ROW_FILL = 3;
const ROW_TEXT_BLOCK = 0x0b;
const COLOR_TABLE = 0x16;
const LAYER = 0xa8;
/** Colours Visio always has at the start of the table; they are stored by index alone. */
const STANDARD_COLORS = 24;
/** 255 means "no colour" where a colour is optional. */
const MAX_COLORS = 254;

export interface VsdRgb {
	readonly red: number;
	readonly green: number;
	readonly blue: number;
}

type Changes<T, Colors extends keyof T> = Partial<Omit<T, Colors>> & {
	readonly [K in Colors]?: VsdRgb;
};

export type VsdLineChanges = Changes<VsdLineFormat, 'color'> & {
	/** 0 is opaque and 1 is invisible. */
	readonly transparency?: number;
};
export type VsdFillChanges = Changes<
	VsdFillFormat,
	'foreground' | 'background' | 'shadowForeground' | 'shadowBackground'
> & {
	readonly foregroundTransparency?: number;
	readonly backgroundTransparency?: number;
};
export type VsdTextBlockChanges = Partial<Omit<VsdTextBlockFormat, 'background'>> & {
	/** null removes the background. */
	readonly background?: VsdRgb | null;
};
export type VsdCharacterChanges = Changes<Omit<VsdCharacterFormat, 'fontName'>, 'color'>;
export type VsdParagraphChanges = Partial<VsdParagraphFormat>;
export type VsdLayerChanges = Partial<Pick<VsdLayer, 'visible' | 'printable' | 'locked'>>;

/** Start and end of a text range, counted in UTF-16 units of the stored text. */
export interface VsdTextRange {
	readonly start: number;
	readonly end: number;
}

type Length = { readonly cell: number; readonly min: number };
type Whole = { readonly cell: number; readonly max: number };
/** How a named value is stored: a length, a small whole number, one of several names, a colour
 * or a transparency. */
type Field =
	| ({ readonly kind: 'length' } & Length)
	| ({ readonly kind: 'whole' } & Whole)
	| { readonly kind: 'name'; readonly cell: number; readonly names: readonly string[] }
	| { readonly kind: 'boolean'; readonly cell: number }
	| { readonly kind: 'color'; readonly cell: number; readonly shift?: number }
	| { readonly kind: 'transparency'; readonly cell: number; readonly color: number };

const length = (cell: number, min = -Infinity): Field => ({ kind: 'length', cell, min });
const whole = (cell: number, max: number): Field => ({ kind: 'whole', cell, max });
const color = (cell: number): Field => ({ kind: 'color', cell });
const MAX_PATTERN = 254;

const LINE_FIELDS: Readonly<Record<string, Field>> = {
	weight: length(0, 0),
	color: color(1),
	pattern: whole(2, MAX_PATTERN),
	rounding: length(3, 0),
	endArrowSize: whole(4, 6),
	beginArrow: whole(5, MAX_PATTERN),
	endArrow: whole(6, MAX_PATTERN),
	cap: whole(7, 2),
	beginArrowSize: whole(8, 6),
	transparency: { kind: 'transparency', cell: 9, color: 1 },
};
const FILL_FIELDS: Readonly<Record<string, Field>> = {
	foreground: color(0),
	background: color(1),
	pattern: whole(2, MAX_PATTERN),
	shadowForeground: color(3),
	shadowBackground: color(4),
	shadowPattern: whole(5, MAX_PATTERN),
	foregroundTransparency: { kind: 'transparency', cell: 6, color: 0 },
	backgroundTransparency: { kind: 'transparency', cell: 7, color: 1 },
};
const TEXT_BLOCK_FIELDS: Readonly<Record<string, Field>> = {
	leftMargin: length(0, 0),
	rightMargin: length(1, 0),
	topMargin: length(2, 0),
	bottomMargin: length(3, 0),
	verticalAlign: { kind: 'name', cell: 4, names: VSD_VERTICAL_ALIGNMENTS },
	background: { kind: 'color', cell: 5, shift: 1 },
	defaultTabStop: length(6, 0),
	vertical: { kind: 'boolean', cell: 7 },
};
const PARAGRAPH_FIELDS: Readonly<Record<string, Field>> = {
	firstIndent: length(0),
	leftIndent: length(1),
	rightIndent: length(2),
	lineSpacing: length(3),
	spaceBefore: length(4, 0),
	spaceAfter: length(5, 0),
	align: { kind: 'name', cell: 6, names: VSD_ALIGNMENTS },
	bullet: whole(7, 7),
};
const CHARACTER_FIELDS: Readonly<Record<string, Field>> = {
	color: color(1),
	letterCase: { kind: 'name', cell: 3, names: VSD_LETTER_CASES },
	position: { kind: 'name', cell: 4, names: VSD_TEXT_POSITIONS },
	size: length(7, 1 / 7200),
};
/** Bits of the style and effect bytes. Each effect bit is a cell of its own. */
const CHARACTER_BITS: Readonly<Record<string, readonly [cell: number, bit: number]>> = {
	bold: [2, 1],
	italic: [2, 2],
	underline: [2, 4],
	smallCaps: [2, 8],
	doubleUnderline: [8, 1],
	strikethrough: [10, 4],
};
const FONT_CELL = 0;
const SCALE_CELL = 5;
/** Offsets inside a character record. */
const STYLE_BYTE = 11;
const EFFECT_BYTE = 26;

const invalid = (): never => {
	throw new VsdError('invalid-format-value');
};

function isUnit(value: unknown): value is number {
	return typeof value === 'number' && value >= 0 && value <= 1;
}

/** Colour table index for an RGB value, added to the table when it is new. */
function colorIndex(sheets: VsdPageSheets, { red, green, blue }: VsdRgb): number {
	if (![red, green, blue].every((v) => Number.isInteger(v) && v >= 0 && v <= 255)) invalid();
	const block = sheets.drawing.blocks.find((item) => item.type === COLOR_TABLE);
	if (!block) throw new VsdError('missing-color-table');
	const start = block.format & 2 ? 4 : 0;
	const added = (sheets.blockEdits.get(block) ?? [])
		.filter((splice) => !splice.remove)
		.map((splice) => splice.insert);
	const count = block.bytes[start + 2] ?? 0;
	const first = start + 4;
	if (block.bytes.length < first + count * 4) throw new VsdError('color-table');
	const entries = [
		...Array.from({ length: count }, (_, i) => block.bytes.subarray(first + i * 4, first + i * 4 + 3)),
		...added,
	];
	const found = entries.findIndex((entry) => entry[0] === red && entry[1] === green && entry[2] === blue);
	if (found >= 0) return found;
	if (entries.length >= MAX_COLORS) throw new VsdError('color-table-full');
	added.push(Uint8Array.of(red, green, blue, 0));
	const splices: VsdSplice[] = [
		{ offset: start + 2, remove: 1, insert: Uint8Array.of(entries.length + 1) },
		...added.map((insert) => ({ offset: first + count * 4, remove: 0, insert })),
	];
	if (start) {
		// A compressed table starts with its decoded size; Visio rejects a stale one.
		const size = new Uint8Array(4);
		const stored = dataView(block.bytes).getUint32(0, true);
		dataView(size).setUint32(0, stored + added.length * 4, true);
		splices.unshift({ offset: 0, remove: 4, insert: size });
	}
	sheets.blockEdits.set(block, splices);
	return entries.length;
}

/** `RGB(r,g,b)` in Visio's postfix form. */
function rgbFormula({ red, green, blue }: VsdRgb): Uint8Array {
	return Uint8Array.of(0x62, red, 0, 0x62, green, 0, 0x62, blue, 0, 0x7a, 0x83, 0, 0, 0x40, 0xfe);
}

/** Store named values in the cells of one row. */
function applyFields(
	sheets: VsdPageSheets,
	shapeId: number,
	section: number,
	row: number,
	fields: Readonly<Record<string, Field>>,
	changes: Readonly<Record<string, unknown>>,
): void {
	const sheet = sheets.get(shapeId);
	const put = (cell: number, value: Uint8Array, formula?: Uint8Array): void =>
		sheet.setBytes({ section, row, cell }, value, formula);
	// A colour and its transparency share bytes, so transparencies go last.
	const names = Object.keys(changes)
		.filter((name) => changes[name] !== undefined)
		.sort((a, b) => +(fields[a]?.kind === 'transparency') - +(fields[b]?.kind === 'transparency'));
	for (const name of names) {
		const field = Object.hasOwn(fields, name) ? fields[name]! : undefined;
		const value = changes[name];
		if (!field) throw new VsdError('unsupported-format-value');
		if (field.kind === 'length') {
			if (typeof value !== 'number' || !Number.isFinite(value) || value < field.min) invalid();
			const address = { section, row, cell: field.cell };
			applyVsdCellEdits(sheets, shapeId, [{ address, value: value as number }]);
		} else if (field.kind === 'whole') {
			if (!Number.isInteger(value) || (value as number) < 0 || (value as number) > field.max) invalid();
			put(field.cell, Uint8Array.of(value as number));
		} else if (field.kind === 'boolean') {
			if (typeof value !== 'boolean') invalid();
			put(field.cell, Uint8Array.of(+(value as boolean)));
		} else if (field.kind === 'name') {
			const index = field.names.indexOf(value as string);
			if (index < 0) invalid();
			put(field.cell, Uint8Array.of(index));
		} else if (field.kind === 'transparency') {
			if (!isUnit(value)) invalid();
			put(field.cell, Uint8Array.of(Math.round((value as number) * 255)));
		} else if (value === null && field.shift) {
			put(field.cell, Uint8Array.of(0, 0, 0, 0, 0));
		} else {
			if (typeof value !== 'object' || value === null) invalid();
			const { red, green, blue } = value as VsdRgb;
			const rgb = { red, green, blue };
			const index = colorIndex(sheets, rgb);
			const stored = sheet.bytes({ section, row, cell: field.cell });
			const bytes = Uint8Array.of(index + (field.shift ?? 0), red, green, blue, stored[4]!);
			put(field.cell, bytes, index < STANDARD_COLORS ? undefined : rgbFormula(rgb));
		}
	}
}

function editRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	row: number,
	fields: Readonly<Record<string, Field>>,
	changes: object,
): Uint8Array {
	const values = { ...changes };
	return editVsdSheets(input, pageId, (sheets) =>
		applyFields(sheets, shapeId, VSD_OBJECT_SECTION, row, fields, values),
	);
}

export function editVsdLine(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	changes: VsdLineChanges,
): Uint8Array {
	return editRow(input, pageId, shapeId, ROW_LINE, LINE_FIELDS, changes);
}

export function editVsdFill(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	changes: VsdFillChanges,
): Uint8Array {
	return editRow(input, pageId, shapeId, ROW_FILL, FILL_FIELDS, changes);
}

export function editVsdTextBlock(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	changes: VsdTextBlockChanges,
): Uint8Array {
	return editRow(input, pageId, shapeId, ROW_TEXT_BLOCK, TEXT_BLOCK_FIELDS, changes);
}

interface RunKind {
	readonly section: number;
	readonly list: number;
	readonly record: number;
	/** Mask of the cells that Visio stores as constants in a row without inheritance. */
	readonly constants: readonly number[];
}
const CHARACTER_RUNS: RunKind = {
	section: 3,
	list: 0x69,
	record: 0x94,
	constants: [255, 255, 255, 255, 255, 255, 0xe7, 2],
};
const PARAGRAPH_RUNS: RunKind = { section: 4, list: 0x6a, record: 0x95, constants: [255, 0x3e, 0, 0] };

/** Only the first row inherits from a master or style. Mark the cells of a later row that have no
 * formula as constants, the way Visio stores them. */
function standaloneRow(kind: RunKind, data: Uint8Array): Uint8Array {
	const { layout, blocks } = readVsdRecordCells(kind.record, data);
	const first = layout.flag + 1 + layout.maskBytes;
	const row = new Uint8Array(Math.max(data.length, first));
	row.set(data);
	row[layout.flag] = 1;
	kind.constants.forEach((bits, i) => (row[layout.flag + 1 + i]! |= bits));
	for (const { kind: blockKind, cell } of blocks) {
		if (blockKind === 2) row[layout.flag + 1 + (cell >>> 3)]! &= ~(1 << (cell & 7));
	}
	return row;
}

/** A new list chunk directly below a shape, holding the given rows with ids from zero. */
function newRunList(sheet: VsdSheet, kind: RunKind, rows: readonly Uint8Array[]): Uint8Array {
	const level = sheet.header.level + 1;
	const head = new Uint8Array(VSD_CHUNK_HEADER + 8 + 24 + rows.length * 4 + 4);
	const view = dataView(head);
	view.setUint32(0, kind.list, true);
	view.setUint32(4, sheet.header.list, true);
	view.setUint32(8, rows.length, true);
	view.setUint32(12, head.length - VSD_CHUNK_HEADER - 12, true);
	view.setUint16(16, level, true);
	head[18] = 0x50;
	view.setUint32(VSD_CHUNK_HEADER, 24, true);
	view.setUint32(VSD_CHUNK_HEADER + 4, rows.length * 4, true);
	view.setUint32(VSD_CHUNK_HEADER + 20, rows.length, true);
	view.setUint32(VSD_CHUNK_HEADER + 24, rows.length, true);
	rows.forEach((_, i) => view.setUint32(VSD_CHUNK_HEADER + 32 + i * 4, i, true));
	const records = rows.map((row, i) => newVsdRecord(kind.record, i, row, level + 1));
	const output = new Uint8Array(records.reduce((sum, item) => sum + item.length, head.length));
	output.set(head);
	let cursor = head.length;
	for (const record of records) {
		output.set(record, cursor);
		cursor += record.length;
	}
	return output;
}

/** Rows a shape would get from its master or text style, as records of its own. */
function inheritedRuns(sheets: VsdPageSheets, sheet: VsdSheet, kind: RunKind): Uint8Array[] {
	const list = sheet.master?.first(kind.list);
	if (list) {
		const bytes = sheet.master!.block.bytes;
		const rows = sheet.master!.children(list);
		return readVsdListIds(bytes, list).ids.map((id, index) => {
			const row = rows.find((chunk) => chunk.id === id && chunk.type === kind.record);
			if (!row) throw new VsdError('text-run-order');
			const data = inheritedVsdRecord(kind.record, vsdChunkData(bytes, row));
			return index ? standaloneRow(kind, data) : data;
		});
	}
	const style = sheets.formats.record(sheet, kind.record);
	if (!style) throw new VsdError('missing-text-style');
	const row = inheritedVsdRecord(kind.record, style.data);
	dataView(row).setUint32(0, 0, true);
	return [row];
}

/** Split the runs of a list so that both ends of a range fall between two runs. */
function splitRuns(
	sheet: VsdSheet,
	list: VsdChunk,
	kind: RunKind,
	total: number,
	range: VsdTextRange,
): VsdSplice[] {
	const bytes = sheet.block.bytes;
	const { ids } = readVsdListIds(bytes, list);
	const rows = sheet.children(list);
	const order: number[] = [];
	const splices: VsdSplice[] = [];
	let next = list.list;
	let start = 0;
	ids.forEach((id, index) => {
		const row = rows.find((chunk) => chunk.id === id && chunk.type === kind.record);
		if (!row || row.length < 4) throw new VsdError('text-run-order');
		const count = dataView(bytes).getUint32(row.start, true);
		const last = index === ids.length - 1;
		if (!count && !last) throw new VsdError('text-run-count');
		const end = count ? start + count : total;
		const cuts = [range.start, range.end].filter((cut) => cut > start && cut < end);
		order.push(id);
		const ends = [...new Set(cuts), end];
		let from = start;
		ends.forEach((to, part) => {
			// Zero means the rest of the text only in a list of one run.
			const stored = to - from;
			from = to;
			const data = vsdChunkData(bytes, row).slice();
			dataView(data).setUint32(0, stored, true);
			if (!part) {
				if (ends.length > 1) splices.push(replaceVsdChunkData(bytes, row, data));
				return;
			}
			const copy = newVsdRecord(kind.record, next, standaloneRow(kind, data), row.level);
			order.push(next++);
			splices.push({ offset: row.end, remove: 0, insert: copy });
		});
		start = end;
	});
	if (start !== total) throw new VsdError('text-run-count');
	if (order.length === ids.length) return [];
	return [replaceVsdListIds(bytes, list, order, next), ...splices];
}

/** Give a text range rows of its own, then change the cells of each row in it. */
function editRuns(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	kind: RunKind,
	range: VsdTextRange | undefined,
	change: (sheets: VsdPageSheets, row: number) => void,
): Uint8Array {
	let current = input;
	// One rewrite adds missing rows and one splits them; the third pass changes cells.
	for (let pass = 0; pass < 3; pass++) {
		let prepared = false;
		current = editVsdSheets(current, pageId, (sheets) => {
			const sheet = sheets.get(shapeId);
			const text = sheet.shape.text ?? sheet.master?.shape.text;
			if (!text) throw new VsdError('missing-shape-text');
			let { start, end } = range ?? { start: 0, end: text.length };
			if (!Number.isInteger(start) || !Number.isInteger(end) || start < 0 || end > text.length || start >= end) {
				throw new VsdError('invalid-text-range');
			}
			if (kind === PARAGRAPH_RUNS) {
				start = text.lastIndexOf('\n', start - 1) + 1;
				if (!range?.start) start = 0;
				const stop = text.indexOf('\n', end - 1);
				end = stop < 0 ? text.length : stop + 1;
			}
			const block = sheet.block;
			const add = (splices: VsdSplice[]): void => {
				sheets.blockEdits.set(block, splices);
				prepared = true;
			};
			const list = sheet.first(kind.list);
			if (!list) {
				const rows = inheritedRuns(sheets, sheet, kind);
				const at = sheet.chunks.at(-1)?.end ?? sheet.header.end;
				const { ids } = readVsdListIds(block.bytes, sheet.header);
				add([
					replaceVsdListIds(block.bytes, sheet.header, ids, sheet.header.list + 1),
					{ offset: at, remove: 0, insert: newRunList(sheet, kind, rows) },
				]);
				return;
			}
			const splices = splitRuns(sheet, list, kind, text.length, { start, end });
			if (splices.length) return add(splices);
			const rows = sheet.children(list);
			let from = 0;
			readVsdListIds(block.bytes, list).ids.forEach((id, row) => {
				const chunk = rows.find((item) => item.id === id && item.type === kind.record)!;
				const inside = from >= start && from < end;
				from += dataView(block.bytes).getUint32(chunk.start, true);
				if (inside) change(sheets, row);
			});
		});
		if (!prepared) return current;
	}
	throw new VsdError('text-run-layout');
}

export function editVsdCharacters(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	changes: VsdCharacterChanges,
	range?: VsdTextRange,
): Uint8Array {
	const { fontId, scale, ...rest } = { ...changes };
	const bits: [readonly [number, number], boolean][] = [];
	const fields: Record<string, unknown> = {};
	for (const [name, value] of Object.entries(rest)) {
		if (value === undefined) continue;
		const bit = Object.hasOwn(CHARACTER_BITS, name) ? CHARACTER_BITS[name] : undefined;
		if (!bit) fields[name] = value;
		else if (typeof value !== 'boolean') invalid();
		else bits.push([bit, value]);
	}
	if (scale !== undefined && !(scale >= 0.01 && scale <= 6)) invalid();
	return editRuns(input, pageId, shapeId, CHARACTER_RUNS, range, (sheets, row) => {
		const { section } = CHARACTER_RUNS;
		applyFields(sheets, shapeId, section, row, CHARACTER_FIELDS, fields);
		const sheet = sheets.get(shapeId);
		const { data } = sheet.own({ section, row, cell: 0 })!;
		const bytes = new Map([
			[STYLE_BYTE, data[STYLE_BYTE]!],
			[EFFECT_BYTE, data[EFFECT_BYTE]!],
		]);
		const place = (cell: number): number => (cell === 2 ? STYLE_BYTE : EFFECT_BYTE);
		for (const [[cell, bit], on] of bits) {
			const at = place(cell);
			bytes.set(at, on ? bytes.get(at)! | bit : bytes.get(at)! & ~bit);
		}
		for (const cell of new Set(bits.map(([[cell]]) => cell))) {
			sheet.setBytes({ section, row, cell }, Uint8Array.of(bytes.get(place(cell))!));
		}
		const word = (cell: number, value: number): void =>
			sheet.setBytes({ section, row, cell }, Uint8Array.of(value & 0xff, value >>> 8));
		if (fontId !== undefined) {
			if (sheets.formats.fontName(fontId) === undefined) throw new VsdError('unknown-font');
			word(FONT_CELL, fontId);
		}
		if (scale !== undefined) word(SCALE_CELL, Math.round(scale * 10_000));
	});
}

/** Paragraph formats cover whole paragraphs, so a range grows to the paragraphs it touches. */
export function editVsdParagraphs(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	changes: VsdParagraphChanges,
	range?: VsdTextRange,
): Uint8Array {
	const values = { ...changes };
	return editRuns(input, pageId, shapeId, PARAGRAPH_RUNS, range, (sheets, row) =>
		applyFields(sheets, shapeId, PARAGRAPH_RUNS.section, row, PARAGRAPH_FIELDS, values),
	);
}

const LAYER_CELLS = { visible: 4, printable: 5, locked: 7 } as const;

export function editVsdLayer(
	input: Uint8Array,
	pageId: number,
	layerIndex: number,
	changes: VsdLayerChanges,
): Uint8Array {
	const drawing = readVsdDrawing(input);
	const page = drawing.pages.find((item) => item.id === pageId);
	const record = page?.sheetRecord;
	if (!record) throw new VsdError('missing-page-sheet');
	const block: VsdBlock = record.block;
	const chunks = readVsdChunks(block.bytes);
	const index = chunks.findIndex((chunk) => chunk.start === record.offset);
	const layer = vsdDescendants(chunks, index).find(
		(chunk) => chunk.type === LAYER && chunk.id === layerIndex,
	);
	if (!layer) throw new VsdError('missing-layer');
	const data = vsdChunkData(block.bytes, layer);
	const cells = Object.entries({ ...changes }).flatMap(([name, value]): VsdCellChange[] => {
		if (value === undefined) return [];
		if (!Object.hasOwn(LAYER_CELLS, name) || typeof value !== 'boolean') return invalid();
		const cell = LAYER_CELLS[name as keyof typeof LAYER_CELLS];
		return [{ cell, value: Uint8Array.of(+value), origin: 'local' }];
	});
	if (!cells.length) return input;
	const splice = replaceVsdChunkData(block.bytes, layer, changeVsdCells(LAYER, data, cells));
	return rewriteVsdBlocks(input, drawing, new Map([[block, [splice]]]));
}
