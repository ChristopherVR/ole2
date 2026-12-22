/** Formatting that applies to a binary Visio v11 shape.
 *
 * A record on the shape holds complete, already evaluated values. Without one, the shape uses its
 * master shape's record, and otherwise the first record in its chain of line, fill or text styles.
 * Verified against the ShapeSheet values that Visio 16 reports for the owned fixtures. */
import { readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	vsdDescendants,
	type VsdChunk,
} from './vsd-chunks.js';
import { VsdError, type VsdBlock, type VsdDrawingData, type VsdShapeData } from './vsd-reader.js';
import { findVsdMaster, VsdSheet } from './vsd-sheet.js';

const NONE = 0xffffffff;
const STYLE_SHEET = 0x4a;
const MAX_STYLE_DEPTH = 64;
const LINE = 0x85;
const FILL = 0x86;
const TEXT_BLOCK = 0x87;
const CHARACTER = 0x94;
const PARAGRAPH = 0x95;

/** Where the values were found. */
export type VsdFormatSource = 'shape' | 'master' | 'style';

export interface VsdColor {
	/** Position in the drawing's colour table. */
	readonly index: number;
	readonly red: number;
	readonly green: number;
	readonly blue: number;
	/** 0 is opaque and 1 is invisible. */
	readonly transparency: number;
}

/** Lengths are inches. Patterns, arrows and caps are Visio's own numbers. */
export interface VsdLineFormat {
	readonly weight: number;
	readonly color: VsdColor;
	readonly pattern: number;
	readonly rounding: number;
	readonly beginArrow: number;
	readonly endArrow: number;
	readonly beginArrowSize: number;
	readonly endArrowSize: number;
	/** 0 round, 1 square, 2 extended. */
	readonly cap: number;
}

export interface VsdFillFormat {
	readonly foreground: VsdColor;
	readonly background: VsdColor;
	/** 0 is no fill and 1 is solid. */
	readonly pattern: number;
	readonly shadowForeground: VsdColor;
	readonly shadowBackground: VsdColor;
	readonly shadowPattern: number;
}

export interface VsdTextBlockFormat {
	readonly leftMargin: number;
	readonly rightMargin: number;
	readonly topMargin: number;
	readonly bottomMargin: number;
	readonly verticalAlign: 'top' | 'middle' | 'bottom';
	/** Undefined while the text has no background. */
	readonly background?: VsdColor;
	readonly defaultTabStop: number;
	readonly vertical: boolean;
}

export interface VsdCharacterFormat {
	readonly fontId: number;
	readonly fontName?: string;
	readonly color: VsdColor;
	/** Font size in inches; multiply by 72 for points. */
	readonly size: number;
	/** Horizontal scale, 1 for normal width. */
	readonly scale: number;
	readonly bold: boolean;
	readonly italic: boolean;
	readonly underline: boolean;
	readonly doubleUnderline: boolean;
	readonly strikethrough: boolean;
	readonly smallCaps: boolean;
	readonly letterCase: 'normal' | 'upper' | 'capitalized';
	readonly position: 'normal' | 'superscript' | 'subscript';
}

export interface VsdParagraphFormat {
	readonly firstIndent: number;
	readonly leftIndent: number;
	readonly rightIndent: number;
	/** Negative values are multiples of the line height, positive ones inches. */
	readonly lineSpacing: number;
	readonly spaceBefore: number;
	readonly spaceAfter: number;
	readonly align: 'left' | 'center' | 'right' | 'justify' | 'distributed';
	/** 0 is no bullet. */
	readonly bullet: number;
}

export interface VsdPicture {
	readonly kind: 'metafile' | 'bitmap' | 'ole' | 'enhanced-metafile';
	/** Known only for bitmaps in a file format of their own; other bitmaps have no file header. */
	readonly contentType?: 'image/jpeg' | 'image/gif' | 'image/tiff' | 'image/png';
	readonly data: Uint8Array;
}

/** Characters `start` to `end` of the stored text share one format. */
export type VsdTextRun<T> = T & { readonly start: number; readonly end: number };

export interface VsdLayer {
	readonly index: number;
	readonly name: string;
	readonly visible: boolean;
	readonly printable: boolean;
	readonly locked: boolean;
	readonly color?: VsdColor;
}

const PICTURE_KINDS = new Map<number, VsdPicture['kind']>([
	[0, 'metafile'],
	[1, 'bitmap'],
	[2, 'ole'],
	[4, 'enhanced-metafile'],
]);
const PICTURE_CONTENT_TYPES = [
	undefined,
	'image/jpeg',
	'image/gif',
	'image/tiff',
	'image/png',
] as const;

export const VSD_ALIGNMENTS = ['left', 'center', 'right', 'justify', 'distributed'] as const;
export const VSD_VERTICAL_ALIGNMENTS = ['top', 'middle', 'bottom'] as const;
export const VSD_LETTER_CASES = ['normal', 'upper', 'capitalized'] as const;
export const VSD_TEXT_POSITIONS = ['normal', 'superscript', 'subscript'] as const;

function requireLength(data: Uint8Array, length: number): DataView {
	if (data.length < length) throw new VsdError('format-record');
	return dataView(data);
}

function finite(value: number): number {
	if (!Number.isFinite(value)) throw new VsdError('non-finite-format');
	return value;
}

export function readVsdColor(data: Uint8Array, offset: number): VsdColor {
	return Object.freeze({
		index: data[offset]!,
		red: data[offset + 1]!,
		green: data[offset + 2]!,
		blue: data[offset + 3]!,
		transparency: data[offset + 4]! / 255,
	});
}

function readLine(data: Uint8Array): VsdLineFormat {
	const view = requireLength(data, 29);
	return Object.freeze({
		weight: finite(view.getFloat64(1, true)),
		color: readVsdColor(data, 9),
		pattern: data[14]!,
		rounding: finite(view.getFloat64(16, true)),
		beginArrow: data[25]!,
		endArrow: data[26]!,
		beginArrowSize: data[28]!,
		endArrowSize: data[24]!,
		cap: data[27]!,
	});
}

function readFill(data: Uint8Array): VsdFillFormat {
	requireLength(data, 22);
	return Object.freeze({
		foreground: readVsdColor(data, 0),
		background: readVsdColor(data, 5),
		pattern: data[10]!,
		shadowForeground: readVsdColor(data, 11),
		shadowBackground: readVsdColor(data, 16),
		shadowPattern: data[21]!,
	});
}

function readTextBlock(data: Uint8Array): VsdTextBlockFormat {
	const view = requireLength(data, 64);
	const background = data[37]!;
	return Object.freeze({
		leftMargin: finite(view.getFloat64(1, true)),
		rightMargin: finite(view.getFloat64(10, true)),
		topMargin: finite(view.getFloat64(19, true)),
		bottomMargin: finite(view.getFloat64(28, true)),
		verticalAlign: VSD_VERTICAL_ALIGNMENTS[data[36]!] ?? 'top',
		// The stored index is one more than the colour's; 0 and 255 mean no background.
		...(background && background !== 0xff
			? { background: Object.freeze({ ...readVsdColor(data, 37), index: background - 1 }) }
			: {}),
		defaultTabStop: finite(view.getFloat64(43, true)),
		vertical: !!data[63],
	});
}

/** Reads formats of one drawing; styles, fonts and masters are looked up on demand. */
export class VsdFormats {
	#styles?: Map<number, { readonly header: VsdChunk; readonly chunks: readonly VsdChunk[] }>;
	#styleBlock?: VsdBlock;
	#fonts?: Map<number, string>;
	#strings?: Map<number, string>;
	#pageNames?: Map<number, string>;
	readonly #sheets = new WeakMap<VsdShapeData, VsdSheet>();

	constructor(readonly drawing: VsdDrawingData) {}

	sheet(shape: VsdShapeData, siblings: readonly VsdShapeData[]): VsdSheet {
		let sheet = this.#sheets.get(shape);
		if (!sheet) {
			sheet = new VsdSheet(shape, findVsdMaster(this.drawing, shape, siblings));
			this.#sheets.set(shape, sheet);
		}
		return sheet;
	}

	pageName(id: number): string | undefined {
		this.#pageNames ??= readVsdNames(this.drawing, 0x27);
		return this.#pageNames.get(id);
	}

	/** A string of the drawing's string table. */
	string(index: number): string | undefined {
		this.#strings ??= readVsdStrings(this.drawing);
		return this.#strings.get(index);
	}

	fontName(id: number): string | undefined {
		if (!this.#fonts) {
			this.#fonts = new Map();
			for (const block of this.drawing.blocks) {
				if (block.type !== 0xd7) continue;
				// A compressed block starts with its size, then four bytes of character set flags.
				const start = block.format & 2 ? 8 : 4;
				const name = readZeroTerminated(block.bytes, start, 32);
				if (name) this.#fonts.set(block.index, name);
			}
		}
		return this.#fonts.get(id);
	}

	/** First record of a type in a style chain. Links 34, 42 and 50 are fill, line and text. */
	styleRecord(type: number, styleId: number): Uint8Array | undefined {
		const link = type === FILL ? 34 : type === LINE ? 42 : 50;
		const styles = this.#readStyles();
		const seen = new Set<number>();
		for (let id = styleId; id !== NONE && !seen.has(id) && seen.size < MAX_STYLE_DEPTH; ) {
			seen.add(id);
			const style = styles.get(id);
			if (!style) return undefined;
			const bytes = this.#styleBlock!.bytes;
			const record = style.chunks.find((chunk) => chunk.type === type);
			if (record) return vsdChunkData(bytes, record);
			if (style.header.length < link + 4) return undefined;
			id = dataView(bytes).getUint32(style.header.start + link, true);
		}
		return undefined;
	}

	#readStyles(): Map<number, { header: VsdChunk; chunks: readonly VsdChunk[] }> {
		if (this.#styles) return this.#styles;
		this.#styles = new Map();
		this.#styleBlock = this.drawing.blocks.find((block) => block.type === 0x1a);
		if (!this.#styleBlock) return this.#styles;
		const chunks = readVsdChunks(this.#styleBlock.bytes);
		chunks.forEach((header, index) => {
			if (header.type !== STYLE_SHEET) return;
			this.#styles!.set(header.id, { header, chunks: vsdDescendants(chunks, index) });
		});
		return this.#styles;
	}

	/** Style ids a shape uses for a record type, nearest first. */
	#styleId(sheet: VsdSheet, type: number): number {
		const link = type === FILL ? 34 : type === LINE ? 42 : 50;
		for (let at: VsdSheet | undefined = sheet; at; at = at.master) {
			if (at.header.length < link + 4) continue;
			const id = dataView(at.block.bytes).getUint32(at.header.start + link, true);
			if (id !== NONE) return id;
		}
		return NONE;
	}

	/** The record that supplies a shape's values, and where it was found. */
	record(
		sheet: VsdSheet,
		type: number,
	): { readonly data: Uint8Array; readonly source: VsdFormatSource } | undefined {
		const own = sheet.first(type);
		if (own) return { data: vsdChunkData(sheet.block.bytes, own), source: 'shape' };
		const master = sheet.master?.first(type);
		if (master) {
			return { data: vsdChunkData(sheet.master!.block.bytes, master), source: 'master' };
		}
		const data = this.styleRecord(type, this.#styleId(sheet, type));
		return data && { data, source: 'style' };
	}

	line(sheet: VsdSheet): VsdLineFormat | undefined {
		const record = this.record(sheet, LINE);
		return record && readLine(record.data);
	}

	fill(sheet: VsdSheet): VsdFillFormat | undefined {
		const record = this.record(sheet, FILL);
		return record && readFill(record.data);
	}

	textBlock(sheet: VsdSheet): VsdTextBlockFormat | undefined {
		const record = this.record(sheet, TEXT_BLOCK);
		return record && readTextBlock(record.data);
	}

	#character(data: Uint8Array): VsdCharacterFormat {
		const view = requireLength(data, 27);
		const style = data[11]!;
		const effects = data[26]!;
		const fontId = view.getUint16(4, true);
		const fontName = this.fontName(fontId);
		return {
			fontId,
			...(fontName === undefined ? {} : { fontName }),
			color: readVsdColor(data, 6),
			size: finite(view.getFloat64(18, true)),
			scale: view.getUint16(14, true) / 10_000,
			bold: !!(style & 1),
			italic: !!(style & 2),
			underline: !!(style & 4),
			doubleUnderline: !!(effects & 1),
			strikethrough: !!(effects & 4),
			smallCaps: !!(style & 8),
			letterCase: VSD_LETTER_CASES[data[12]!] ?? 'normal',
			position: VSD_TEXT_POSITIONS[data[13]!] ?? 'normal',
		};
	}

	#paragraph(data: Uint8Array): VsdParagraphFormat {
		const view = requireLength(data, 60);
		const at = (cell: number): number => finite(view.getFloat64(5 + cell * 9, true));
		return {
			firstIndent: at(0),
			leftIndent: at(1),
			rightIndent: at(2),
			lineSpacing: at(3),
			spaceBefore: at(4),
			spaceAfter: at(5),
			align: VSD_ALIGNMENTS[data[58]!] ?? 'left',
			bullet: data[59]!,
		};
	}

	/** Runs over the text in effect; a run that ends past the text is cut to it. */
	#runs<T extends object>(
		sheet: VsdSheet,
		length: number,
		listType: number,
		type: number,
		read: (data: Uint8Array) => T,
	): readonly VsdTextRun<T>[] {
		if (!length) return Object.freeze([]);
		for (let at: VsdSheet | undefined = sheet; at; at = at.master) {
			const list = at.first(listType);
			if (!list) continue;
			const bytes = at.block.bytes;
			const rows = at.children(list);
			const runs: VsdTextRun<T>[] = [];
			let start = 0;
			for (const id of readVsdListIds(bytes, list).ids) {
				const row = rows.find((chunk) => chunk.id === id && chunk.type === type);
				if (!row) throw new VsdError('text-run-order');
				const data = vsdChunkData(bytes, row);
				const count = requireLength(data, 4).getUint32(0, true);
				const end = count ? Math.min(length, start + count) : length;
				if (end > start) runs.push(Object.freeze({ start, end, ...read(data) }));
				start = end;
			}
			if (start < length && runs.length) {
				runs.push(Object.freeze({ ...runs.pop()!, end: length }));
			}
			if (runs.length) return Object.freeze(runs);
		}
		const data = this.styleRecord(type, this.#styleId(sheet, type));
		return Object.freeze(data ? [Object.freeze({ start: 0, end: length, ...read(data) })] : []);
	}

	characters(sheet: VsdSheet, length: number): readonly VsdTextRun<VsdCharacterFormat>[] {
		return this.#runs(sheet, length, 0x69, CHARACTER, (data) => this.#character(data));
	}

	paragraphs(sheet: VsdSheet, length: number): readonly VsdTextRun<VsdParagraphFormat>[] {
		return this.#runs(sheet, length, 0x6a, PARAGRAPH, (data) => this.#paragraph(data));
	}

	/** The stored bytes of an embedded picture or object. */
	picture(sheet: VsdSheet): VsdPicture | undefined {
		const type = sheet.first(0x98) ?? sheet.master?.first(0x98);
		const owner = sheet.first(0x0c) ? sheet : sheet.master;
		const chunk = owner?.first(0x0c);
		if (!type || !chunk) return undefined;
		const source = sheet.first(0x98) ? sheet : sheet.master!;
		const head = vsdChunkData(source.block.bytes, type);
		const view = requireLength(head, 53);
		const kind = PICTURE_KINDS.get(view.getUint16(36, true));
		if (!kind) return undefined;
		const contentType =
			kind === 'bitmap' ? PICTURE_CONTENT_TYPES[view.getUint32(49, true)] : undefined;
		return Object.freeze({
			kind,
			...(contentType ? { contentType } : {}),
			data: vsdChunkData(owner!.block.bytes, chunk).slice(),
		});
	}

	/** Layer numbers that a shape is assigned to. */
	layerIndexes(sheet: VsdSheet): readonly number[] {
		const record = this.record(sheet, 0xa7);
		if (!record) return Object.freeze([]);
		const text = firstString(record.data, 6);
		return Object.freeze(text ? text.split(';').map(Number).filter(Number.isInteger) : []);
	}

	/** Layers of the page that owns a sheet record. */
	layers(sheetRecord: VsdShapeData['headerRecord']): readonly VsdLayer[] {
		if (!sheetRecord) return Object.freeze([]);
		const bytes = sheetRecord.block.bytes;
		const chunks = readVsdChunks(bytes);
		const owned = vsdDescendants(
			chunks,
			chunks.findIndex((chunk) => chunk.start === sheetRecord.offset),
		);
		return Object.freeze(
			owned
				// A deleted layer leaves its number behind.
				.filter((chunk) => chunk.type === 0xa8 && bytes[chunk.start + 13] !== 1)
				.map((chunk) => {
					const data = vsdChunkData(bytes, chunk);
					requireLength(data, 33);
					const name = readVsdRecordCells(0xa8, data).blocks.find(
						(block) => block.kind === 2 && block.cell === 0,
					);
					return Object.freeze({
						index: chunk.id,
						name: name ? (firstString(data, name.offset) ?? '') : '',
						visible: !!data[14],
						printable: !!data[15],
						locked: !!data[17],
						...(data[8] === 0xff ? {} : { color: readVsdColor(data, 8) }),
					});
				}),
		);
	}
}

function readZeroTerminated(bytes: Uint8Array, start: number, limit: number): string {
	let end = start;
	while (end + 1 < bytes.length && end - start < limit * 2 && (bytes[end] || bytes[end + 1])) end += 2;
	return new TextDecoder('utf-16le').decode(bytes.subarray(start, end));
}

/** Text of a formula block that is a single string constant. */
function firstString(data: Uint8Array, block: number): string | undefined {
	if (data.length < block + 11 || (data[block + 6] !== 0x60 && data[block + 6] !== 0x69)) return undefined;
	const long = data[block + 6] === 0x69;
	const start = block + (long ? 11 : 8);
	const end = start + (long ? dataView(data).getUint32(block + 7, true) : data[block + 7]!) * 2;
	// A zero ends the text, and nothing may follow it in the formula.
	if (end + 2 >= data.length || data[end + 2] !== 0xfe) return undefined;
	// A quotation mark is stored twice, as in the formula.
	return new TextDecoder('utf-16le').decode(data.subarray(start, end)).replaceAll('""', '"');
}

function readVsdStrings(drawing: VsdDrawingData): Map<number, string> {
	const strings = new Map<number, string>();
	for (const block of drawing.blocks) {
		if (block.type !== 0x33 || block.parent?.type !== 0x32) continue;
		const text = readZeroTerminated(block.bytes, block.format & 2 ? 8 : 4, 0x7fff);
		if (text) strings.set(block.index, text);
	}
	return strings;
}

/** String constant of a cell of a record. */
export function firstVsdString(type: number, data: Uint8Array, cell: number): string | undefined {
	const formula = readVsdRecordCells(type, data).blocks.find(
		(block) => block.kind === 2 && block.cell === cell,
	);
	return formula && firstString(data, formula.offset);
}

/** Names of pages, masters and styles, by the id their name index refers to. */
export function readVsdNames(drawing: VsdDrawingData, ownerType: number): Map<number, string> {
	const result = new Map<number, string>();
	const strings = readVsdStrings(drawing);
	const index = drawing.blocks.find(
		(block) => block.type === 0xc9 && block.parent?.type === ownerType,
	);
	if (!index) return result;
	const start = index.format & 2 ? 4 : 0;
	const view = dataView(index.bytes);
	if (index.bytes.length < start + 4) return result;
	const count = Math.min(
		view.getUint32(start, true),
		Math.floor((index.bytes.length - start - 4) / 13),
	);
	for (let i = 0; i < count; i++) {
		const name = strings.get(view.getUint32(start + 4 + i * 13, true));
		if (name) result.set(view.getUint32(start + 12 + i * 13, true), name);
	}
	return result;
}
