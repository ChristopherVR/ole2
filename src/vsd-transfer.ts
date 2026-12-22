/** Copies a master from one binary Visio v11 drawing into another.
 *
 * Records name strings, fonts, colours and styles by their place in the tables of their drawing, so
 * each of them is looked up in the other drawing, or added there. */
import { vsdCellForm, type VsdCellForm } from './vsd-cell-values.js';
import { readVsdRecordCells, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	VSD_CHUNK_HEADER,
	vsdDescendants,
	type VsdChunk,
} from './vsd-chunks.js';
import { vsdColorAt, vsdColorIndex } from './vsd-colors.js';
import { encodeVsdNameEntries, readVsdNameEntries, readVsdUsedList, VsdEdit } from './vsd-edit.js';
import { VsdFormats } from './vsd-format.js';
import { readVsdFormula } from './vsd-formula.js';
import { flattenVsdInstances } from './vsd-instances.js';
import {
	copyVsdMasterHead,
	editVsdMaster,
	insertVsdMaster,
	readVsdMasterName,
	vsdMasterParts,
} from './vsd-masters.js';
import { readVsdDrawing, VsdError, type VsdDrawingData } from './vsd-reader.js';
import { joinBytes } from './vsd-records.js';
import { addVsdFont, addVsdStyle, readVsdFonts, readVsdStyleIds, readVsdStyles } from './vsd-styles.js';

const NONE = 0xffffffff;
const MASTERS = 0x1d;
const STYLES = 0x1a;
const STYLE = 0x4a;
const NAMES = 0xc9;
const CHARACTER = 0x94;
const PARAGRAPH = 0x95;
const SHEETS = new Set([0x46, 0x47, 0x48, 0x4d, 0x4e]);
/** Fill, line and text style in the data of a shape's header. */
const STYLE_LINKS = [34, 42, 50];
const STYLE_HEAD = 0x44;
/** A colour as the value of a cell that takes any kind. */
const ANY_COLOR = 0xfb;
/** Sections whose rows are addressed by the string that names them. */
const NAMED_SECTIONS = new Set([7, 9, 0xf0, 0xf2, 0xf3, 0xf4]);

const isStream = (format: number): boolean => [8, 12, 13].includes(format >>> 4);

/** Places of font ids in a record. */
function fontPlaces(type: number, data: Uint8Array): number[] {
	const cells = type === CHARACTER ? [0, 51, 52] : type === PARAGRAPH ? [9] : [];
	return cells.flatMap((cell) => {
		const { at } = vsdCellForm(type, cell)!;
		const id = at + 2 <= data.length ? dataView(data).getUint16(at, true) : 0;
		// Only the main font may be the first of the table; elsewhere 0 stands for none.
		return id === 0xffff || (!id && cell) ? [] : [at];
	});
}

class Transfer {
	readonly #strings = new Map<number, number>();

	constructor(
		private readonly source: VsdEdit,
		private readonly edit: VsdEdit,
		private readonly fonts: ReadonlyMap<number, number>,
	) {}

	string(index: number): number {
		if (index >= NONE - 3) return index;
		let copy = this.#strings.get(index);
		if (copy === undefined) {
			const text = this.source.string(index);
			if (text === undefined) throw new VsdError('missing-string');
			copy = this.edit.addString(text);
			this.#strings.set(index, copy);
		}
		return copy;
	}

	#color(data: Uint8Array, at: number, shift: number): void {
		const index = data[at]! - shift;
		// Behind the index stands the colour itself, which counts where the table has no entry.
		const color = index < 0 ? undefined : vsdColorAt({ drawing: this.source.drawing, blockEdits: new Map() }, index);
		if (color) data[at] = vsdColorIndex({ drawing: this.edit.drawing, blockEdits: this.edit.splices }, color) + shift;
	}

	#value(data: Uint8Array, form: VsdCellForm): void {
		if (form.kind === 'color') this.#color(data, form.at, form.shift);
		else if (form.kind === 'any' && data[form.at] === ANY_COLOR) this.#color(data, form.at + 1, 0);
	}

	/** Rewrite a record in place: nothing in it changes its length. */
	#record(type: number, data: Uint8Array): void {
		const view = dataView(data);
		for (const at of fontPlaces(type, data)) {
			const font = this.fonts.get(view.getUint16(at, true));
			if (font === undefined) throw new VsdError('missing-font');
			view.setUint16(at, font, true);
		}
		if (!vsdCellLayout(type)) return;
		const row = (at: number): void => {
			if (NAMED_SECTIONS.has(data[at + 4]!)) this.#row(view, at);
		};
		const { layout, blocks } = readVsdRecordCells(type, data);
		for (let cell = 0; cell < 64; cell++) {
			const form = vsdCellForm(type, cell);
			if (form && form.at < layout.flag) this.#value(data, form);
		}
		for (const { kind, offset, length } of blocks) {
			const start = offset + 6;
			if (kind === 3) for (let at = start; at < offset + length; at += 10) row(at + 4);
			if (kind !== 2) continue;
			const tokens = readVsdFormula(data.subarray(start, offset + length));
			if (!tokens) throw new VsdError('unsupported-formula');
			for (const { rowAt } of tokens) if (rowAt !== undefined) row(start + rowAt);
		}
	}

	/** Rows without a name are addressed by their place, which is no string of this sheet. */
	#row(view: DataView, at: number): void {
		const index = view.getUint32(at, true);
		if (this.named.has(index)) view.setUint32(at, this.string(index), true);
	}

	/** Strings that name rows of the sheets being copied. */
	readonly named = new Set<number>();

	/** The chunks of a block as the other drawing needs them. */
	chunks(bytes: Uint8Array, chunks: readonly VsdChunk[]): Uint8Array {
		const output = joinBytes(chunks.map((chunk) => bytes.subarray(chunk.offset, chunk.end)));
		let at = 0;
		for (const chunk of chunks) {
			const start = at + VSD_CHUNK_HEADER;
			const data = output.subarray(start, start + chunk.length);
			if (chunk.type === NAMES) data.set(this.names(data));
			else this.#record(chunk.type, data);
			at += chunk.end - chunk.offset;
		}
		return output;
	}

	names(data: Uint8Array): Uint8Array {
		return encodeVsdNameEntries(
			readVsdNameEntries(data).map((entry) => ({
				...entry,
				name: this.string(entry.name),
				universal: this.string(entry.universal),
			})),
		);
	}
}

/** Styles that the shapes use, with those they are based on, each behind its bases. */
function usedStyles(drawing: VsdDrawingData, ids: Iterable<number>): number[] {
	const block = drawing.blocks.find((item) => item.type === STYLES);
	const headers = new Map(
		(block ? readVsdChunks(block.bytes) : [])
			.filter((chunk) => chunk.type === STYLE)
			.map((chunk) => [chunk.id, readVsdStyleIds(block!.bytes, chunk)] as const),
	);
	const order = new Set<number>();
	const open = new Set<number>();
	const visit = (id: number): void => {
		if (order.has(id) || open.has(id)) return;
		const links = headers.get(id);
		if (!links) throw new VsdError('missing-style');
		if (open.size > 100) throw new VsdError('style-budget');
		open.add(id);
		for (const base of Object.values(links)) visit(base);
		open.delete(id);
		order.add(id);
	};
	for (const id of ids) visit(id);
	return [...order];
}

/** Copy a master of another drawing, with the styles and fonts that this one lacks. */
export function copyVsdMasterFrom(
	input: Uint8Array,
	from: Uint8Array,
	masterId: number,
	name?: string,
): { bytes: Uint8Array; id: number } {
	// Shapes in the master that are instances of other masters become independent.
	let own = from;
	for (let left = 100; ; left--) {
		const master = readVsdDrawing(own).masters.find(({ id }) => id === masterId);
		if (!master || master.issue || !left) throw new VsdError('missing-master');
		const inner = master.shapes.find(({ masterPageId = NONE }) => masterPageId !== NONE)?.masterPageId;
		if (inner === undefined) break;
		own = editVsdMaster(own, masterId, (bytes, pageId) =>
			flattenVsdInstances(bytes, pageId, { masterId: inner }),
		);
	}
	const source = new VsdEdit(own);
	const { drawing } = source;
	const parts = vsdMasterParts(drawing, masterId).map((block) => ({
		block,
		chunks: isStream(block.format) ? readVsdChunks(block.bytes) : [],
	}));
	const sheets = parts.flatMap(({ block, chunks }) =>
		chunks.filter((chunk) => SHEETS.has(chunk.type)).map((chunk) => ({ block, chunk })),
	);

	const formats = new VsdFormats(drawing);
	const styleNames = new Map(readVsdStyles(drawing, formats).map((style) => [style.id, style.name]));
	const styles = usedStyles(
		drawing,
		sheets.flatMap(({ block, chunk }) => Object.values(readVsdStyleIds(block.bytes, chunk))),
	);
	const styleIds = new Map<number, number>();
	const target = readVsdDrawing(input);
	const known = readVsdStyles(target, new VsdFormats(target));
	const missing = styles.filter((id) => {
		const title = styleNames.get(id);
		if (title === undefined) throw new VsdError('unnamed-style');
		const found = known.find((style) => style.name?.toLowerCase() === title.toLowerCase());
		if (found) styleIds.set(id, found.id);
		return !found;
	});
	const styleBlock = drawing.blocks.find((item) => item.type === STYLES);
	const styleChunks = styleBlock ? readVsdChunks(styleBlock.bytes) : [];
	const copied = missing.map((id) => {
		const header = styleChunks.find((chunk) => chunk.type === STYLE && chunk.id === id)!;
		return { id, header, below: vsdDescendants(styleChunks, styleChunks.indexOf(header)) };
	});

	// Fonts first, because each is a block of its own.
	let bytes = input;
	const fonts = new Map<number, number>();
	const fontNames = new Map(readVsdFonts(drawing, formats).map((font) => [font.id, font.name]));
	const records = [
		...parts.map(({ block, chunks }) => ({ bytes: block.bytes, chunks })),
		...copied.map(({ below }) => ({ bytes: styleBlock!.bytes, chunks: below })),
	];
	const named = new Set<number>();
	for (const part of records) {
		for (const chunk of part.chunks) {
			const data = vsdChunkData(part.bytes, chunk);
			if (chunk.type === NAMES) for (const entry of readVsdNameEntries(data)) named.add(entry.name);
			for (const at of fontPlaces(chunk.type, data)) {
				const id = dataView(data).getUint16(at, true);
				if (fonts.has(id)) continue;
				const font = fontNames.get(id);
				if (font === undefined) throw new VsdError('missing-font');
				const added = addVsdFont(bytes, font);
				bytes = added.bytes;
				fonts.set(id, added.id);
			}
		}
	}

	const edit = new VsdEdit(bytes);
	const transfer = new Transfer(source, edit, fonts);
	for (const index of named) transfer.named.add(index);
	const content = parts.map(({ block, chunks }) => {
		const { index, type, format } = block;
		return {
			index,
			type,
			format,
			data: chunks.length ? transfer.chunks(block.bytes, chunks) : new Uint8Array(source.data(block)),
		};
	});
	const styleContent = copied.map(({ below }) => transfer.chunks(styleBlock!.bytes, below));
	bytes = edit.apply();

	for (const [i, { id, header }] of copied.entries()) {
		const links = readVsdStyleIds(styleBlock!.bytes, header);
		const basedOn = Object.fromEntries(
			Object.entries(links).map(([key, base]) => [key, styleIds.get(base) ?? 0]),
		);
		const added = addVsdStyle(bytes, styleNames.get(id)!, basedOn, {
			head: new Uint8Array(styleBlock!.bytes.subarray(header.start + 8, header.start + 8 + STYLE_HEAD)),
			level: header.level,
			content: styleContent[i]!,
			next: header.list,
		});
		bytes = added.bytes;
		styleIds.set(id, added.id);
	}

	for (const { data } of content.filter((_, i) => parts[i]!.chunks.length)) {
		const view = dataView(data);
		for (const chunk of readVsdChunks(data)) {
			if (!SHEETS.has(chunk.type) || chunk.length < STYLE_LINKS[2]! + 4) continue;
			for (const at of STYLE_LINKS) {
				const style = styleIds.get(view.getUint32(chunk.start + at, true));
				if (style !== undefined) view.setUint32(chunk.start + at, style, true);
			}
		}
	}
	const used = source.usedList(masterId, 0, MASTERS);
	const strings = used ? readVsdUsedList(source.data(used)) : [];
	const last = new VsdEdit(bytes);
	const final = new Transfer(source, last, fonts);
	const title = name ?? readVsdMasterName(drawing, masterId);
	if (title === undefined) throw new VsdError('invalid-name');
	return insertVsdMaster(last, title, content, {
		strings: strings.map((index) => final.string(index)),
		fonts: [...fonts.values()],
		head: copyVsdMasterHead(drawing, masterId),
	});
}
