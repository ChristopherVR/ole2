/** Builds the sheets of an old drawing again, chunk by chunk.
 *
 * The reader already gives the records of versions 5 and 6 the layout of version 11. Here every
 * list gets the header, marker and order that Visio 16 gives a list of its kind, and only records
 * that version 11 knows are taken over. What names a string, a font, a style or a master is
 * moved to its new number, and whatever has no place goes into the list of what is lost. */
import { vsdCellForm, vsdFormLength } from './vsd-cell-values.js';
import { readVsdRecordCells, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdChunks, type VsdChunk } from './vsd-chunks.js';
import { encodeVsdNameEntries, readVsdNameEntries } from './vsd-edit.js';
import { readVsdFormula } from './vsd-formula.js';
import { NO_ROW } from './vsd-legacy.js';
import { vsdImageRecord, vsdPictureFormat } from './vsd-pictures.js';
import { VsdError } from './vsd-reader.js';
import { f64, joinBytes, u32, vsdCellBlock, vsdChunk, vsdFormula, vsdFormulaCode as code, vsdList } from './vsd-records.js';
import { newVsdRecord } from './vsd-shape-edit.js';

const NONE = 0xffffffff;
const PAGE = 0x15;
const STYLES = 0x1a;
const STYLE = 0x4a;
const DOCUMENT = 0x31;
const DOCUMENT_SHEET = 0x4f;
const PAGE_SHEET = 0x46;
const GROUP = 0x47;
const SHAPE = 0x48;
const FOREIGN = 0x4e;
const NAMES = 0xc9;
const TEXT = 0x0e;
const PICTURE = 0x0c;
const OBJECT = 0x1f;
const UNIQUE_ID = 0x42;
const BOUNDS = 0x28;
const DATA_LIST = 0x2c;
const DATA_TEXT = 0x2d;
const DATA_POINTS = 0xd1;
const PROPERTIES = 0x68;
const GEOMETRY = 0x6c;
const CHILDREN = 0x65;
const CHILD = 0x83;
const IMAGE = 0x98;
const TRANSFORM = 0x9b;
const CHARACTER = 0x94;
const PARAGRAPH = 0x95;
const FIELD = 0xa1;
const CONNECTION = 0x99;
const GUIDE = 0x4d;
const SHAPES = new Set([GROUP, SHAPE, GUIDE, FOREIGN]);
/** Switches of a path, and a line that has no ends. */
const SECTION = 0x89;
const ENDLESS_LINE = 0x8d;
const DRAWING_UNIT = 0x40;
const SHEETS = new Set([...SHAPES, PAGE_SHEET, STYLE, DOCUMENT_SHEET]);
/** Rows of each list, besides their names. */
const ROWS: ReadonlyMap<number, readonly number[]> = new Map([
	[0x64, [0x9e]],
	[CHILDREN, [CHILD]],
	[0x66, [FIELD]],
	[0x67, [0xb4]],
	[0x69, [CHARACTER]],
	[0x6a, [PARAGRAPH]],
	// Tab stops; the type depends on how many there are.
	[0x6b, [0x88, 0x96, 0x97, 0xb5, 0xc2]],
	[GEOMETRY, [0x89, 0x8a, 0x8b, 0x8c, 0x8d, 0x8f, 0x90, 0xa5, 0xa6, 0xc1, 0xc3]],
	[0x6d, [0xb6]],
	[0x6e, [0xa9]],
	[0x6f, [0xa8]],
	[0x70, [0xaa]],
	[0x71, [CONNECTION]],
]);
/** Lists whose rows have names. */
const NAMED = new Set([0x67, 0x6d, 0x6e, 0x70]);
/** Sections whose rows are addressed by the string that names them. Connection points have no
 * names in these versions. */
const NAMED_SECTIONS = new Set([9, 0xf0, 0xf2, 0xf3, 0xf4]);
/** Place of a guide, as version 5 has it. It is empty since then. */
const GUIDE_BOX = 0x82;
const GUIDE_BOX_SIZE = 22;
/** Links of a shape in the data of its header: to its parent, the instance it belongs to, and the
 * master and shape that it copies; then the styles of its fill, line and text. */
const LINKS = { parent: 10, root: 14, master: 18, masterShape: 26, fill: 34, line: 42, text: 50, flags: 54 };
const HEAD = 0x44;
const TEXT_HEAD = 8;
/** An invented name, such as `Row_1`. */
const UNNAMED = 0x11;
const NAMELESS_TEXT = 0xfffffffb;
const TEXT_INHERITED = 0xfffffffe;

export interface VsdUpgradeMaps {
	/** New index of a string; undefined for one that the drawing does not hold. */
	string(index: number): number | undefined;
	/** Strings that name something. */
	readonly named: ReadonlySet<number>;
	font(id: number): number;
	readonly styles: ReadonlySet<number>;
	readonly masters: ReadonlySet<number>;
	readonly lost: Set<string>;
	/** Version 5 does not say which names Visio made up. */
	readonly plainNames: boolean;
	/** Whether a string is a name that the reader gave to a row. */
	rowName(index: number): boolean;
}

export interface VsdUpgradedStream {
	readonly bytes: Uint8Array;
	readonly strings: number[];
	readonly fonts: number[];
}

interface Item {
	readonly chunk: VsdChunk;
	readonly data: Uint8Array;
	/** The same with the trailer, where a list has the last of its ids. */
	readonly whole: Uint8Array;
	readonly children: Item[];
}

interface Size {
	readonly width: number;
	readonly height: number;
}

function tree(bytes: Uint8Array): Item[] {
	const top: Item[] = [];
	const open: Item[] = [];
	for (const chunk of readVsdChunks(bytes)) {
		while (open.length && open.at(-1)!.chunk.level >= chunk.level) open.pop();
		const item: Item = { chunk, data: vsdChunkData(bytes, chunk), whole: bytes.subarray(chunk.start, chunk.end), children: [] };
		(open.at(-1)?.children ?? top).push(item);
		open.push(item);
	}
	return top;
}

/** Ids of a list in its own order, followed by children that it does not mention. */
function orderedIds({ whole: data }: Item, children: readonly Item[]): number[] {
	const known = new Set(children.map(({ chunk }) => chunk.id));
	const ids: number[] = [];
	if (data.length >= 8) {
		const view = dataView(data);
		const first = 8 + view.getUint32(0, true);
		const count = view.getUint32(4, true) >>> 2;
		for (let i = 0; i < count && first + i * 4 + 4 <= data.length; i++) ids.push(view.getUint32(first + i * 4, true));
	}
	return [...new Set([...ids.filter((id) => known.has(id)), ...known])];
}

export class VsdSheetUpgrade {
	readonly #strings = new Set<number>();
	readonly #fonts = new Set<number>();
	readonly #output: Uint8Array[] = [];
	/** Shapes of the stream. */
	#shapes = new Map<number, Item>();

	constructor(readonly maps: VsdUpgradeMaps) {}

	/** The chunks of a page behind the first one, or those of a shape or sheet of a master. */
	sheets(bytes: Uint8Array): VsdUpgradedStream {
		const items = tree(bytes).flatMap((item) => (item.chunk.type === PAGE ? item.children : [item]));
		for (const item of items) if (SHAPES.has(item.chunk.type)) this.#shapes.set(item.chunk.id, item);
		for (const item of items) {
			if (SHEETS.has(item.chunk.type)) this.#sheet(item);
			else this.#unknown(item);
		}
		return this.#result();
	}

	/** All styles. `preset` has the first one as Visio has it now, with settings that are new since. */
	styles(bytes: Uint8Array, preset: Uint8Array): VsdUpgradedStream {
		const root = tree(bytes).find(({ chunk }) => chunk.type === STYLES);
		if (!root) throw new VsdError('missing-styles');
		const first = tree(preset)[0]!.children.find(({ chunk }) => chunk.id === 0)!;
		const next = this.#next(root, root.children);
		this.#output.push(vsdList(STYLES, NONE, 0, [], next, 0, new Uint8Array(28)));
		// Styles and their names stand in the order of their ids.
		for (const item of [...root.children].sort((a, b) => a.chunk.id - b.chunk.id)) {
			const { type, id } = item.chunk;
			if (type === STYLE) this.#sheet(id ? item : withDefaults(item, first));
			else if (type === NAMES) this.#names(item, 0x50, 0);
			else this.#unknown(item);
		}
		return this.#result();
	}

	/** The sheets of the drawing itself and of the format of new shapes. */
	document(bytes: Uint8Array): VsdUpgradedStream {
		const root = tree(bytes).find(({ chunk }) => chunk.type === DOCUMENT);
		if (!root) throw new VsdError('missing-document-sheet');
		const kept = root.children.filter(({ chunk }) => [DOCUMENT_SHEET, SHAPE, NAMES].includes(chunk.type));
		this.#output.push(vsdList(DOCUMENT, NONE, 0, orderedIds(root, kept), this.#next(root, kept), 0, new Uint8Array(28)));
		for (const item of root.children) {
			if (item.chunk.type === NAMES) this.#names(item, 0x51, 0);
			else if (kept.includes(item)) this.#sheet(item, 0x51);
			else this.#unknown(item);
		}
		return this.#result();
	}

	#result(): VsdUpgradedStream {
		const bytes = joinBytes(this.#output);
		return { bytes, strings: [...this.#strings], fonts: [...this.#fonts] };
	}

	#unknown({ chunk: { type } }: Item): void {
		this.maps.lost.add(type === OBJECT ? 'embedded objects' : 'shape content of an unknown kind');
	}

	#next({ chunk }: Item, children: readonly Item[]): number {
		return Math.max(chunk.list, ...children.map((child) => (child.chunk.id === NONE ? 0 : child.chunk.id + 1)));
	}

	#string(index: number): number | undefined {
		const next = this.maps.string(index);
		if (next !== undefined) this.#strings.add(next);
		return next;
	}

	#sheet(item: Item, marker?: number): void {
		const { chunk, children } = item;
		const { id, level } = chunk;
		const picture = chunk.type === FOREIGN ? this.#picture(item) : undefined;
		if (chunk.type === FOREIGN && !picture) this.maps.lost.add('pictures that are metafiles or objects, now frames');
		// A picture that is not taken over leaves its frame as a shape.
		const type = chunk.type === FOREIGN && !picture ? SHAPE : chunk.type;
		const geometry = orderedIds(item, children.filter((child) => child.chunk.type === GEOMETRY));
		const guide = type === GUIDE && !geometry.length && this.maps.plainNames;
		const first = this.#next(item, children);
		if (guide) geometry.push(first);
		const top = level === 0 ? 0 : 0x50;
		this.#output.push(vsdList(type, id, level, geometry, first + +guide, marker ?? top, this.#head(item)));
		const at = level + 1;
		for (const child of children) {
			const { type: kind, id: own } = child.chunk;
			if (kind === PROPERTIES) this.#properties(child, item, at, picture);
			else if (ROWS.has(kind)) this.#rows(child, at);
			else if (kind === DATA_LIST) this.#data(child, at);
			else if (kind === NAMES) this.#names(child, 0x50, UNNAMED);
			else if (kind === TEXT) this.#text(child, at);
			else if (kind === UNIQUE_ID && child.data.length === 16) this.#output.push(vsdChunk(kind, own, at, child.data));
			else if (kind === BOUNDS) this.#bounds(item, child, at);
			else if (kind === PICTURE) {
				if (picture) this.#output.push(vsdChunk(PICTURE, own, at, child.data, 0x54));
			} else this.#unknown(child);
		}
		if (guide) this.#guideLine(item, first, at);
	}

	/** The path of a guide, which version 5 does not store: a line without an end. */
	#guideLine(item: Item, id: number, level: number): void {
		const { width } = this.#size(item);
		const inches = (value: number): Uint8Array => joinBytes([Uint8Array.of(DRAWING_UNIT), f64(value)]);
		const half = [code.number(0.5), code.multiply];
		const line = joinBytes([
			...[0, 0, width, 0].map(inches),
			Uint8Array.of(1, 0),
			vsdFormula(0, code.cell(2), code.whole(0), code.multiply),
			vsdFormula(1, code.cell(3), ...half),
			vsdFormula(2, code.cell(2), code.whole(1), code.multiply),
			vsdFormula(3, code.cell(3), ...half),
		]);
		this.#output.push(
			vsdList(GEOMETRY, id, level, [0, 1], 2, 0x51),
			newVsdRecord(SECTION, 0, Uint8Array.of(1, 1, 0x2f), level + 1),
			newVsdRecord(ENDLESS_LINE, 1, line, level + 1),
		);
	}

	#head({ chunk, data }: Item): Uint8Array<ArrayBuffer> {
		const head = new Uint8Array(HEAD);
		const view = dataView(head);
		const old = dataView(data);
		// Offsets count from the chunk's data, which starts eight bytes before the header.
		const link = (at: number): number => (at + 4 <= data.length ? old.getUint32(at, true) : NONE);
		const set = (at: number, value: number): void => view.setUint32(at - 8, value, true);
		const { type, id } = chunk;
		const shape = SHAPES.has(type);
		view.setUint16(0, type === STYLE ? (id ? 0 : 0xfffe) : type === DOCUMENT_SHEET ? 1 : 2, true);
		for (let at = 10; at <= 50; at += 4) set(at, NONE);
		const style = (at: number): number => {
			const value = link(at);
			return this.maps.styles.has(value) ? value : 0;
		};
		const styles = [LINKS.fill, LINKS.line, LINKS.text];
		if (type === STYLE && !id) return head;
		if (type === PAGE_SHEET || type === DOCUMENT_SHEET) {
			for (const at of styles) set(at, 0);
			return head;
		}
		if (!shape) {
			for (const at of styles) set(at, style(at));
			return head;
		}
		const parent = link(LINKS.parent);
		set(LINKS.parent, parent);
		set(LINKS.flags, type === FOREIGN ? 0 : link(LINKS.flags) & 0x14);
		const master = link(LINKS.master);
		const known = master !== NONE && this.maps.masters.has(master);
		if (known) for (const at of [LINKS.root, LINKS.master, LINKS.masterShape]) set(at, link(at));
		else if (master !== NONE) this.maps.lost.add('what shapes take from masters that the drawing does not hold');
		for (const at of styles) set(at, known && link(at) === NONE ? NONE : style(at));
		return head;
	}

	/** Records of a sheet that hold its cells. */
	#properties(list: Item, sheet: Item, level: number, picture: Uint8Array | undefined): void {
		const kept = list.children.filter(({ chunk: { type } }) => {
			if (type === IMAGE) return !!picture;
			if (vsdCellLayout(type) || type === GUIDE_BOX) return true;
			this.maps.lost.add('shape settings of an unknown kind');
			return false;
		});
		this.#list(list, kept, level);
		for (const { chunk, data } of kept) {
			if (chunk.type === IMAGE) {
				const { width, height } = this.#size(sheet);
				const { data: image } = sheet.children.find((child) => child.chunk.type === PICTURE)!;
				const record = vsdImageRecord(sheet.chunk.id, chunk.id, width, height, vsdPictureFormat(image));
				dataView(record).setUint16(16, level + 1, true);
				this.#output.push(record);
				this.maps.lost.add('cropping and adjustments of pictures');
			} else this.#output.push(newVsdRecord(chunk.type, chunk.id, this.#record(chunk.type, data), level + 1));
		}
	}

	#rows(list: Item, level: number): void {
		const { type } = list.chunk;
		const allowed = ROWS.get(type)!;
		const named = NAMED.has(type);
		const kept = list.children.filter(({ chunk, data }) => {
			if (named && chunk.type === NAMES) return false;
			if (!allowed.includes(chunk.type)) {
				this.maps.lost.add('rows of an unknown kind');
				return false;
			}
			return true;
		});
		// Visio writes no list without rows.
		if (!list.children.some((item) => kept.includes(item) || (named && item.chunk.type === NAMES))) return;
		this.#list(list, kept, level);
		for (const item of list.children) {
			const { chunk, data } = item;
			if (named && chunk.type === NAMES) this.#names(item, 0x50, 0);
			if (!kept.includes(item)) continue;
			const record = newVsdRecord(chunk.type, chunk.id, this.#record(chunk.type, data), level + 1);
			if (named) record[18] = 0x50;
			this.#output.push(record);
		}
	}

	#list(list: Item, kept: readonly Item[], level: number): void {
		const { type, id } = list.chunk;
		const next = this.#next(list, list.children);
		// Lists of named rows stopped to repeat the ids of their rows.
		const ids = NAMED.has(type) ? [] : orderedIds(list, kept);
		this.#output.push(vsdList(type, id, level, ids, next, type === GEOMETRY ? 0x51 : 0x50));
	}

	/** Texts that formulas made, and the points of curves. */
	#data(list: Item, level: number): void {
		const kept = list.children.filter(({ chunk }) => chunk.type === DATA_TEXT || chunk.type === DATA_POINTS);
		if (!kept.length) return;
		this.#output.push(vsdList(DATA_LIST, list.chunk.id, level, [], this.#next(list, kept), 0x50, new Uint8Array(20)));
		for (const { chunk, data } of kept) this.#output.push(vsdChunk(chunk.type, chunk.id, level + 1, data));
	}

	#names({ chunk, data }: Item, marker: number, invented: number): void {
		const entries = readVsdNameEntries(data).flatMap((entry) => {
			const [name, universal] = [this.#string(entry.name), this.#string(entry.universal)];
			if (name === undefined || universal === undefined) return [];
			const flag = this.maps.plainNames && !this.maps.rowName(entry.name) ? invented : entry.flag;
			return [{ ...entry, name, universal, flag }];
		});
		this.#output.push(vsdChunk(NAMES, chunk.id, chunk.level, encodeVsdNameEntries(entries), marker));
	}

	#text({ chunk, data }: Item, level: number): void {
		const text = new Uint8Array(Math.max(data.length, TEXT_HEAD));
		text.set(data.subarray(TEXT_HEAD), TEXT_HEAD);
		this.#output.push(vsdChunk(TEXT, chunk.id, level, text));
	}

	#size({ children }: Item): Size {
		const record = children
			.find(({ chunk }) => chunk.type === PROPERTIES)
			?.children.find(({ chunk }) => chunk.type === TRANSFORM);
		if (!record || record.data.length < 36) return { width: 0, height: 0 };
		const view = dataView(record.data);
		return { width: view.getFloat64(19, true), height: view.getFloat64(28, true) };
	}

	/** An instance keeps the size of its master and the ids of all its shapes, its own one last. */
	#bounds(sheet: Item, { chunk, data }: Item, level: number): void {
		const { id } = sheet.chunk;
		const members: number[] = [];
		for (const [other, item] of this.#shapes) {
			if (other !== id && item.data.length >= LINKS.root + 4 && dataView(item.data).getUint32(LINKS.root, true) === id) members.push(other);
		}
		const box = new Uint8Array(32);
		if (data.length >= 36) box.set(data.subarray(4, 36));
		const bytes = joinBytes([u32(id), box, u32(NONE, NONE, NONE, NONE, NONE, ...members, id)]);
		this.#output.push(vsdChunk(BOUNDS, chunk.id, level, bytes));
	}

	/** The data of a picture that version 11 stores as it is. */
	#picture({ children }: Item): Uint8Array | undefined {
		const data = children.find(({ chunk }) => chunk.type === PICTURE)?.data;
		const image = children
			.find(({ chunk }) => chunk.type === PROPERTIES)
			?.children.some(({ chunk }) => chunk.type === IMAGE);
		if (!data || !image) return undefined;
		try {
			vsdPictureFormat(data);
			return data;
		} catch (error) {
			if (error instanceof VsdError) return undefined;
			throw error;
		}
	}

	#font(id: number): number {
		const next = this.maps.font(id);
		this.#fonts.add(next);
		return next;
	}

	/** Cells of a record that hold a font. Only the first may be the first font of the table. */
	#fontCells(type: number): readonly number[] {
		return type === CHARACTER ? [0, 51, 52] : type === PARAGRAPH ? [9] : [];
	}

	#record(type: number, source: Uint8Array): Uint8Array {
		const layout = vsdCellLayout(type);
		if (type === GUIDE_BOX) return new Uint8Array(GUIDE_BOX_SIZE);
		if (!layout) return source;
		const { blocks, mask } = readVsdRecordCells(type, source);
		const head = new Uint8Array(layout.flag + 1 + layout.maskBytes);
		head.set(source.subarray(0, Math.min(source.length, layout.flag + 1)));
		head.set(mask, layout.flag + 1);
		if (!mask.length) {
			// A record without marks holds nothing but constants.
			head[layout.flag] = 1;
			for (let cell = 0; cell < layout.maskBytes * 8; cell++) {
				const form = vsdCellForm(type, cell);
				if (form && form.kind !== 'none') head[layout.flag + 1 + (cell >>> 3)]! |= 1 << (cell & 7);
			}
		}
		const view = dataView(head);
		if (type === FIELD) view.setUint32(0, 0, true);
		if (type === CONNECTION) {
			const { at } = vsdCellForm(type, 6)!;
			if (view.getUint32(at, true) > NAMELESS_TEXT) view.setUint32(at, TEXT_INHERITED, true);
		}
		const fonts = new Map<number, number>();
		for (const cell of this.#fontCells(type)) {
			const form = vsdCellForm(type, cell)!;
			if (form.at + vsdFormLength(form) > layout.flag) continue;
			const id = view.getUint16(form.at, true);
			if (id === 0xffff || (!id && cell)) continue;
			fonts.set(cell, this.#font(id));
			view.setUint16(form.at, fonts.get(cell)!, true);
		}
		const kept: Uint8Array[] = [];
		const formulas = new Set<number>();
		for (const { kind, cell, offset, length } of blocks) {
			if (kind !== 2) continue;
			const formula = new Uint8Array(source.subarray(offset + 6, offset + length));
			const tokens = readVsdFormula(formula);
			const broken = tokens?.some(({ rowAt }) => rowAt !== undefined && dataView(formula).getUint32(rowAt, true) >= NO_ROW);
			if (!tokens || broken) {
				this.maps.lost.add('formulas that cannot be read, now their last values');
				head[layout.flag] = 1;
				if (cell >>> 3 < layout.maskBytes) head[layout.flag + 1 + (cell >>> 3)]! |= 1 << (cell & 7);
				continue;
			}
			formulas.add(cell);
			for (const { rowAt } of tokens) if (rowAt !== undefined) this.#row(formula, rowAt);
			// A font that a formula names by its number has another number now.
			const font = tokens.length === 1 && tokens[0]!.kind === 'number' ? fonts.get(cell) : undefined;
			kept.push(vsdCellBlock(2, cell, font === undefined ? formula : joinBytes([code.whole(font), code.end])));
		}
		for (const { kind, cell, offset, length } of blocks) {
			const block = new Uint8Array(source.subarray(offset, offset + length));
			if (kind === 1 || kind === 4) {
				if (formulas.has(cell)) kept.push(block);
			} else if (kind === 3 || kind === 5) {
				const size = kind === 3 ? 10 : 16;
				if ((length - 6) % size) continue;
				for (let at = 6; at < length; at += size) this.#row(block, at + 4);
				kept.push(block);
			}
		}
		// Version 5 keeps other bits beside the one that says whether a record sets anything.
		if (this.maps.plainNames) head[layout.flag] = head[layout.flag]! & 1 | +(formulas.size > 0 || head.subarray(layout.flag + 1).some(Boolean));
		return joinBytes([head, ...kept]);
	}

	/** Give a reference the new number of the string that names its row. */
	#row(data: Uint8Array, at: number): void {
		const view = dataView(data);
		const row = view.getUint32(at, true);
		if (!NAMED_SECTIONS.has(data[at + 4]!) || !this.maps.named.has(row)) return;
		const next = this.maps.string(row);
		if (next !== undefined) view.setUint32(at, next, true);
	}
}

/** A style with the records of another one that it lacks. */
function withDefaults(style: Item, preset: Item): Item {
	const children = style.children.map((child) => ({ ...child, children: [...child.children] }));
	for (const list of preset.children) {
		const own = children.find(({ chunk }) => chunk.type === list.chunk.type);
		if (!own) {
			const id = Math.max(0, ...children.map(({ chunk }) => chunk.id + 1));
			children.push({ ...list, chunk: { ...list.chunk, id } });
			continue;
		}
		for (const record of list.children) {
			if (own.children.some(({ chunk }) => chunk.type === record.chunk.type)) continue;
			const id = Math.max(own.chunk.list, ...own.children.map(({ chunk }) => chunk.id + 1));
			own.children.push({ ...record, chunk: { ...record.chunk, id } });
		}
	}
	return { ...style, children };
}
