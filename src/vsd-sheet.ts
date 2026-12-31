/** Cell edits on binary Visio v11 shapes, with the cached results of dependent formulas updated.
 *
 * Visio trusts stored results when it opens a drawing: a new Width leaves `LocPinX = Width*0.5`
 * at its old value until something else triggers it. Every formula that reads a changed cell is
 * therefore evaluated here, and an edit is refused when one of them cannot be. */
import {
	changeVsdCells,
	isLocalVsdCell,
	readVsdRecordCells,
	vsdChunkData,
	vsdDouble,
	vsdCellLayout,
	type VsdCellChange,
} from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	replaceVsdChunkData,
	removeVsdChunk,
	replaceVsdListIds,
	VSD_CHUNK_HEADER,
	vsdDescendants,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	readVsdFormula,
	sameVsdAddress,
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_LAST_GEOMETRY_SECTION,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	VSD_ROW_TEXT_TRANSFORM,
	VSD_ROW_TRANSFORM,
	type VsdCellAddress,
} from './vsd-formula.js';
import { vsdCellForm } from './vsd-cell-values.js';
import { VSD_UNITS } from './vsd-formula-names.js';
import { VSD_POINT_DATA, VSD_SHAPE_DATA } from './vsd-point-lists.js';
import { joinBytes, vsdChunk, vsdList } from './vsd-records.js';
import {
	VsdError,
	type VsdBlock,
	type VsdDrawingData,
	type VsdShapeData,
} from './vsd-reader.js';

const NONE = 0xffffffff;
const CHUNK_SHAPES = new Set([0x47, 0x48, 0x4d, 0x4e]);
const CHUNK_GEOMETRY_LIST = 0x6c;
const CHUNK_NAMES = 0xc9;
const CHUNK_EVENT = 0x84;
const CHUNK_TRANSFORM = 0x9b;
const CONNECTIONS = 7;
const LAYERS = 0xf1;
const CHUNK_TEXT = 0x2d;
/** Offset of the number of lists in the data of a sheet's header. */
const LIST_COUNT = 8;

/** Rows of the object section and the record that stores each of them. */
/** What a shape glued to a guide keeps on it. */
export const VSD_ROW_ALIGN = 0x0e;
export const VSD_OBJECT_ROWS = new Map([
	[VSD_ROW_TRANSFORM, CHUNK_TRANSFORM],
	[VSD_ROW_ENDPOINTS, 0x9d],
	[2, 0x85],
	[3, 0x86],
	[9, 0x98],
	[0x0a, 0x92],
	[0x0b, 0x87],
	[VSD_ROW_TEXT_TRANSFORM, 0x9c],
	[VSD_ROW_ALIGN, 0x9f],
	[5, 0x84],
	[6, 0xa7],
	[8, 0x93],
	[0x0f, 0xa0],
	[0x10, 0xa3],
	[0x11, 0xa4],
	[0x12, 0xb7],
	[0x14, 0xbc],
	[0x15, 0xbd],
	[0x16, 0xbe],
	[0x17, 0xbf],
	[0x18, 0xc0],
	[0x19, 0xc8],
]);
/** Sections whose rows are records in their own list. Named rows are addressed by name id, and
 * connection points too as soon as one of them has a name. */
export const VSD_SECTION_RECORDS = new Map([
	[3, { list: 0x69, record: 0x94, named: false }],
	[4, { list: 0x6a, record: 0x95, named: false }],
	[6, { list: 0x64, record: 0x9e, named: false }],
	[7, { list: 0x71, record: 0x99, named: false }],
	[8, { list: 0x66, record: 0xa1, named: false }],
	[0xf4, { list: 0x73, record: 0xc4, named: true }],
	[0xf6, { list: 0x75, record: 0xc6, named: false }],
	[9, { list: 0x70, record: 0xaa, named: true }],
	[0xf0, { list: 0x6e, record: 0xa9, named: true }],
	[0xf1, { list: 0x6f, record: 0xa8, named: false }],
	[0xf2, { list: 0x67, record: 0xb4, named: true }],
	[0xf3, { list: 0x6d, record: 0xb6, named: true }],
]);

/** Shapes of a page share one block, which is never changed after it is decoded. */
const blockChunks = new WeakMap<VsdBlock, readonly VsdChunk[]>();
function chunksOf(block: VsdBlock): readonly VsdChunk[] {
	let chunks = blockChunks.get(block);
	if (!chunks) blockChunks.set(block, (chunks = readVsdChunks(block.bytes)));
	return chunks;
}

export interface VsdCellRecord {
	readonly chunk: VsdChunk;
	/** Content, with every change that is not in `changes`. */
	data: Uint8Array;
	changed: boolean;
	readonly changes: Map<number, VsdCellChange>;
}

/** A write needs a record that the shape so far only inherits from its master. */
export class VsdInheritedRecordError extends VsdError {
	constructor(
		readonly sheet: VsdSheet,
		readonly address: VsdCellAddress,
	) {
		super('inherited-record');
	}
}

/** Position of a cell that takes part in arithmetic: a double, or a flag of the transform. */
function numericCell(type: number, cell: number): readonly [number, 1 | 8] {
	const place = vsdCellLayout(type)?.cells[cell];
	if (place?.[1] === 8) return [place[0], 8];
	if (place?.[1] === 1 && type === CHUNK_TRANSFORM) return [place[0], 1];
	throw new VsdError('unsupported-dependent-cell');
}

function isGeometry(section: number): boolean {
	return section >= VSD_FIRST_GEOMETRY_SECTION && section <= VSD_LAST_GEOMETRY_SECTION;
}

/** One shape's records, with its master's shape behind it. */
export class VsdSheet {
	readonly chunks: readonly VsdChunk[];
	readonly header: VsdChunk;
	readonly block: VsdBlock;
	readonly #records = new Map<string, VsdCellRecord | undefined>();
	readonly #byChunk = new Map<VsdChunk, VsdCellRecord>();
	readonly #splices: VsdSplice[] = [];
	/** Texts that formulas made, by the number that cells refer to them with. */
	#texts?: Map<number, string>;
	#nextText = 0;
	readonly #newTexts = new Set<number>();
	#newPoints: readonly Uint8Array[] = [];
	#firstPoints = 0;

	constructor(
		readonly shape: VsdShapeData,
		readonly master?: VsdSheet,
		/** What the records belong to; a page counts as shape 0. */
		readonly container: 'shape' | 'style' | 'document' = 'shape',
		/** Shape of this instance that stands for a shape of its master. */
		readonly peer?: (masterShapeId: number) => number | undefined,
	) {
		const location = shape.headerRecord;
		if (!location) throw new VsdError('unsupported-shape-record');
		this.block = location.block;
		const all = chunksOf(this.block);
		const index = all.findIndex((chunk) => chunk.start === location.offset);
		if (index < 0) throw new VsdError('unsupported-shape-record');
		this.header = all[index]!;
		const owned = vsdDescendants(all, index);
		const nested = owned.findIndex((chunk) => CHUNK_SHAPES.has(chunk.type));
		this.chunks = nested < 0 ? owned : owned.slice(0, nested);
	}

	children(list: VsdChunk): VsdChunk[] {
		return vsdDescendants(this.chunks, this.chunks.indexOf(list));
	}

	first(type: number): VsdChunk | undefined {
		return this.chunks.find((chunk) => chunk.type === type);
	}

	record(chunk: VsdChunk): VsdCellRecord {
		let record = this.#byChunk.get(chunk);
		if (!record) {
			record = { chunk, data: vsdChunkData(this.block.bytes, chunk), changed: false, changes: new Map() };
			this.#byChunk.set(chunk, record);
		}
		return record;
	}

	/** Geometry lists in ShapeSheet order: section 10 is the first. */
	geometryLists(): VsdChunk[] {
		const lists = this.chunks.filter((chunk) => chunk.type === CHUNK_GEOMETRY_LIST);
		if (!this.header.list) return lists;
		const { ids } = readVsdListIds(this.block.bytes, this.header);
		const ordered = ids.map((id) => lists.find((list) => list.id === id));
		if (ordered.length !== lists.length || ordered.some((list) => !list)) {
			throw new VsdError('geometry-section-order');
		}
		return ordered as VsdChunk[];
	}

	geometryRow(section: number, row: number): VsdChunk | undefined {
		const list = this.geometryLists()[section - VSD_FIRST_GEOMETRY_SECTION];
		if (!list) return undefined;
		const id = readVsdListIds(this.block.bytes, list).ids[row];
		return this.children(list).find((chunk) => chunk.id === id);
	}

	#chunkAt({ section, row }: VsdCellAddress): VsdChunk | undefined {
		if (section === VSD_OBJECT_SECTION) {
			const type = VSD_OBJECT_ROWS.get(row);
			if (type === undefined) throw new VsdError('unsupported-dependent-cell');
			return this.first(type);
		}
		if (isGeometry(section)) return this.geometryRow(section, row);
		const place = VSD_SECTION_RECORDS.get(section);
		if (!place) throw new VsdError('unsupported-dependent-cell');
		const list = this.first(place.list);
		if (!list) return undefined;
		const rows = this.children(list);
		const names = rows.find((chunk) => chunk.type === CHUNK_NAMES);
		if (!place.named && !(section === CONNECTIONS && names)) {
			const { ids } = readVsdListIds(this.block.bytes, list);
			const id = ids.length || section !== LAYERS ? ids[row] : row;
			return rows.find((chunk) => chunk.type === place.record && chunk.id === id);
		}
		if (!names) return undefined;
		const data = vsdChunkData(this.block.bytes, names);
		const view = dataView(data);
		const count = Math.min(view.getUint32(0, true), Math.floor((data.length - 4) / 13));
		for (let i = 0; i < count; i++) {
			if (view.getUint32(4 + i * 13, true) !== row) continue;
			const id = view.getUint32(12 + i * 13, true);
			return rows.find((chunk) => chunk.type === place.record && chunk.id === id);
		}
		return undefined;
	}

	own(address: VsdCellAddress): VsdCellRecord | undefined {
		const key = `${address.section}.${address.row}`;
		if (!this.#records.has(key)) {
			const chunk = this.#chunkAt(address);
			this.#records.set(key, chunk && this.record(chunk));
		}
		return this.#records.get(key);
	}

	read(address: VsdCellAddress): number {
		const record = this.own(address);
		if (!record) {
			if (this.master) return this.master.read(address);
			throw new VsdError('missing-dependent-cell');
		}
		const [offset, size] = numericCell(record.chunk.type, address.cell);
		const change = record.changes.get(address.cell);
		const data = change ? change.value : record.data;
		const at = change ? 0 : offset;
		if (data.length < at + size) throw new VsdError('cell-bounds');
		// Texts, amounts of money and other values stand in the same nine bytes as numbers.
		if (!change && vsdCellForm(record.chunk.type, address.cell)?.kind === 'any' && !VSD_UNITS.has(data[at - 1]!)) {
			throw new VsdError('unsupported-dependent-cell');
		}
		return size === 1 ? data[at]! : dataView(data).getFloat64(at, true);
	}

	/** The formula in effect for a cell: its own, or its master's while it has no local value. */
	formula(address: VsdCellAddress): { bytes: Uint8Array; inherited: boolean } | undefined {
		const record = this.own(address);
		if (record) {
			if (record.changes.get(address.cell)?.origin === 'local') return undefined;
			const cells = readVsdRecordCells(record.chunk.type, record.data);
			const block = cells.blocks.find((item) => item.kind === 2 && item.cell === address.cell);
			if (block) {
				const bytes = record.data.subarray(block.offset + 6, block.offset + block.length);
				return { bytes, inherited: false };
			}
			// A record without a tail holds constants only.
			if (!cells.mask.length || isLocalVsdCell(cells, address.cell)) return undefined;
		}
		const inherited = this.master?.formula(address);
		if (!inherited) return undefined;
		const bytes = this.ownReferences(inherited.bytes);
		if (!bytes) throw new VsdError('missing-dependent-cell');
		return { bytes, inherited: true };
	}

	/** A formula of the master that names the shapes of this instance; undefined when one is gone. */
	ownReferences(formula: Uint8Array): Uint8Array | undefined {
		if (!this.peer) return formula;
		let copy: Uint8Array | undefined;
		for (const { sheetAt } of readVsdFormula(formula) ?? []) {
			if (sheetAt === undefined) continue;
			const id = dataView(formula).getUint32(sheetAt, true);
			const own = id ? this.peer(id) : 0;
			if (own === undefined) return undefined;
			copy ??= new Uint8Array(formula);
			dataView(copy).setUint32(sheetAt, own, true);
		}
		return copy ?? formula;
	}

	/** Cells that Visio lists as readers of a cell, on this sheet or another one. */
	listedDependents(address: VsdCellAddress): VsdCellAddress[] {
		const record = this.own(address);
		const found: VsdCellAddress[] = [];
		if (record) {
			for (const block of readVsdRecordCells(record.chunk.type, record.data).blocks) {
				if (block.kind !== 3 || block.cell !== address.cell) continue;
				if ((block.length - 6) % 10) throw new VsdError('dependent-list');
				const view = dataView(record.data);
				for (let at = block.offset + 6; at < block.offset + block.length; at += 10) {
					// Visio leaves such an entry for a reader that is gone.
					if (view.getUint32(at, true) === 0xffffffff) continue;
					found.push({
						sheet: view.getUint32(at, true),
						row: view.getUint32(at + 4, true),
						section: record.data[at + 8]!,
						cell: record.data[at + 9]!,
					});
				}
			}
		}
		const own = found.map((item) =>
			item.sheet === this.shape.id ? { ...item, sheet: undefined } : item,
		);
		for (const item of this.master?.listedDependents(address) ?? []) {
			if (item.sheet !== undefined) {
				// A master's other sheets have different ids in the instance.
				const sheet = item.sheet && this.peer?.(item.sheet);
				// The master's own page does not follow, and a shape may be gone from the instance.
				if (!sheet) continue;
				if (!own.some((other) => other.sheet === sheet && sameVsdAddress(other, item))) {
					own.push({ ...item, sheet });
				}
				continue;
			}
			if (!own.some((other) => other.sheet === undefined && sameVsdAddress(other, item))) {
				own.push(item);
			}
		}
		return own;
	}

	/** Geometry cells whose formula reads the given cell; Visio does not list these. */
	geometryDependents(target: VsdCellAddress): VsdCellAddress[] {
		const found: VsdCellAddress[] = [];
		const own = this.geometryLists();
		const lists = own.length ? own : (this.master?.geometryLists() ?? []);
		const source = own.length ? this : this.master!;
		lists.forEach((list, index) => {
			const section = VSD_FIRST_GEOMETRY_SECTION + index;
			const { ids } = readVsdListIds(source.block.bytes, list);
			ids.forEach((id, row) => {
				const chunk = source.children(list).find((item) => item.id === id);
				const layout = chunk && vsdCellLayout(chunk.type);
				if (!layout) return;
				layout.cells.forEach((_, cell) => {
					const address = { section, row, cell };
					const formula = this.formula(address);
					if (!formula) return;
					const tokens = readVsdFormula(formula.bytes);
					if (!tokens) throw new VsdError('unsupported-dependent-formula');
					const reads = tokens.some(
						(token) =>
							token.kind === 'reference' &&
							token.address.sheet === undefined &&
							sameVsdAddress(token.address, target),
					);
					if (reads) found.push(address);
				});
			});
		});
		return found;
	}

	isOneDimensional(): boolean {
		return !!this.first(0x9d) || !!this.master?.isOneDimensional();
	}

	/** Whether ends of other shapes follow the moves of this one. */
	hasGluedConnector(): boolean {
		return this.chunks.some((chunk) => {
			if (chunk.type !== CHUNK_EVENT) return false;
			const data = vsdChunkData(this.block.bytes, chunk);
			return readVsdRecordCells(CHUNK_EVENT, data).blocks.some(({ kind, offset, length }) => {
				if (kind !== 3) return false;
				// A glued line also lists its own ends.
				for (let at = offset + 6; at + 10 <= offset + length; at += 10) {
					if (dataView(data).getUint32(at, true) !== this.shape.id) return true;
				}
				return false;
			});
		});
	}

	set(address: VsdCellAddress, value: number, origin: VsdCellChange['origin']): void {
		const record = this.own(address);
		if (!record) throw new VsdInheritedRecordError(this, address);
		const [, size] = numericCell(record.chunk.type, address.cell);
		const local = origin === 'local' || record.changes.get(address.cell)?.origin === 'local';
		record.changes.set(address.cell, {
			cell: address.cell,
			value: size === 1 ? Uint8Array.of(value) : vsdDouble(value),
			origin: local ? 'local' : 'cached',
		});
	}

	/** Stored bytes of a cell, with any change made so far. */
	bytes(address: VsdCellAddress): Uint8Array {
		const record = this.own(address);
		if (!record) throw new VsdInheritedRecordError(this, address);
		const change = record.changes.get(address.cell);
		if (change) return change.value;
		const place = vsdCellLayout(record.chunk.type)?.cells[address.cell];
		if (!place || record.data.length < place[0] + place[1]) throw new VsdError('cell-bounds');
		return record.data.slice(place[0], place[0] + place[1]);
	}

	/** Store a value that takes no part in arithmetic, such as a colour or a pattern number. */
	setBytes(address: VsdCellAddress, value: Uint8Array, formula?: Uint8Array): void {
		const record = this.own(address);
		if (!record) throw new VsdInheritedRecordError(this, address);
		if (this.listedDependents(address).length || this.geometryDependents(address).length) {
			throw new VsdError('unsupported-dependent-cell');
		}
		record.changes.set(address.cell, { cell: address.cell, value, origin: 'local', formula });
	}

	#shapeTexts(): Map<number, string> {
		if (this.#texts) return this.#texts;
		this.#texts = new Map();
		const list = this.first(VSD_SHAPE_DATA);
		if (!list) return this.#texts;
		this.#nextText = list.list;
		for (const chunk of this.children(list)) {
			if (chunk.type !== CHUNK_TEXT) continue;
			const data = vsdChunkData(this.block.bytes, chunk);
			const text = new TextDecoder('utf-16le').decode(data.subarray(0, data.length & ~1));
			this.#texts.set(chunk.id, text.split('\0', 1)[0]!);
		}
		return this.#texts;
	}

	textAt(index: number): string | undefined {
		return this.#shapeTexts().get(index);
	}

	/** Keep a text that a formula made; returns its number. */
	addText(text: string): number {
		const texts = this.#shapeTexts();
		const id = this.#nextText++;
		texts.set(id, text);
		this.#newTexts.add(id);
		return id;
	}

	/** Number of the first list that `setPointLists` stores. Texts and lists of points share their numbers. */
	get nextPointList(): number {
		this.#shapeTexts();
		return this.#nextText;
	}

	/** Keep these lists of points in place of all that the shape has. */
	setPointLists(lists: readonly Uint8Array[]): void {
		this.#firstPoints = this.nextPointList;
		this.#nextText += lists.length;
		this.#newPoints = lists;
		const stored = this.first(VSD_SHAPE_DATA);
		for (const chunk of stored ? this.children(stored) : []) {
			if (chunk.type === VSD_POINT_DATA) this.splice(removeVsdChunk(chunk));
		}
	}

	#dataSplices(): VsdSplice[] {
		const stored = this.first(VSD_SHAPE_DATA);
		const level = (stored?.level ?? this.header.level + 1) + 1;
		const added = joinBytes(
			[...this.#newTexts].map((id) => {
				const text = this.#texts!.get(id)!;
				const data = new Uint8Array(text.length * 2 + 2);
				for (let i = 0; i < text.length; i++) {
					dataView(data).setUint16(i * 2, text.charCodeAt(i), true);
				}
				return vsdChunk(CHUNK_TEXT, id, level, data);
			}).concat(this.#newPoints.map((data, i) => vsdChunk(VSD_POINT_DATA, this.#firstPoints + i, level, data))),
		);
		if (!added.length) return [];
		const { bytes } = this.block;
		if (stored) {
			const { ids } = readVsdListIds(bytes, stored);
			const offset = this.children(stored).at(-1)?.end ?? stored.end;
			return [
				replaceVsdListIds(bytes, stored, ids, this.#nextText),
				{ offset, remove: 0, insert: added },
			];
		}
		const { ids } = readVsdListIds(bytes, this.header);
		const next = this.header.list;
		const header = replaceVsdListIds(bytes, this.header, ids, next + 1);
		const insert = new Uint8Array(header.insert);
		const count = VSD_CHUNK_HEADER + LIST_COUNT;
		dataView(insert).setUint16(count, dataView(insert).getUint16(count, true) + 1, true);
		const head = new Uint8Array(20);
		const list = vsdList(VSD_SHAPE_DATA, next, level - 1, [], this.#nextText, 0x50, head);
		const offset = this.chunks.at(-1)?.end ?? this.header.end;
		return [
			{ ...header, insert },
			{ offset, remove: 0, insert: joinBytes([list, added]) },
		];
	}

	/** Content of a record with everything that was stored in it so far. */
	data(record: VsdCellRecord): Uint8Array {
		if (record.changes.size) {
			record.data = changeVsdCells(record.chunk.type, record.data, [...record.changes.values()]);
			record.changes.clear();
			record.changed = true;
		}
		return record.data;
	}

	/** Give a record other content, which later reads see. */
	update(record: VsdCellRecord, data: Uint8Array): void {
		if (record.changes.size) throw new VsdError('unsupported-dependent-cell');
		record.data = data;
		record.changed = true;
	}

	/** Store other data in one of the shape's records. */
	replace(chunk: VsdChunk, data: Uint8Array): void {
		const record = this.#byChunk.get(chunk);
		if (record?.changes.size || record?.changed) throw new VsdError('unsupported-dependent-cell');
		this.splice(replaceVsdChunkData(this.block.bytes, chunk, data));
	}

	splice(...splices: readonly VsdSplice[]): void {
		this.#splices.push(...splices);
	}

	splices(): VsdSplice[] {
		const splices: VsdSplice[] = [...this.#splices, ...this.#dataSplices()];
		for (const record of this.#byChunk.values()) {
			const { chunk } = record;
			const next = this.data(record);
			if (record.changed) splices.push(replaceVsdChunkData(this.block.bytes, chunk, next));
		}
		return splices;
	}
}

/** Outermost shape of the instance that a shape belongs to; its header names it. */
export function vsdInstanceRoot({ headerRecord }: VsdShapeData): number {
	if (!headerRecord) return NONE;
	return dataView(headerRecord.block.bytes).getUint32(headerRecord.offset + 14, true);
}

/** Finds the shape of an instance that stands for a shape of the master. */
export function vsdInstancePeer(
	shape: VsdShapeData,
	siblings: readonly VsdShapeData[],
): (masterShapeId: number) => number | undefined {
	const root = vsdInstanceRoot(shape);
	return (id) =>
		siblings.find((item) => item.masterShapeId === id && vsdInstanceRoot(item) === root)?.id;
}

/** Whether a shape comes from a shape of a master. The number is zero where that shape was deleted. */
export const hasVsdMasterShape = ({ masterShapeId }: VsdShapeData): boolean => !!masterShapeId && masterShapeId !== NONE;

/** The master sheet behind a shape. A shape inside a group instance names only the master shape;
 * the group names the master. Unusual references leave the shape without a master. */
export function findVsdMaster(
	drawing: VsdDrawingData,
	shape: VsdShapeData,
	siblings: readonly VsdShapeData[],
): VsdSheet | undefined {
	if (!hasVsdMasterShape(shape)) return undefined;
	let owner: VsdShapeData | undefined = shape;
	for (let depth = 0; owner && owner.masterPageId === NONE && depth < 64; depth++) {
		const parent: number | undefined = owner.parentId;
		owner = siblings.find((item) => item.id === parent);
	}
	const master = drawing.masters.find((item) => item.id === owner?.masterPageId);
	const source = master?.shapes.find((item) => item.id === shape.masterShapeId);
	return source && !master?.issue ? new VsdSheet(source) : undefined;
}
