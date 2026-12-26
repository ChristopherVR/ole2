/** Instances of masters: what they keep when their master goes, and how they follow its changes. */
import {
	isLocalVsdCell,
	readVsdRecordCells,
	vsdCellLayout,
	vsdChunkData,
} from './vsd-cells.js';
import { readVsdNamedCell, setVsdFormula, vsdFormulaIn, vsdValueTables } from './vsd-cell-edit.js';
import {
	readVsdStoredCell,
	storeVsdCellValue,
	eachVsdText,
	visitVsdText,
	vsdCellForm,
} from './vsd-cell-values.js';
import {
	dataView,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdListIds,
	vsdDescendants,
	VSD_CHUNK_HEADER,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { followVsdGlue } from './vsd-connections.js';
import { VsdEdit } from './vsd-edit.js';
import { readVsdFormula, VSD_OBJECT_SECTION, type VsdCellAddress } from './vsd-formula.js';
import { VsdError, type VsdDrawingData, type VsdPageData, type VsdShapeData } from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	joinBytes,
	readVsdRecordLinks,
	vsdCellBlock,
	vsdChunk,
	vsdDependent,
	type VsdDependentEntry,
} from './vsd-records.js';
import { refreshVsdInstanceRows } from './vsd-instance-rows.js';
import { ownVsdRows } from './vsd-rows.js';
import { editVsdSheets, refreshVsdCells, settleVsdCells, VsdPageSheets } from './vsd-shape-edit.js';
import { deleteVsdShapeOrGuide } from './vsd-shape-lifecycle.js';
import { findVsdMaster, vsdInstanceRoot, type VsdSheet } from './vsd-sheet.js';
import { addVsdEmptyInstance, reorderVsdShape, VsdPageChunks, vsdRecordAddress, vsdShapeTree } from './vsd-structure.js';

const NONE = 0xffffffff;
/** From here on, a text's number says that the text is in the formula or in the master. */
const NO_TEXT = 0xfffffffc;
const PROPERTIES = 0x68;
const GEOMETRY = 0x6c;
const SHAPES = 0x65;
const NAMES = 0xc9;
const DATA_LIST = 0x2c;
const DATA_TEXT = 0x2d;
/** Rows whose points are in the shape's data. */
const DATA_ROWS = new Set([0xc1, 0xc3]);
const INSTANCE_BOUNDS = 0x28;
const NAMED_SECTIONS = [0xf0, 0xf2, 0xf3];
/** Offsets in the data of a shape's header. */
const LIST_COUNT = 8;
const MASTER_LINKS = [14, 18, 26];
const STYLE_LINKS = [34, 42, 50];
const FLAGS = 54;
/** Cells of a transform that move its ends and connection points. */
const PLACE_CELLS = [0, 1, 2, 3, 4, 5, 6];
/** Flag of a shape whose text and size Visio leaves alone. */
const INDEPENDENT = 0x10;

/** Which instances: those of a master, or one shape with everything in it. */
export type VsdInstanceChoice = { readonly masterId: number } | { readonly shapeId: number };

interface Instance {
	readonly shape: VsdShapeData;
	readonly master: VsdSheet;
	readonly masterId: number;
}

/** Shapes of a page with the sheets of their masters. */
function instancesOf(drawing: VsdDrawingData, page: VsdPageData): Instance[] {
	const byId = new Map(page.shapes.map((shape) => [shape.id, shape]));
	return page.shapes.flatMap((shape) => {
		const master = findVsdMaster(drawing, shape, page.shapes);
		if (!master) return [];
		let owner: VsdShapeData | undefined = shape;
		for (let depth = 0; owner && owner.masterPageId === NONE && depth < 64; depth++) {
			owner = byId.get(owner.parentId ?? NONE);
		}
		return [{ shape, master, masterId: owner!.masterPageId! }];
	});
}

/** Chunks directly below a header, each with what is below it. */
function groups(bytes: Uint8Array, chunks: readonly VsdChunk[]): VsdChunk[][] {
	const result: VsdChunk[][] = [];
	for (let i = 0; i < chunks.length; ) {
		const group = [chunks[i]!, ...vsdDescendants(chunks, i)];
		result.push(group);
		i += group.length;
	}
	return result;
}

/** One shape on its way to being independent. */
class Flattening {
	readonly #delta: number;
	readonly #bytes: Uint8Array;
	readonly #own: VsdChunk[];
	readonly #texts = new Map<number, number>();
	readonly #parts: Uint8Array[] = [];
	#next: number;
	#lists = 0;
	readonly #geometry: number[] = [];

	constructor(
		private readonly page: VsdPageChunks,
		private readonly header: VsdChunk,
		private readonly master: VsdSheet,
		private readonly ids: ReadonlyMap<number, number>,
	) {
		this.#bytes = page.bytes;
		this.#own = page.below(header);
		this.#delta = header.level - master.header.level;
		this.#next = header.list;
	}

	/** Everything that the shape and its master hold, as one splice. */
	splice(): VsdSplice {
		const { page, header, master } = this;
		const source = master.block.bytes;
		const own = groups(this.#bytes, this.#own);
		const theirs = groups(source, master.chunks);
		this.#mergeTexts(own, theirs);
		const paths = theirs.filter(([list]) => list!.type === GEOMETRY);
		const ownPaths = own.filter(([list]) => list!.type === GEOMETRY);
		for (const group of own) {
			const [list] = group as [VsdChunk];
			if (list.type === INSTANCE_BOUNDS) continue;
			if (list.type === GEOMETRY) this.#geometry.push(list.id);
			if (list.type === DATA_LIST) continue;
			const other =
				list.type === GEOMETRY
					? paths[ownPaths.indexOf(group)]
					: theirs.find(([item]) => item!.type === list.type);
			this.#parts.push(other && list.type !== SHAPES ? this.#merge(group, other) : this.#raw(group));
		}
		for (const group of theirs) {
			const [list] = group as [VsdChunk];
			if ([SHAPES, NAMES, INSTANCE_BOUNDS, DATA_LIST].includes(list.type)) continue;
			if (list.type === GEOMETRY ? ownPaths.length : own.some(([item]) => item!.type === list.type)) continue;
			this.#parts.push(this.#copy(group, this.#next));
			if (list.type === GEOMETRY) this.#geometry.push(this.#next);
			if (group.length > 1) this.#lists++;
			this.#next++;
		}
		const old = readVsdListIds(this.#bytes, header).ids;
		const order = [
			...old.filter((id) => this.#geometry.includes(id)),
			...this.#geometry.filter((id) => !old.includes(id)),
		];
		const insert = new Uint8Array(replaceVsdListIds(this.#bytes, header, order, this.#next).insert);
		const view = dataView(insert);
		const at = (offset: number): number => VSD_CHUNK_HEADER + offset;
		view.setUint16(at(LIST_COUNT), view.getUint16(at(LIST_COUNT), true) + this.#lists, true);
		for (const link of MASTER_LINKS) view.setUint32(at(link), NONE, true);
		const styles = dataView(source);
		for (const link of STYLE_LINKS) {
			if (view.getUint32(at(link), true) !== NONE) continue;
			view.setUint32(at(link), styles.getUint32(master.header.start + link, true), true);
		}
		insert[at(FLAGS)]! |= INDEPENDENT;
		const end = page.below(header).at(-1)?.end ?? header.end;
		return { offset: header.offset, remove: end - header.offset, insert: joinBytes([insert, ...this.#parts]) };
	}

	#raw(group: readonly VsdChunk[]): Uint8Array {
		return this.#bytes.subarray(group[0]!.offset, group.at(-1)!.end);
	}

	/** Texts and points that cells refer to by number. */
	#mergeTexts(own: readonly VsdChunk[][], theirs: readonly VsdChunk[][]): void {
		const mine = own.find(([list]) => list!.type === DATA_LIST);
		const other = theirs.find(([list]) => list!.type === DATA_LIST);
		if (!other) {
			if (mine) this.#parts.push(this.#raw(mine));
			return;
		}
		const source = this.master.block.bytes;
		if (!mine) {
			for (const item of other.slice(1)) this.#texts.set(item.id, item.id);
			this.#parts.push(this.#shift(other, this.#next++));
			this.#lists++;
			return;
		}
		const [list] = mine as [VsdChunk];
		let next = list.list;
		const added: Uint8Array[] = [];
		for (const item of other.slice(1)) {
			// Rows name their points by number in ways that are not all known.
			if (item.type !== DATA_TEXT) throw new VsdError('unsupported-inherited-geometry');
			this.#texts.set(item.id, next);
			added.push(vsdChunk(item.type, next++, list.level + 1, vsdChunkData(source, item)));
		}
		const { ids } = readVsdListIds(this.#bytes, list);
		this.#parts.push(
			replaceVsdListIds(this.#bytes, list, ids, next).insert,
			this.#bytes.subarray(list.end, mine.at(-1)!.end),
			...added,
		);
	}

	/** Raw chunks of the master at the level they get here. */
	#shift(group: readonly VsdChunk[], id: number): Uint8Array {
		return joinBytes(group.map((chunk, i) => this.#place(chunk, i ? chunk.id : id)));
	}

	#place(chunk: VsdChunk, id: number, data?: Uint8Array): Uint8Array {
		const source = this.master.block.bytes;
		const output = data
			? joinBytes([
					source.subarray(chunk.offset, chunk.start),
					data,
					source.subarray(chunk.start + chunk.length, chunk.end),
				])
			: new Uint8Array(source.subarray(chunk.offset, chunk.end));
		const view = dataView(output);
		view.setUint32(4, id, true);
		if (data) view.setUint32(12, data.length, true);
		view.setUint16(16, chunk.level + this.#delta, true);
		return output;
	}

	#copy(group: readonly VsdChunk[], id: number): Uint8Array {
		return joinBytes(
			group.map((chunk, i) =>
				this.#place(chunk, i ? chunk.id : id, vsdCellLayout(chunk.type) ? this.#record(chunk) : undefined),
			),
		);
	}

	/** A record of the master, naming the shapes and texts of the instance. */
	#record(chunk: VsdChunk): Uint8Array {
		const { type } = chunk;
		const data = vsdChunkData(this.master.block.bytes, chunk);
		if (!readVsdRecordCells(type, data).mask.length) return data;
		const next = changeVsdRecordLinks(type, data, {
			formula: ({ bytes, sheets }) => {
				if (!sheets.length) return bytes;
				const copy = new Uint8Array(bytes);
				for (const at of sheets) {
					const id = dataView(bytes).getUint32(at, true);
					const target = id ? this.ids.get(id) : 0;
					if (target === undefined) return undefined;
					dataView(copy).setUint32(at, target, true);
				}
				return copy;
			},
			dependents: (_, entries) =>
				entries.flatMap((entry) => {
					const sheet = entry.sheet ? this.ids.get(entry.sheet) : 0;
					return sheet === undefined ? [] : [{ ...entry, sheet }];
				}),
		});
		eachVsdText(type, next, (at) => {
			const view = dataView(next);
			const index = this.#texts.get(view.getUint32(at, true));
			if (index !== undefined) view.setUint32(at, index, true);
		});
		return next;
	}

	/** A list that both have: rows of the shape take over what they inherit. */
	#merge(group: readonly VsdChunk[], other: readonly VsdChunk[]): Uint8Array {
		const [list] = group as [VsdChunk];
		if (group.length === 1 && !vsdCellLayout(list.type)) return this.#raw(group);
		const byType = list.type === PROPERTIES;
		const parts: Uint8Array[] = [];
		const used = new Set<VsdChunk>();
		for (const chunk of group.slice(1)) {
			const source = other
				.slice(1)
				.find((item) => item.type === chunk.type && (byType || item.id === chunk.id));
			if (source) used.add(source);
			parts.push(
				source && vsdCellLayout(chunk.type)
					? this.#mergeRecord(chunk, source)
					: this.#bytes.subarray(chunk.offset, chunk.end),
			);
		}
		if (!byType) return joinBytes([this.#bytes.subarray(list.offset, list.end), ...parts]);
		const { ids } = readVsdListIds(this.#bytes, list);
		let next = list.list;
		for (const chunk of other.slice(1)) {
			if (used.has(chunk) || !vsdCellLayout(chunk.type)) continue;
			ids.push(next);
			parts.push(this.#place(chunk, next++, this.#record(chunk)));
		}
		return joinBytes([replaceVsdListIds(this.#bytes, list, ids, next).insert, ...parts]);
	}

	#mergeRecord(chunk: VsdChunk, source: VsdChunk): Uint8Array {
		const { type } = chunk;
		const raw = this.#bytes.subarray(chunk.offset, chunk.end);
		const data = vsdChunkData(this.#bytes, chunk);
		const theirs = this.#record(source);
		const mine = readVsdRecordCells(type, data);
		const inherited = readVsdRecordCells(type, theirs);
		const { layout } = mine;
		if (!mine.mask.length || !inherited.mask.length) return raw;
		const formulas = new Set(mine.blocks.filter(({ kind }) => kind === 2).map(({ cell }) => cell));
		const isOwn = (cell: number): boolean => isLocalVsdCell(mine, cell) || formulas.has(cell);
		const head = new Uint8Array(layout.flag + 1 + layout.maskBytes);
		head.set(data.subarray(0, head.length));
		head[layout.flag] = 1;
		for (let cell = 0; cell < layout.maskBytes * 8; cell++) {
			if (!isOwn(cell) && isLocalVsdCell(inherited, cell)) {
				head[layout.flag + 1 + (cell >>> 3)]! |= 1 << (cell & 7);
			}
			if (isOwn(cell)) continue;
			visitVsdText(type, cell, theirs, (at) => {
				const from = vsdCellForm(type, cell)!.at;
				if (dataView(data).getUint32(at, true) >= NO_TEXT) {
					head.set(theirs.subarray(from, at + 4), from);
				}
			});
		}
		const block = (bytes: Uint8Array, { offset, length }: { offset: number; length: number }): Uint8Array =>
			bytes.subarray(offset, offset + length);
		const kept = [
			...mine.blocks.filter(({ kind, cell }) => kind !== 3 && (kind === 5 || isOwn(cell))).map((item) => block(data, item)),
			...inherited.blocks.filter(({ kind, cell }) => kind !== 3 && kind !== 5 && !isOwn(cell)).map((item) => block(theirs, item)),
		];
		const readers = new Map<number, VsdDependentEntry[]>();
		for (const from of [data, theirs]) {
			for (const [cell, entries] of readVsdRecordLinks(type, from)!.dependents) {
				const list = readers.get(cell) ?? [];
				readers.set(cell, list);
				for (const entry of entries) if (!list.some((item) => sameEntry(item, entry))) list.push(entry);
			}
		}
		const next = joinBytes([
			head,
			...kept,
			...[...readers].map(([cell, entries]) =>
				vsdCellBlock(3, cell, joinBytes(entries.map((item) => vsdDependent(item.sheet, item)))),
			),
		]);
		const output = joinBytes([raw.subarray(0, VSD_CHUNK_HEADER), next, raw.subarray(VSD_CHUNK_HEADER + chunk.length)]);
		dataView(output).setUint32(12, next.length, true);
		return output;
	}
}

const sameEntry = (a: VsdDependentEntry, b: VsdDependentEntry): boolean =>
	a.sheet === b.sheet && a.row === b.row && a.section === b.section && a.cell === b.cell;

/** Make instances independent: they get everything that they showed from their master, and look
 * and calculate as before. */
export function flattenVsdInstances(
	input: Uint8Array,
	pageId: number,
	choice: VsdInstanceChoice,
): Uint8Array {
	let current = input;
	const chosen = (edit: VsdEdit, page: VsdPageData): Instance[] => {
		const all = instancesOf(edit.drawing, page);
		if ('masterId' in choice) return all.filter(({ masterId }) => masterId === choice.masterId);
		const tree = new Set(vsdShapeTree(page, choice.shapeId).map(({ id }) => id));
		return all.filter(({ shape }) => tree.has(shape.id));
	};
	const start = new VsdEdit(input);
	for (const { shape } of chosen(start, start.page(pageId))) {
		// Rows with names are copied as a whole, names included.
		for (const section of NAMED_SECTIONS) current = ownVsdRows(current, pageId, shape.id, section);
	}
	const edit = new VsdEdit(current);
	const page = edit.page(pageId);
	const chunks = new VsdPageChunks(page);
	const instances = chosen(edit, page);
	// Empty groups of a master that lost its shape only forget it.
	const emptied = page.shapes.filter(
		(shape) => ('masterId' in choice ? shape.masterPageId === choice.masterId : shape.id === choice.shapeId) && shape.masterShapeId === 0,
	);
	if (!instances.length && !emptied.length) return input;
	for (const shape of emptied) edit.splice(chunks.block, ...releaseEmptied(chunks, chunks.header(shape)));
	const splices = instances.map(({ shape, master }) => {
		const root = vsdInstanceRoot(shape);
		const ids = new Map(
			instances
				.filter((item) => vsdInstanceRoot(item.shape) === root)
				.map((item) => [item.master.shape.id, item.shape.id]),
		);
		return new Flattening(chunks, chunks.header(shape), master, ids).splice();
	});
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

/** The header without its links to the master, and no size of the master's shape. */
function releaseEmptied(chunks: VsdPageChunks, header: VsdChunk): VsdSplice[] {
	const { bytes } = chunks;
	const insert = bytes.slice(header.offset, header.end);
	for (const link of MASTER_LINKS) dataView(insert).setUint32(VSD_CHUNK_HEADER + link, NONE, true);
	return [
		{ offset: header.offset, remove: insert.length, insert },
		...chunks.below(header).filter((chunk) => chunk.type === INSTANCE_BOUNDS).map(removeVsdChunk),
	];
}

/** Bring the instances of a changed master up to date: values that they inherit, and what is
 * calculated from them. Visio stores these results and does not refresh them when it opens a file. */
export function refreshVsdInstances(
	input: Uint8Array,
	masterId: number,
	before: VsdDrawingData,
): Uint8Array {
	let current = input;
	const old = before.masters.find((item) => item.id === masterId)!;
	const start = new VsdEdit(input);
	const known = new Set(start.drawing.masters.find((item) => item.id === masterId)!.shapes.map(({ id }) => id));
	const deleted = new Set(old.shapes.map(({ id }) => id).filter((id) => !known.has(id)));
	for (const { id: pageId } of start.drawing.pages) {
		const previous = before.pages.find((page) => page.id === pageId)!;
		const all = instancesOf(before, previous).filter((item) => item.masterId === masterId);
		const gone = all.filter(({ master }) => deleted.has(master.shape.id));
		for (const { shape } of gone) {
			const { shapes: left } = new VsdEdit(current).page(pageId);
			// A group takes its members with it.
			if (left.some(({ id }) => id === shape.id)) current = deleteVsdShapeOrGuide(current, pageId, shape.id);
		}
		const shapes = all.filter((item) => !gone.includes(item));
		if (!shapes.length) continue;
		current = dropCachedPaths(renameRows(current, pageId, masterId), pageId, shapes);
		current = editVsdSheets(current, pageId, (sheets) => {
			const place = (id: number): string =>
				PLACE_CELLS.map((cell) => sheets.get(id).read({ section: VSD_OBJECT_SECTION, row: 1, cell })).join();
			const places = shapes.map(({ shape }) => place(shape.id));
			for (const { shape, master } of shapes) inheritValues(sheets, sheets.get(shape.id), master);
			for (const { shape } of shapes) refreshPaths(sheets, sheets.get(shape.id));
			shapes.forEach(({ shape }, i) => {
				if (place(shape.id) !== places[i]) followVsdGlue(sheets, shape.id);
			});
		});
	}
	return current;
}

/** Empty the instances whose outer shape a master is about to lose. */
export function emptyVsdInstances(input: Uint8Array, masterId: number, deleted: ReadonlySet<number>): Uint8Array {
	const { drawing } = new VsdEdit(input);
	let current = input;
	for (const page of drawing.pages) {
		for (const { shape, master, masterId: owner } of instancesOf(drawing, page)) {
			if (owner !== masterId || vsdInstanceRoot(shape) !== shape.id || !deleted.has(master.shape.id)) continue;
			current = emptyInstance(current, page.id, masterId, shape.id);
		}
	}
	return current;
}

/** Visio puts an empty group where the whole instance goes. It has a new id, and the place of the old
 * shape on the page and in the drawing order. */
function emptyInstance(input: Uint8Array, pageId: number, masterId: number, shapeId: number): Uint8Array {
	const { drawing } = new VsdEdit(input);
	const page = drawing.pages.find(({ id }) => id === pageId)!;
	const sheets = new VsdPageSheets(drawing, page);
	const sheet = sheets.get(shapeId);
	const { shape } = sheet;
	const master = sheet.master!;
	const parent = page.shapes.find(({ id }) => id === shape.parentId);
	const order = (parent ? parent.childShapeIds : page.topLevelShapeIds) ?? [];
	const index = order.indexOf(shape.id);
	const cell = (from: VsdSheet, at: number): number => Number(from.read({ section: VSD_OBJECT_SECTION, row: 1, cell: at }));
	// The pins of a line follow its ends, which are gone. A member of a group keeps its place in it.
	const formulas = (sheet.isOneDimensional() ? [] : ['PinX', 'PinY']).flatMap((name) => {
		const { formula } = readVsdNamedCell(sheets, shape.id, name);
		return formula?.includes('!') ? [[name, formula] as const] : [];
	});
	const shrunk = (whole: number, part: number): number => (whole ? part / whole : 1);
	const deleted = deleteVsdShapeOrGuide(input, pageId, shape.id);
	const { bytes, id } = addVsdEmptyInstance(deleted, pageId, {
		masterId,
		...(parent ? { parentId: parent.id } : {}),
		pin: { x: cell(sheet, 0), y: cell(sheet, 1) },
		shrunk: [shrunk(cell(sheet, 2), cell(master, 2)), shrunk(cell(sheet, 3), cell(master, 3))],
	});
	const placed = index < 0 ? bytes : reorderVsdShape(bytes, pageId, id, index);
	return formulas.reduce((next, [name, formula]) => setVsdFormula(next, pageId, id, name, formula), placed);
}

/** Names of rows follow the master. */
function renameRows(input: Uint8Array, pageId: number, masterId: number): Uint8Array {
	const edit = new VsdEdit(input);
	const chunks = new VsdPageChunks(edit.page(pageId));
	const splices = instancesOf(edit.drawing, chunks.page)
		.filter((item) => item.masterId === masterId)
		.flatMap(({ shape, master }) => refreshVsdInstanceRows(chunks, chunks.header(shape), master));
	if (!splices.length) return input;
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

/** Instances of another size keep the results of their master's paths; those are made again. */
function dropCachedPaths(input: Uint8Array, pageId: number, shapes: readonly Instance[]): Uint8Array {
	const edit = new VsdEdit(input);
	const chunks = new VsdPageChunks(edit.page(pageId));
	const splices = shapes.flatMap(({ shape }) => {
		const header = chunks.header(chunks.page.shapes.find(({ id }) => id === shape.id)!);
		const paths = groups(chunks.bytes, chunks.below(header)).filter(([list]) => list!.type === GEOMETRY);
		const cached = paths.every((group) =>
			group.slice(1).every((row) => {
				const { layout, mask } = vsdCellLayout(row.type)
					? readVsdRecordCells(row.type, vsdChunkData(chunks.bytes, row))
					: { layout: undefined, mask: [] };
				return layout && mask.length && !chunks.bytes[row.start + layout.flag];
			}),
		);
		if (!paths.length || !cached) return [];
		return [
			replaceVsdListIds(chunks.bytes, header, []),
			...paths.flatMap((group) => group.map(removeVsdChunk)),
		];
	});
	if (!splices.length) return input;
	edit.splice(chunks.block, ...splices);
	return edit.apply();
}

/** Copy the constants of a master's record into what an instance has cached of it, and list every
 * cell with another value than before. */
function inheritValues(sheets: VsdPageSheets, sheet: VsdSheet, before: VsdSheet): void {
	const { master } = sheet;
	if (!master) return;
	const changed: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	const formulas: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	for (const chunk of master.chunks) {
		const { type } = chunk;
		const layout = vsdCellLayout(type);
		const place = layout && vsdRecordAddress(master.block.bytes, master.header, master.chunks, chunk);
		if (!place) continue;
		const data = vsdChunkData(master.block.bytes, chunk);
		layout.cells.forEach((_, cell) => {
			const address = { ...place, cell };
			const old = before.own(address);
			const same = old && sameCell(type, cell, old.data, before, data, master);
			const record = sheet.own(address);
			if (!record) {
				if (!same) changed.push({ sheet, address });
				return;
			}
			const cells = readVsdRecordCells(type, record.data);
			if (!cells.mask.length || isLocalVsdCell(cells, cell) || vsdFormulaIn(type, record.data, cell)) return;
			const formula = vsdFormulaIn(type, data, cell);
			if (formula && readVsdFormula(formula)?.some(({ kind }) => kind === 'reference')) {
				formulas.push({ sheet, address });
				return;
			}
			if (same || !vsdCellForm(type, cell)) return;
			const stored = readVsdStoredCell(type, data, cell, (index) => master.textAt(index));
			// Texts are looked up in the master for as long as they are inherited.
			if (stored.literal || stored.inheritedText) return;
			const { data: next } = storeVsdCellValue(type, record.data, cell, stored.value, vsdValueTables(sheets, sheet));
			sheet.update(record, next);
			changed.push({ sheet, address });
		});
	}
	settleVsdCells(sheets, changed);
	refreshVsdCells(sheets, formulas);
}

function sameCell(
	type: number,
	cell: number,
	old: Uint8Array,
	oldSheet: VsdSheet,
	next: Uint8Array,
	nextSheet: VsdSheet,
): boolean {
	if (!vsdCellForm(type, cell)) return true;
	const read = (data: Uint8Array, sheet: VsdSheet): string =>
		JSON.stringify(readVsdStoredCell(type, data, cell, (index) => sheet.textAt(index)));
	return read(old, oldSheet) === read(next, nextSheet);
}

/** Calculate the paths of an instance whose size is not its master's. */
function refreshPaths(sheets: VsdPageSheets, sheet: VsdSheet): void {
	const { master } = sheet;
	if (!master) return;
	const cells: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	for (const chunk of master.chunks) {
		const layout = vsdCellLayout(chunk.type);
		const place = layout && vsdRecordAddress(master.block.bytes, master.header, master.chunks, chunk);
		if (!place || place.section < 10 || place.section > 239) continue;
		layout.cells.forEach((_, cell) => {
			const address = { ...place, cell };
			if (sheet.formula(address)) cells.push({ sheet, address });
		});
	}
	refreshVsdCells(sheets, cells);
}
