/** Transform, endpoint and geometry edits that keep dependent formulas consistent. */
import { moveVsdComments } from './vsd-comments.js';
import { evaluateGluePoint, followVsdGlue, gluePoint } from './vsd-connections.js';
import { inheritedVsdRecord, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdChunks,
	readVsdListIds,
	replaceVsdListIds,
	VSD_CHUNK_HEADER,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	evaluateVsdFormula,
	readVsdFormula,
	sameVsdAddress,
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_LAST_GEOMETRY_SECTION,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	VSD_ROW_TRANSFORM,
	VSD_TEXT,
	type VsdCellAddress,
} from './vsd-formula.js';
import { rewriteVsdBlocks } from './vsd-rebuild.js';
import {
	readVsdDrawing,
	VsdError,
	type VsdBlock,
	type VsdDrawingData,
	type VsdEndpoints,
	type VsdPageData,
	type VsdRecordLocation,
	type VsdShapeData,
	type VsdTransform,
} from './vsd-reader.js';
import { eachVsdText } from './vsd-cell-values.js';
import { joinBytes, vsdList } from './vsd-records.js';
import { emptyVsdTextBlock, refreshVsdCell } from './vsd-cell-edit.js';
import { vsdColorAt, vsdColorIndex } from './vsd-colors.js';
import { VsdFormats } from './vsd-format.js';
import { ownVsdRuns } from './vsd-format-edit.js';
import type { VsdRgb } from './vsd-formula-color.js';
import { vsdFormulaSettings } from './vsd-formula-settings.js';
import { vsdFormulaAsksBounds } from './vsd-formula-text.js';
import { ownVsdRows } from './vsd-rows.js';
import { findVsdMaster, hasVsdMasterShape, VSD_OBJECT_ROWS, vsdInstancePeer, VsdInheritedRecordError, VsdSheet } from './vsd-sheet.js';
import { VSD_MOVED, VSD_PATH_CELL } from './vsd-sheet-path.js';
import { readVsdShapeName } from './vsd-structure.js';

const NONE = 0xffffffff;
const PROPERTY_LIST = 0x68;
const TEXT_TRANSFORM = 0x9c;
/** Rows that a shape copies as a whole when it changes one of its master's. */
const NAMED_SECTIONS = new Set([0xf0, 0xf2, 0xf3]);
const POINT_SECTION = 7;
const POINT_LIST = 0x71;
const POINT = 0x99;
const NAMES = 0xc9;
const INHERITED_TEXT = 0xfffffffe;
/** Place of the number of lists in the header of a shape. */
const LIST_COUNT = 8;
const STYLE_TABLE = 0x1a;
const STYLE = 0x4a;
const DOCUMENT_BLOCK = 0x31;
const DOCUMENT_SHEET = 0x4f;
const MAX_EVALUATIONS = 20_000;
const MAX_COPIED_RECORDS = 64;

export interface VsdCellEdit {
	readonly address: VsdCellAddress;
	readonly value: number;
}

/** A sheet that is no shape: a page, a style or the document. */
const bareShape = (id: number, headerRecord: VsdRecordLocation): VsdShapeData => ({
	id,
	kind: 'shape',
	headerRecord,
	coordinateSpace: 'shape-local',
	unsupportedGeometry: false,
	unsafeTransform: false,
	unsafeText: false,
	geometry: [],
	geometrySections: [],
});

/** The sheets of one page, created on demand with their master shapes. */
export class VsdPageSheets {
	readonly #sheets = new Map<number, VsdSheet>();
	readonly formats: VsdFormats;
	/** Changes to blocks that hold no sheet, such as the colour table. */
	readonly blockEdits = new Map<VsdBlock, VsdSplice[]>();

	readonly #styles = new Map<number, VsdSheet>();
	#document?: VsdSheet;

	constructor(
		readonly drawing: VsdDrawingData,
		readonly page: VsdPageData,
		formats?: VsdFormats,
	) {
		this.formats = formats ?? new VsdFormats(drawing);
	}

	get shapes(): readonly VsdShapeData[] {
		return this.page.shapes;
	}

	/** The sheet of a shape, or of the page itself for 0. */
	get(id: number): VsdSheet {
		let sheet = this.#sheets.get(id);
		if (!sheet) {
			if (id) {
				const shape = this.shapes.find((item) => item.id === id);
				if (!shape) throw new VsdError('missing-shape');
				const master = this.#master(shape);
				const peer = master && vsdInstancePeer(shape, this.shapes);
				sheet = new VsdSheet(shape, master, 'shape', peer);
			} else {
				if (!this.page.sheetRecord) throw new VsdError('missing-page-sheet');
				sheet = new VsdSheet(bareShape(0, this.page.sheetRecord));
			}
			this.#sheets.set(id, sheet);
		}
		return sheet;
	}

	/** Whether a sheet is one of this page's, rather than a master's or a style's. */
	has(sheet: VsdSheet): boolean {
		return this.#sheets.get(sheet.shape.id) === sheet;
	}

	style(id: number): VsdSheet {
		let sheet = this.#styles.get(id);
		if (!sheet) {
			sheet = new VsdSheet(this.#root(STYLE_TABLE, STYLE, id), undefined, 'style');
			this.#styles.set(id, sheet);
		}
		return sheet;
	}

	/** The sheet of the document, whose cells formulas call `TheDoc`. */
	document(): VsdSheet {
		this.#document ??= new VsdSheet(
			this.#root(DOCUMENT_BLOCK, DOCUMENT_SHEET, 0),
			undefined,
			'document',
		);
		return this.#document;
	}

	#root(blockType: number, type: number, id: number): VsdShapeData {
		const block = this.drawing.blocks.find((item) => item.type === blockType);
		const chunk =
			block && readVsdChunks(block.bytes).find((item) => item.type === type && item.id === id);
		if (!block || !chunk) throw new VsdError('missing-sheet');
		return bareShape(id, { block, offset: chunk.start, length: chunk.length });
	}

	shapeName(id: number): string {
		return readVsdShapeName(this.page, id, this.formats) ?? `Sheet.${id}`;
	}

	colorIndex(color: VsdRgb): number {
		return vsdColorIndex(this, color);
	}

	colorAt(index: number): VsdRgb | undefined {
		return vsdColorAt(this, index);
	}

	all(): VsdSheet[] {
		return [
			...this.#sheets.values(),
			...this.#styles.values(),
			...(this.#document ? [this.#document] : []),
		];
	}

	#master(shape: VsdShapeData): VsdSheet | undefined {
		const master = findVsdMaster(this.drawing, shape, this.shapes);
		if (hasVsdMasterShape(shape) && !master) throw new VsdError('unresolved-master');
		return master;
	}
}

/** Store constants in cells and refresh every formula that reads them, directly or not. */
export function applyVsdCellEdits(sheets: VsdPageSheets, shapeId: number, edits: readonly VsdCellEdit[]): void {
	const sheet = sheets.get(shapeId);
	const work: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	for (const { address, value } of edits) {
		sheet.set(address, value, 'local');
		work.push({ sheet, address });
	}
	settleVsdCells(sheets, work);
}

interface VsdSheetCell {
	readonly sheet: VsdSheet;
	readonly address: VsdCellAddress;
}

/** Evaluate cells again, and then the cells that read them. */
export function refreshVsdCells(sheets: VsdPageSheets, cells: readonly VsdSheetCell[]): void {
	settleVsdCells(sheets, cells.filter(({ sheet, address }) => refresh(sheets, sheet, address)));
}

/** Formulas of a shape that ask for the box around it. */
function boxReaders(source: VsdSheet): ReturnType<VsdSheet['listedDependents']>[number][] {
	const size = [2, 3, 4, 5, 6, 7, 8].map((cell) => ({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell }));
	const found = [VSD_MOVED, ...size].flatMap((address) => [...source.listedDependents(address)]);
	return found.filter((item, i) => {
		if (found.findIndex((other) => other.sheet === item.sheet && sameVsdAddress(other, item)) !== i) return false;
		const formula = item.sheet === undefined || item.sheet === source.shape.id ? source.formula(item) : undefined;
		return !!formula && vsdFormulaAsksBounds(formula.bytes);
	});
}

export function settleVsdCells(sheets: VsdPageSheets, changed: readonly VsdSheetCell[]): void {
	const work = [...changed];
	// Whatever reads a whole path, or the box around it, waits until every row of it is in place.
	const paths = new Map<string, VsdSheetCell>();
	const following = (): VsdSheetCell | undefined => {
		const next = work.shift();
		if (next) return next;
		const [entry] = paths;
		if (entry) paths.delete(entry[0]);
		return entry?.[1];
	};
	let evaluations = 0;
	for (let next = following(); next; next = following()) {
		const { sheet: source, address } = next;
		if (address.section >= VSD_FIRST_GEOMETRY_SECTION && address.section <= VSD_LAST_GEOMETRY_SECTION && address.row) {
			const path = { section: address.section, row: 0, cell: VSD_PATH_CELL };
			paths.set(`${source.container}.${source.shape.id}.${address.section}`, { sheet: source, address: path });
		}
		const own = address.section === VSD_OBJECT_SECTION;
		if (own && address.row === VSD_ROW_TRANSFORM) {
			paths.set(`${source.container}.${source.shape.id}`, { sheet: source, address: VSD_MOVED });
		}
		const moved = own && address.row === VSD_MOVED.row && address.cell === VSD_MOVED.cell;
		const dependents = moved ? boxReaders(source) : [...source.listedDependents(address)];
		for (const item of source.geometryDependents(address)) {
			if (!dependents.some((other) => !other.sheet && sameVsdAddress(other, item))) {
				dependents.push(item);
			}
		}
		for (const dependent of dependents) {
			if (++evaluations > MAX_EVALUATIONS) throw new VsdError('dependent-formula-budget');
			const target = dependent.sheet === undefined ? source : sheets.get(dependent.sheet);
			const cell = { sheet: target, address: { ...dependent, sheet: undefined } };
			if (refresh(sheets, target, cell.address)) work.push(cell);
		}
	}
}

/** Store the current result of a cell's formula; false when that changes nothing. */
function refresh(sheets: VsdPageSheets, target: VsdSheet, address: VsdCellAddress): boolean {
	const formula = target.formula(address);
	if (!formula) {
		// The list can outlive a formula that was replaced by a constant.
		if (target.own(address)) return false;
		// Lists of Visio's own masters also name connection points that are gone: there is nothing to calculate.
		if (address.section === POINT_SECTION && !target.master?.own(address)) return false;
		throw new VsdError('missing-dependent-cell');
	}
	try {
		return refreshNumber(sheets, target, address, formula);
	} catch (error) {
		if (!(error instanceof VsdError) || error instanceof VsdInheritedRecordError) throw error;
		// Texts, colours, units and most functions need the whole evaluator.
		try {
			return refreshVsdCell(sheets, target, address, formula);
		} catch (other) {
			if (other instanceof VsdInheritedRecordError || !(other instanceof VsdError)) throw other;
			throw error;
		}
	}
}

/** Calculate a cell that holds a plain number. */
function refreshNumber(
	sheets: VsdPageSheets,
	target: VsdSheet,
	address: VsdCellAddress,
	formula: { readonly bytes: Uint8Array; readonly inherited: boolean },
): boolean {
	const point = formula.inherited ? undefined : gluePoint(formula.bytes);
	let value: number;
	if (point && address.row === VSD_ROW_ENDPOINTS && address.section === VSD_OBJECT_SECTION) {
		value = evaluateGluePoint(sheets, target, point)[address.cell % 2]!;
	} else {
		const tokens = readVsdFormula(formula.bytes);
		if (!tokens) throw new VsdError('unsupported-dependent-formula');
		value = evaluateVsdFormula(tokens, (reference) => {
			if (reference.sheet === undefined) return target.read(reference);
			return sheets.get(reference.sheet).read(reference);
		});
	}
	if (value === target.read(address)) return false;
	target.set(address, value, 'cached');
	return true;
}

/** Bytes of a new record below a list. */
export function newVsdRecord(
	type: number,
	id: number,
	data: Uint8Array,
	level = 3,
): Uint8Array {
	const bytes = new Uint8Array(VSD_CHUNK_HEADER + data.length + 4);
	const view = dataView(bytes);
	view.setUint32(0, type, true);
	view.setUint32(4, id, true);
	view.setUint32(12, data.length, true);
	view.setUint16(16, level, true);
	bytes[18] = 0x51;
	bytes.set(data, VSD_CHUNK_HEADER);
	return bytes;
}

/** Add records to a shape's property list. */
export function insertVsdProperty(sheet: VsdSheet, type: number, data: Uint8Array): VsdSplice[] {
	return insertVsdProperties(sheet, [[type, data]]);
}

export function insertVsdProperties(
	sheet: VsdSheet,
	records: readonly (readonly [type: number, data: Uint8Array])[],
): VsdSplice[] {
	const list = sheet.first(PROPERTY_LIST);
	if (!list) throw new VsdError('missing-property-list');
	const bytes = sheet.block.bytes;
	const { ids } = readVsdListIds(bytes, list);
	const id = list.list;
	const end = sheet.children(list).at(-1)?.end ?? list.end;
	return [
		replaceVsdListIds(bytes, list, [...ids, ...records.map((_, i) => id + i)], id + records.length),
		...records.map(([type, data], i) => ({
			offset: end,
			remove: 0,
			insert: newVsdRecord(type, id + i, data, list.level + 1),
		})),
	];
}

/** Give an instance its own copy of the master's geometry, with every cell still inherited. */
function insertGeometry(sheet: VsdSheet): VsdSplice[] {
	const master = sheet.master!;
	const bytes = sheet.block.bytes;
	const { ids } = readVsdListIds(bytes, sheet.header);
	let next = sheet.header.list;
	const inserts: VsdSplice[] = [];
	// A master shape is the root of its block, one level above a shape on a page.
	const nesting = sheet.header.level - master.header.level;
	const end = sheet.chunks.at(-1)?.end ?? sheet.header.end;
	for (const list of master.geometryLists()) {
		const header = master.block.bytes.slice(list.offset, list.end);
		dataView(header).setUint32(4, next, true);
		dataView(header).setUint16(16, list.level + nesting, true);
		inserts.push({ offset: end, remove: 0, insert: header });
		for (const row of master.children(list)) {
			const data = vsdChunkData(master.block.bytes, row);
			let copy: Uint8Array;
			// The points of these rows are in the master's own shape data.
			if (row.type === 0xc1 || row.type === 0xc3) throw new VsdError('unsupported-inherited-geometry');
			if (vsdCellLayout(row.type)) copy = inheritedVsdRecord(row.type, data);
			else if (row.type === 0x89 && data.length === 3) copy = Uint8Array.of(data[0]!, 0, 0);
			else throw new VsdError('unsupported-inherited-geometry');
			inserts.push({ offset: end, remove: 0, insert: newVsdRecord(row.type, row.id, copy, row.level + nesting) });
		}
		ids.push(next++);
	}
	return [replaceVsdListIds(bytes, sheet.header, ids, next), ...inserts];
}

/** Give an instance its own copy of the master's connection points, with every cell still inherited. */
function insertPoints(sheet: VsdSheet): VsdSplice[] {
	const { master, header } = sheet;
	const list = master?.first(POINT_LIST);
	// Points with names of their own are found by name, which an instance does not repeat.
	if (!master || !list || sheet.first(POINT_LIST) || master.children(list).some(({ type }) => type !== POINT && type !== NAMES)) {
		throw new VsdError('unsupported-dependent-cell');
	}
	const bytes = master.block.bytes;
	const nesting = header.level - master.header.level;
	const rows = master.children(list).filter(({ type }) => type === POINT);
	const { ids } = readVsdListIds(bytes, list);
	const own = ids.filter((id) => rows.some((row) => row.id === id));
	const insert = [
		vsdList(POINT_LIST, header.list, list.level + nesting, own, list.list),
		...rows.map((row) => {
			const copy = inheritedVsdRecord(POINT, vsdChunkData(bytes, row));
			eachVsdText(POINT, copy, (at) => dataView(copy).setUint32(at, INHERITED_TEXT, true));
			return newVsdRecord(POINT, row.id, copy, row.level + nesting);
		}),
	];
	const next = replaceVsdListIds(sheet.block.bytes, header, readVsdListIds(sheet.block.bytes, header).ids, header.list + 1);
	const head = new Uint8Array(next.insert);
	const count = VSD_CHUNK_HEADER + LIST_COUNT;
	dataView(head).setUint16(count, dataView(head).getUint16(count, true) + 1, true);
	return [{ ...next, insert: head }, { offset: sheet.chunks.at(-1)?.end ?? header.end, remove: 0, insert: joinBytes(insert) }];
}

function insertInherited(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	{ section, row }: VsdCellAddress,
): VsdSplice[] {
	const { formats } = sheets;
	if (section >= VSD_FIRST_GEOMETRY_SECTION && section <= VSD_LAST_GEOMETRY_SECTION) {
		if (sheet.geometryLists().length) throw new VsdError('geometry-section-order');
		return insertGeometry(sheet);
	}
	if (section === POINT_SECTION) return insertPoints(sheet);
	const type = section === VSD_OBJECT_SECTION ? VSD_OBJECT_ROWS.get(row) : undefined;
	if ((section === 3 || section === 4) && row === 0) return ownVsdRuns(sheets, sheet, section);
	if (type === undefined) throw new VsdError('unsupported-dependent-cell');
	const source = formats.record(sheet, type)?.data ?? formats.styleRecord(type, 0);
	if (source) return insertVsdProperty(sheet, type, inheritedVsdRecord(type, source));
	// The formulas of a text block follow as soon as one of its cells is changed.
	if (type === TEXT_TRANSFORM) return insertVsdProperty(sheet, type, emptyVsdTextBlock());
	throw new VsdError('unsupported-dependent-cell');
}

/** Run an edit against the sheets of a page and write every changed record. */
export function editVsdSheets(
	input: Uint8Array,
	pageId: number,
	apply: (sheets: VsdPageSheets) => void,
): Uint8Array {
	let current = input;
	for (let copied = 0; copied <= MAX_COPIED_RECORDS; copied++) {
		const drawing = readVsdDrawing(current);
		const page = drawing.pages.find((item) => item.id === pageId);
		if (!page) throw new VsdError('missing-page');
		const sheets = new VsdPageSheets(drawing, page);
		const edits = new Map<VsdBlock, VsdSplice[]>();
		const add = (sheet: VsdSheet, splices: readonly VsdSplice[]): void => {
			if (splices.length) edits.set(sheet.block, [...(edits.get(sheet.block) ?? []), ...splices]);
		};
		try {
			apply(sheets);
			moveVsdComments(sheets);
		} catch (error) {
			if (!(error instanceof VsdInheritedRecordError)) throw error;
			const { sheet, address } = error;
			if (NAMED_SECTIONS.has(address.section)) {
				if (!sheets.has(sheet)) throw new VsdError('missing-row');
				const next = ownVsdRows(current, pageId, sheet.shape.id, address.section);
				if (next === current) throw new VsdError('missing-row');
				current = next;
				continue;
			}
			add(sheet, insertInherited(sheets, sheet, address));
			current = rewriteVsdBlocks(current, drawing, edits);
			continue;
		}
		for (const sheet of sheets.all()) add(sheet, sheet.splices());
		for (const [block, splices] of sheets.blockEdits) edits.set(block, splices);
		return edits.size ? rewriteVsdBlocks(current, drawing, edits) : current;
	}
	throw new VsdError('inherited-record-budget');
}

const TRANSFORM_CELLS = [
	'pinX',
	'pinY',
	'width',
	'height',
	'localPinX',
	'localPinY',
	'angle',
	'flipX',
	'flipY',
] as const;
const ENDPOINT_CELLS = ['beginX', 'beginY', 'endX', 'endY'] as const;

/** Calculate what reads a shape's text again after the text or its format changed. Without a way to
 * measure text, formulas that cannot be calculated keep their stored results. */
export function refreshVsdTextReaders(input: Uint8Array, pageId: number, shapeId: number): Uint8Array {
	try {
		return editVsdSheets(input, pageId, (sheets) => {
			const sheet = sheets.get(shapeId);
			const readers = sheet.listedDependents(VSD_TEXT);
			if (readers.length) settleVsdCells(sheets, [{ sheet, address: VSD_TEXT }]);
		});
	} catch (error) {
		if (!(error instanceof VsdError) || vsdFormulaSettings().measureText) throw error;
		return input;
	}
}

/** Write the transform values that differ from the stored ones. A changed value becomes a
 * constant; an unchanged one keeps its formula and follows the cells it reads. */
export function editVsdTransform(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	transform: Readonly<VsdTransform>,
	isNew = false,
): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		const stored = sheet.shape.transform;
		if (!stored) throw new VsdError('missing-explicit-transform');
		if (sheet.isOneDimensional()) throw new VsdError('one-dimensional-transform');
		const edits = TRANSFORM_CELLS.flatMap((name, cell) => {
			if (stored[name] === transform[name]) return [];
			const address = { section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell };
			return [{ address, value: Number(transform[name]) }];
		});
		applyVsdCellEdits(sheets, shapeId, edits);
		if (edits.length) followVsdGlue(sheets, shapeId, isNew);
	});
}

/** Move the ends of a one-dimensional shape; its pin, size and angle follow by formula. */
export function editVsdEndpoints(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	endpoints: Readonly<VsdEndpoints>,
): Uint8Array {
	const values = ENDPOINT_CELLS.map((name) => endpoints[name]);
	if (!values.every(Number.isFinite)) throw new VsdError('invalid-endpoints');
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		if (!sheet.isOneDimensional()) throw new VsdError('two-dimensional-shape');
		if (sheet.hasGluedConnector()) throw new VsdError('glued-connector');
		const edits: VsdCellEdit[] = [];
		values.forEach((value, cell) => {
			const address = { section: VSD_OBJECT_SECTION, row: VSD_ROW_ENDPOINTS, cell };
			if (sheet.read(address) === value) return;
			// Replacing a glue formula would leave the page's connection list behind.
			const formula = sheet.formula(address);
			if (formula && !readVsdFormula(formula.bytes)?.every((token) => token.kind !== 'opaque')) {
				throw new VsdError('glued-endpoint');
			}
			edits.push({ address, value });
		});
		applyVsdCellEdits(sheets, shapeId, edits);
	});
}

/** Change stored cells of one geometry row, addressed by section index and row id. */
export function editVsdGeometryRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
	rowId: number,
	cells: ReadonlyMap<number, number>,
): Uint8Array {
	if (![...cells.values()].every(Number.isFinite)) throw new VsdError('invalid-geometry');
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		// Callers see sections in stored order; formulas number them in list order.
		const list = sheet.chunks.filter(
			(chunk) =>
				chunk.type === 0x6c && sheet.children(chunk).some((child) => child.type === 0x89),
		)[sectionIndex];
		if (!list) throw new VsdError('missing-geometry-section');
		const row = readVsdListIds(sheet.block.bytes, list).ids.indexOf(rowId);
		if (row < 0) throw new VsdError('missing-geometry-row');
		const section = VSD_FIRST_GEOMETRY_SECTION + sheet.geometryLists().indexOf(list);
		const edits = [...cells].flatMap(([cell, value]) => {
			const address = { section, row, cell };
			return sheet.read(address) === value ? [] : [{ address, value }];
		});
		applyVsdCellEdits(sheets, shapeId, edits);
	});
}
