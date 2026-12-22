/** Transform, endpoint and geometry edits that keep dependent formulas consistent. */
import { evaluateGluePoint, followVsdGlue, gluePoint } from './vsd-connections.js';
import { inheritedVsdRecord, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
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
	type VsdCellAddress,
} from './vsd-formula.js';
import { rewriteVsdBlocks } from './vsd-rebuild.js';
import {
	readVsdDrawing,
	VsdError,
	type VsdBlock,
	type VsdDrawingData,
	type VsdEndpoints,
	type VsdShapeData,
	type VsdTransform,
} from './vsd-reader.js';
import { VsdFormats } from './vsd-format.js';
import { findVsdMaster, VSD_OBJECT_ROWS, VsdInheritedRecordError, VsdSheet } from './vsd-sheet.js';

const NONE = 0xffffffff;
const PROPERTY_LIST = 0x68;
const MAX_EVALUATIONS = 20_000;
const MAX_COPIED_RECORDS = 64;

export interface VsdCellEdit {
	readonly address: VsdCellAddress;
	readonly value: number;
}

/** The sheets of one page, created on demand with their master shapes. */
export class VsdPageSheets {
	readonly #sheets = new Map<number, VsdSheet>();
	readonly formats: VsdFormats;
	/** Changes to blocks that hold no sheet, such as the colour table. */
	readonly blockEdits = new Map<VsdBlock, VsdSplice[]>();

	constructor(
		readonly drawing: VsdDrawingData,
		readonly shapes: readonly VsdShapeData[],
	) {
		this.formats = new VsdFormats(drawing);
	}

	get(id: number): VsdSheet {
		let sheet = this.#sheets.get(id);
		if (!sheet) {
			const shape = this.shapes.find((item) => item.id === id);
			if (!shape) throw new VsdError('missing-shape');
			sheet = new VsdSheet(shape, this.#master(shape));
			this.#sheets.set(id, sheet);
		}
		return sheet;
	}

	all(): VsdSheet[] {
		return [...this.#sheets.values()];
	}

	#master(shape: VsdShapeData): VsdSheet | undefined {
		const master = findVsdMaster(this.drawing, shape, this.shapes);
		const named = shape.masterShapeId !== undefined && shape.masterShapeId !== NONE;
		if (named && !master) throw new VsdError('unresolved-master');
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
	settle(sheets, work);
}

interface VsdSheetCell {
	readonly sheet: VsdSheet;
	readonly address: VsdCellAddress;
}

/** Evaluate cells again, and then the cells that read them. */
export function refreshVsdCells(sheets: VsdPageSheets, cells: readonly VsdSheetCell[]): void {
	settle(sheets, cells.filter(({ sheet, address }) => refresh(sheets, sheet, address)));
}

function settle(sheets: VsdPageSheets, changed: readonly VsdSheetCell[]): void {
	const work = [...changed];
	let evaluations = 0;
	for (let next = work.shift(); next; next = work.shift()) {
		const { sheet: source, address } = next;
		const dependents = [...source.listedDependents(address)];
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
		throw new VsdError('missing-dependent-cell');
	}
	const point = formula.inherited ? undefined : gluePoint(formula.bytes);
	let value: number;
	if (point && address.row === VSD_ROW_ENDPOINTS && address.section === VSD_OBJECT_SECTION) {
		value = evaluateGluePoint(sheets, target, point)[address.cell % 2]!;
	} else {
		const tokens = readVsdFormula(formula.bytes);
		if (!tokens) throw new VsdError('unsupported-dependent-formula');
		value = evaluateVsdFormula(tokens, (reference) => {
			if (reference.sheet === undefined) return target.read(reference);
			if (formula.inherited) throw new VsdError('unsupported-dependent-formula');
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

function insertInherited(
	sheet: VsdSheet,
	{ section, row }: VsdCellAddress,
	formats: VsdFormats,
): VsdSplice[] {
	if (section >= VSD_FIRST_GEOMETRY_SECTION && section <= VSD_LAST_GEOMETRY_SECTION) {
		if (sheet.geometryLists().length) throw new VsdError('geometry-section-order');
		return insertGeometry(sheet);
	}
	const type = section === VSD_OBJECT_SECTION ? VSD_OBJECT_ROWS.get(row) : undefined;
	const source = type === undefined ? undefined : formats.record(sheet, type);
	if (type === undefined || !source) throw new VsdError('unsupported-dependent-cell');
	return insertVsdProperty(sheet, type, inheritedVsdRecord(type, source.data));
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
		const sheets = new VsdPageSheets(drawing, page.shapes);
		const edits = new Map<VsdBlock, VsdSplice[]>();
		const add = (sheet: VsdSheet, splices: readonly VsdSplice[]): void => {
			if (splices.length) edits.set(sheet.block, [...(edits.get(sheet.block) ?? []), ...splices]);
		};
		try {
			apply(sheets);
		} catch (error) {
			if (!(error instanceof VsdInheritedRecordError)) throw error;
			add(error.sheet, insertInherited(error.sheet, error.address, sheets.formats));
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

/** Write the transform values that differ from the stored ones. A changed value becomes a
 * constant; an unchanged one keeps its formula and follows the cells it reads. */
export function editVsdTransform(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	transform: Readonly<VsdTransform>,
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
		if (edits.length) followVsdGlue(sheets, shapeId);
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
