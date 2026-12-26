/** Reads and changes any ShapeSheet cell of a binary Visio v11 drawing through its formula.
 *
 * A new formula needs three things besides its own bytes: its result, an entry in the reader list
 * of every cell that it names, and new results for the cells that read it. */
import { evaluateGluePoint, followVsdGlue, gluePoint } from './vsd-connections.js';
import {
	changeVsdStoredCell,
	readVsdStoredCell,
	storeVsdCellValue,
	vsdCellForm,
	type VsdStoredValue,
	type VsdValueTables,
} from './vsd-cell-values.js';
import { isLocalVsdCell, readVsdRecordCells } from './vsd-cells.js';
import { dataView, readVsdListIds, readVsdChunks } from './vsd-chunks.js';
import {
	sameVsdAddress,
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_LAST_GEOMETRY_SECTION,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	VSD_ROW_TEXT_TRANSFORM,
	VSD_ROW_TRANSFORM,
	type VsdCellAddress,
} from './vsd-formula.js';
import { evaluateVsdFormulaNode, formatVsdValue, type VsdFormulaContext, type VsdSheetFacts } from './vsd-formula-eval.js';
import {
	decompileVsdFormula,
	encodeVsdFormula,
	parseVsdFormula,
	readVsdFormulaText,
	resolveVsdCell,
	vsdCellName,
	vsdFormulaCalls,
	vsdFormulaReferences,
	writeVsdFormula,
	type VsdFormulaNames,
	type VsdFormulaNode,
	type VsdSheetReference,
	vsdFormulaSheets,
} from './vsd-formula-text.js';
import { VSD_UNITS } from './vsd-formula-names.js';
import {
	numberOf,
	parseVsdNumberText,
	textOfValue,
	unsupported,
	UNIT_ANGLE,
	UNIT_DRAWING,
	VSD_FORMULA_ERRORS,
	vsdNumber,
	type VsdFormulaValue,
} from './vsd-formula-value.js';
import { vsdFormulaSettings } from './vsd-formula-settings.js';
import type { VsdBounds } from './vsd-formula-eval.js';
import { VSD_MOVED, VSD_PATH_CELL, vsdSheetBounds, vsdSheetPath } from './vsd-sheet-path.js';
import { readVsdStyles } from './vsd-styles.js';
import { VsdError, type VsdDrawingData } from './vsd-reader.js';
import { joinBytes, u32, vsdCellBlock, vsdDependent } from './vsd-records.js';
import { editVsdSheets, settleVsdCells, type VsdPageSheets } from './vsd-shape-edit.js';
import {
	VSD_OBJECT_ROWS,
	VSD_SECTION_RECORDS,
	VsdInheritedRecordError,
	type VsdSheet,
} from './vsd-sheet.js';

const NAMES = 0xc9;
const PAGE_ROW = 0x0a;
const PAGE_SHEET = 0x46;
const TYPE_NAMES: Readonly<Record<number, string>> = {
	0x46: 'Page Sheet',
	0x47: 'Group',
	0x48: 'Shape',
	0x4d: 'Guide',
	0x4e: 'Foreign',
};
const MAX_READS = 200;
const STANDARD_COLORS = 24;
/** Glue triggers, which hold a formula or nothing. */
const TRIGGERS = [11, 12];

const isGeometry = (section: number): boolean =>
	section >= VSD_FIRST_GEOMETRY_SECTION && section <= VSD_LAST_GEOMETRY_SECTION;

const localAddress = ({ section, row, cell }: VsdCellAddress): VsdCellAddress => ({
	section,
	row,
	cell,
});

const styleNames = new WeakMap<VsdDrawingData, ReadonlyMap<number, string>>();
function stylesOf({ drawing, formats }: VsdPageSheets): ReadonlyMap<number, string> {
	let names = styleNames.get(drawing);
	if (!names) {
		names = new Map(readVsdStyles(drawing, formats).map(({ id, name }) => [id, name ?? '']));
		styleNames.set(drawing, names);
	}
	return names;
}

/** The sheet that a reference in a formula of `own` points to. */
export function vsdSheetOf(
	sheets: VsdPageSheets,
	own: VsdSheet,
	reference: VsdSheetReference | undefined,
): VsdSheet {
	if (!reference) return own;
	if (reference.kind === 'shape') {
		// A master's formulas name shapes of the master.
		if (!sheets.has(own)) throw new VsdError('unsupported-dependent-formula');
		return sheets.get(reference.id);
	}
	return reference.kind === 'style' ? sheets.style(reference.id) : sheets.document();
}

/** Rows of a named section: the number that formulas use and its position. */
function namedRows(sheet: VsdSheet, section: number): number[] | undefined {
	const place = VSD_SECTION_RECORDS.get(section);
	const list = place && sheet.first(place.list);
	if (!list) return sheet.master ? namedRows(sheet.master, section) : undefined;
	const names = sheet.children(list).find(({ type }) => type === NAMES);
	if (!names) return undefined;
	const data = sheet.block.bytes.subarray(names.start, names.start + names.length);
	const count = dataView(data).getUint32(0, true);
	if (count > (data.length - 4) / 13) throw new VsdError('name-list');
	return Array.from({ length: count }, (_, i) => dataView(data).getUint32(4 + i * 13, true));
}

/** Number of rows in a section without names. */
function rowCount(sheet: VsdSheet, section: number): number {
	const place = VSD_SECTION_RECORDS.get(section);
	const list = place && sheet.first(place.list);
	if (!list) return sheet.master ? rowCount(sheet.master, section) : 0;
	return readVsdListIds(sheet.block.bytes, list).ids.length;
}

/** Names of everything that a formula on a sheet can mention. */
export function vsdFormulaNames(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
): VsdFormulaNames {
	const styles = stylesOf(sheets);
	const target = (reference: VsdSheetReference | undefined): VsdSheet =>
		vsdSheetOf(sheets, sheet, reference);
	const parentOf = (id: number): number => {
		const parent = sheets.shapes.find((shape) => shape.id === id)?.parentId;
		return parent === undefined || parent === 0xffffffff ? 0 : parent;
	};
	const scope = parentOf(sheet.shape.id);
	// Names are unique among the shapes of one group or page only.
	const shapeName = (id: number): string =>
		parentOf(id) === scope ? sheets.shapeName(id) : `Sheet.${id}`;
	const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
	return {
		sheet: sheet.container === 'shape' ? sheet.shape.id : -1,
		shapeName,
		shapeId: (name) => {
			const near = sheets.shapes.find(({ id }) => same(shapeName(id), name));
			if (near) return near.id;
			const found = sheets.shapes.filter(({ id }) => same(sheets.shapeName(id), name));
			if (found.length > 1) throw new VsdError('ambiguous-formula-sheet');
			return found[0]?.id;
		},
		styleName: (id) => styles.get(id),
		styleId: (name) => [...styles].find(([, other]) => same(other, name))?.[0],
		rowName: (reference, section, row) =>
			namedRows(target(reference), section)?.includes(row)
				? (sheets.formats.string(row) ?? `Row_${row}`)
				: undefined,
		rowNumber: (reference, section, name) =>
			namedRows(target(reference), section)?.find((row) =>
				same(sheets.formats.string(row) ?? `Row_${row}`, name),
			),
		rowAt: (reference, section, index) => {
			const rows = namedRows(target(reference), section);
			if (rows) return rows[index];
			return index < rowCount(target(reference), section) ? index : undefined;
		},
	};
}

/** Record type behind a cell; undefined for cells that this version has no place for. */
export function vsdRecordType(sheet: VsdSheet, { section, row }: VsdCellAddress): number | undefined {
	if (section === VSD_OBJECT_SECTION) return VSD_OBJECT_ROWS.get(row);
	if (isGeometry(section)) {
		return sheet.geometryRow(section, row)?.type ?? sheet.master?.geometryRow(section, row)?.type;
	}
	return VSD_SECTION_RECORDS.get(section)?.record;
}

interface Found {
	readonly sheet: VsdSheet;
	readonly type: number;
	readonly data: Uint8Array;
	/** A style's record, which has no sheet of its own here. */
	readonly style?: true;
}

/** The record that supplies a cell: the sheet's own, its master's or its style's. */
function findRecord(sheets: VsdPageSheets, sheet: VsdSheet, address: VsdCellAddress): Found | undefined {
	for (let at: VsdSheet | undefined = sheet; at; at = at.master) {
		const record = at.own(address);
		if (record) return { sheet: at, type: record.chunk.type, data: at.data(record) };
	}
	const { section, row } = address;
	if (section !== VSD_OBJECT_SECTION && !((section === 3 || section === 4) && row === 0)) return undefined;
	const type = vsdRecordType(sheet, address);
	if (type === undefined || (section === VSD_OBJECT_SECTION && row === PAGE_ROW)) return undefined;
	const data = sheets.formats.record(sheet, type)?.data ?? sheets.formats.styleRecord(type, 0);
	return data && { sheet, type, data, style: true };
}

/** Text block of a shape without one: it fills the shape. */
function defaultTextCell(sheets: VsdPageSheets, sheet: VsdSheet, cell: number): VsdFormulaValue {
	const size = (index: number): VsdFormulaValue =>
		readVsdCell(sheets, sheet, { section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell: index });
	if (cell === 6) return vsdNumber(0, 0x50);
	const length = size(2 + (cell % 2));
	if (length.kind !== 'number') return unsupported('unsupported-cell-value');
	const half = cell !== 2 && cell !== 3;
	return vsdNumber(length.value * (half ? 0.5 : 1), length.unit);
}

/** Bytes of the formula that a record holds for a cell. */
export function vsdFormulaIn(type: number, data: Uint8Array, cell: number): Uint8Array | undefined {
	const block = readVsdRecordCells(type, data).blocks.find(
		(item) => item.kind === 2 && item.cell === cell,
	);
	return block && data.subarray(block.offset + 6, block.offset + block.length);
}

/** Whether a record sets a cell itself. One without a tail holds constants only. */
function isOwnCell(type: number, data: Uint8Array, cell: number): boolean {
	const cells = readVsdRecordCells(type, data);
	return !cells.mask.length || isLocalVsdCell(cells, cell) || !!vsdFormulaIn(type, data, cell);
}

/** Current value of any cell, with what it inherits. */
export function readVsdCell(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	address: VsdCellAddress,
	depth = 0,
): VsdFormulaValue {
	if (depth > MAX_READS) throw new VsdError('formula-budget');
	const found = findRecord(sheets, sheet, address);
	if (!found) {
		if (address.section === VSD_OBJECT_SECTION && address.row === VSD_ROW_TEXT_TRANSFORM) {
			return defaultTextCell(sheets, sheet, address.cell);
		}
		throw new VsdError('missing-cell');
	}
	const { type, data } = found;
	const stored = readVsdStoredCell(type, data, address.cell, (index) => found.sheet.textAt(index));
	const form = vsdCellForm(type, address.cell)!;
	const formula = vsdFormulaIn(type, data, address.cell);
	if (stored.literal || (form.kind === 'none' && formula)) {
		// Events and actions keep no result.
		const silent = (type === 0x84 && address.section === 1) || (type === 0xa9 && address.cell === 3);
		if (!formula || silent) return stored.value;
		const node = parseVsdFormula(formula);
		return node.kind === 'text' ? { kind: 'text', value: node.value } : evaluate(sheets, sheet, node, depth + 1);
	}
	if (stored.inheritedText && !found.style) {
		if (found.sheet.master) return readVsdCell(sheets, found.sheet.master, address, depth + 1);
		const style = sheets.formats.styleRecord(type, 0);
		const text = style && vsdFormulaIn(type, style, address.cell);
		const node = text && parseVsdFormula(text);
		return { kind: 'text', value: node?.kind === 'text' ? node.value : '' };
	}
	return stored.value;
}

/** Where a shape's axes are in its parent. */
function frame(sheet: VsdSheet) {
	const { transform } = sheet.shape;
	const at = (cell: number): number =>
		sheet.read({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell });
	if (!transform && !sheet.own({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell: 0 })) {
		throw new VsdError('missing-explicit-transform');
	}
	if (at(7) || at(8)) return unsupported('unsupported-dependent-formula');
	const angle = at(6);
	return { pin: [at(0), at(1)], local: [at(4), at(5)], cos: Math.cos(angle), sin: Math.sin(angle), angle } as const;
}

function toParent(sheet: VsdSheet, x: number, y: number): readonly [number, number] {
	const { pin, local, cos, sin } = frame(sheet);
	const [dx, dy] = [x - local[0], y - local[1]];
	return [pin[0] + dx * cos - dy * sin, pin[1] + dx * sin + dy * cos];
}

function fromParent(sheet: VsdSheet, x: number, y: number): readonly [number, number] {
	const { pin, local, cos, sin } = frame(sheet);
	const [dx, dy] = [x - pin[0], y - pin[1]];
	return [local[0] + dx * cos + dy * sin, local[1] - dx * sin + dy * cos];
}

/** A shape and the groups around it, from the inside out. */
function owners(sheets: VsdPageSheets, sheet: VsdSheet): VsdSheet[] {
	const chain: VsdSheet[] = [];
	for (let at = sheet; at.shape.id && at.container === 'shape' && chain.length < 64; ) {
		chain.push(at);
		const { parentId } = at.shape;
		if (!parentId || parentId === 0xffffffff) break;
		at = sheets.get(parentId);
	}
	return chain;
}

/** Text of a shape without the mark at its end. */
const textOfSheet = (sheet: VsdSheet): string =>
	(sheet.shape.text ?? sheet.master?.shape.text ?? '').replace(/\n$/, '');

function facts(sheets: VsdPageSheets, sheet: VsdSheet): VsdSheetFacts {
	const { type } = sheet.header;
	const isPage = type === PAGE_SHEET;
	const pageName = sheets.formats.pageName(sheets.page.id);
	const text = isPage ? undefined : textOfSheet(sheet);
	return {
		...(TYPE_NAMES[type] ? { id: sheet.shape.id, name: isPage ? 'ThePage' : sheets.shapeName(sheet.shape.id), type, typeName: TYPE_NAMES[type] } : {}),
		...(isPage ? {} : { oneDimensional: sheet.isOneDimensional() }),
		...(pageName === undefined ? {} : { pageName }),
		...(text === undefined ? {} : { text }),
	};
}

/** Box around a sheet in the coordinates of its owner. */
export function vsdBoundsIn(sheets: VsdPageSheets, sheet: VsdSheet, depth = 0): VsdBounds | undefined {
	return vsdSheetBounds(sheet, {
		calculate: (source) => (formula) =>
			numberOf(evaluate(sheets, source, parseVsdFormula(formula), depth + 1)).value,
		members: ({ shape }) =>
			shape.kind === 'group'
				? sheets.shapes.filter((item) => item.parentId === shape.id).map(({ id }) => sheets.get(id))
				: [],
	});
}

/** What the evaluator can see from one sheet. */
export function vsdFormulaContext(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	depth = 0,
): VsdFormulaContext {
	const at = (reference: VsdSheetReference | undefined): VsdSheet => vsdSheetOf(sheets, sheet, reference);
	return {
		now: () => {
			// Days since 30 December 1899 in local time, as Visio counts them.
			const date = new Date();
			return (date.getTime() - date.getTimezoneOffset() * 60_000) / 86_400_000 + 25_569;
		},
		read: (node) => readVsdCell(sheets, at(node.sheet), node.address, depth + 1),
		exists: (node, local) => {
			const source = at(node.sheet);
			const own = source.own(node.address);
			if (own) {
				const data = source.data(own);
				const cells = readVsdRecordCells(own.chunk.type, data);
				const formula = vsdFormulaIn(own.chunk.type, data, node.address.cell);
				if (formula || isLocalVsdCell(cells, node.address.cell)) return true;
			}
			return !local && !!findRecord(sheets, source, node.address);
		},
		facts: (reference) => facts(sheets, at(reference)),
		path: ({ sheet: reference, address }) => {
			if (!isGeometry(address.section) || address.row !== 0 || address.cell !== VSD_PATH_CELL) return null;
			const source = at(reference);
			return vsdSheetPath(source, address.section, (formula) =>
				numberOf(evaluate(sheets, source, parseVsdFormula(formula), depth + 1)).value);
		},
		measure: (reference, most) => {
			const { measureText } = vsdFormulaSettings();
			const source = at(reference);
			const { formats } = sheets;
			const block = formats.textBlock(source);
			if (!measureText || !block) return undefined;
			const text = textOfSheet(source);
			const [across, along] = [block.leftMargin + block.rightMargin, block.topMargin + block.bottomMargin];
			const { width, height } = measureText({
				text,
				characterRuns: formats.characters(source, text.length),
				paragraphRuns: formats.paragraphs(source, text.length),
				// Lines of vertical text run between the top and bottom margins, but Visio adds the others to the width.
				width: most === undefined ? undefined : Math.max(0, most - (block.vertical ? along : across)),
				...(block.vertical ? { vertical: true as const } : {}),
			});
			if (!(width >= 0 && height >= 0 && Number.isFinite(width + height))) {
				throw new VsdError('invalid-text-measure');
			}
			return { width: width + across, height: height + along };
		},
		evaluateText: (reference) => {
			const source = at(reference);
			const text = textOfSheet(source).trim();
			// Visio takes `5"` for a length here, though it is an angle in a formula.
			const number = /^(true|false)$/i.test(text) ? undefined : parseVsdNumberText(text);
			if (number) return number;
			let node: VsdFormulaNode;
			try {
				node = readVsdFormulaText(text, vsdFormulaNames(sheets, source));
			} catch (error) {
				if (!(error instanceof VsdError)) throw error;
				// Numbers with units that are only known to Visio would come out as 0.
				return /^[-+.\d]/.test(text) ? unsupported('unsupported-formula-number') : undefined;
			}
			return evaluate(sheets, source, node, depth + 1);
		},
		bounds: () => vsdBoundsIn(sheets, sheet, depth),
		color: (index) => sheets.colorAt(index),
		toParent: (x, y) => toParent(sheet, x, y),
		toPage: (reference, x, y) => {
			let point = [x, y] as readonly [number, number];
			let angle = 0;
			for (const owner of owners(sheets, at(reference))) {
				point = toParent(owner, ...point);
				angle += frame(owner).angle;
			}
			return [...point, angle];
		},
		fromPage: (reference, x, y) => {
			let point = [x, y] as readonly [number, number];
			let angle = 0;
			for (const owner of owners(sheets, at(reference)).reverse()) {
				point = fromParent(owner, ...point);
				angle -= frame(owner).angle;
			}
			return [...point, angle];
		},
	};
}

function evaluate(sheets: VsdPageSheets, sheet: VsdSheet, node: VsdFormulaNode, depth = 0): VsdFormulaValue {
	return evaluateVsdFormulaNode(node, vsdFormulaContext(sheets, sheet, depth));
}

/** Tables that a sheet's values point into. */
export function vsdValueTables(sheets: VsdPageSheets, sheet: VsdSheet): VsdValueTables {
	return {
		colorIndex: (color) => sheets.colorIndex(color),
		color: (index) => sheets.colorAt(index),
		textIndex: (value) => sheet.addText(value),
		textOf: textOfValue,
	};
}

/** Calculate a cell's formula again; false when that changes nothing. */
export function refreshVsdCell(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	address: VsdCellAddress,
	formula: { readonly bytes: Uint8Array; readonly inherited: boolean },
): boolean {
	const record = sheet.own(address);
	if (!record) throw new VsdInheritedRecordError(sheet, address);
	const type = record.chunk.type;
	const node = parseVsdFormula(formula.bytes);
	const form = vsdCellForm(type, address.cell);
	if (!form) throw new VsdError('unsupported-dependent-cell');
	if (form.kind === 'none') return false;
	const point = formula.inherited ? undefined : gluePoint(formula.bytes);
	const ends = address.section === VSD_OBJECT_SECTION && address.row === VSD_ROW_ENDPOINTS;
	const value =
		point && ends
			? vsdNumber(evaluateGluePoint(sheets, sheet, point)[address.cell % 2]!, UNIT_DRAWING)
			: evaluate(sheets, sheet, node);
	const data = sheet.data(record);
	const before = readVsdStoredCell(type, data, address.cell, (index) => sheet.textAt(index)).value;
	const after = storeVsdCellValue(type, data, address.cell, value, {
		...vsdValueTables(sheets, sheet),
		// Only a text that differs gets a place of its own.
		textIndex: (text) =>
			before.kind === 'text' && before.value === text && node.kind !== 'text'
				? textPlace(data, form.at + (form.kind === 'any' ? 1 : 0))
				: sheet.addText(text),
	}, node.kind === 'text');
	const next = changeVsdStoredCell(type, address.cell, after, undefined, 'cached');
	if (next.length === data.length && next.every((byte, i) => byte === data[i])) return false;
	sheet.update(record, next);
	return true;
}

const textPlace = (data: Uint8Array, offset: number): number => dataView(data).getUint32(offset, true);

/** Add or drop entries of a cell's reader list. */
function changeReaders(
	sheet: VsdSheet,
	source: VsdCellAddress,
	reader: VsdCellAddress,
	readerSheet: VsdSheet,
	pageId: number,
	add: boolean,
): void {
	const record = sheet.own(source);
	if (!record) {
		if (!add) return;
		throw new VsdInheritedRecordError(sheet, source);
	}
	// Lists on a page name a shape; those in styles and the document also name its page.
	const outside = sheet.container !== 'shape';
	const kind = outside ? 5 : 3;
	const own = joinBytes([
		vsdDependent(readerSheet.shape.id, reader),
		...(outside ? [Uint8Array.of(0, 2), u32(pageId)] : []),
	]);
	const { type } = record.chunk;
	const data = sheet.data(record);
	const { layout, blocks } = readVsdRecordCells(type, data);
	const first = layout.flag + 1 + layout.maskBytes;
	const block = blocks.find((item) => item.kind === kind && item.cell === source.cell);
	const entries: Uint8Array[] = [];
	if (block) {
		for (let at = block.offset + 6; at + own.length <= block.offset + block.length; at += own.length) {
			entries.push(data.subarray(at, at + own.length));
		}
	}
	const same = (entry: Uint8Array): boolean => entry.every((byte, i) => byte === own[i]);
	if (entries.some(same) === add) return;
	const next = add ? [...entries, own] : entries.filter((entry) => !same(entry));
	const head = new Uint8Array(first);
	head.set(data.subarray(0, first));
	const list = next.length ? [vsdCellBlock(kind, source.cell, joinBytes(next))] : [];
	const parts = blocks.flatMap((item) =>
		item === block ? list : [data.subarray(item.offset, item.offset + item.length)],
	);
	sheet.update(record, joinBytes([head, ...(block ? [] : list), ...parts]));
}

/** Visio finds the path that follows a shape's size by itself. */
const isImplied = (reader: VsdCellAddress, source: VsdCellAddress, same: boolean): boolean =>
	same && isGeometry(reader.section) && source.section === VSD_OBJECT_SECTION && source.row === VSD_ROW_TRANSFORM;

/** A literal that Visio keeps as a constant rather than as a formula. */
function isConstant(type: number, cell: number, node: VsdFormulaNode): boolean {
	const form = vsdCellForm(type, cell)!;
	if (form.kind === 'none' || form.kind === 'text') return false;
	return node.kind === 'boolean' || (node.kind === 'number' && (node.power ?? 1) === 1);
}

export type VsdFormulaResult = number | string | boolean;

const resultValue = (result: VsdFormulaResult): VsdFormulaValue => {
	if (typeof result === 'string') return { kind: 'text', value: result };
	if (typeof result === 'boolean') return { kind: 'boolean', value: result };
	if (typeof result !== 'number' || !Number.isFinite(result)) throw new VsdError('invalid-formula-result');
	return vsdNumber(result);
};

/** Events, the action of a menu entry and a few locks have a formula without a stored result.
 * Other cells without a place for one are newer than the file format. */
const keepsFormulaOnly = (type: number, cell: number): boolean =>
	type === 0x84 ||
	(type === 0xa9 && cell === 3) ||
	(type === 0xa0 && cell >= 20) ||
	(type === 0xbf && cell === 3);

/** Cells whose changes a formula follows: those that it names, and what the box around the shape
 * depends on. */
function readBy(node: VsdFormulaNode): ReturnType<typeof vsdFormulaReferences> {
	const calls = new Set(vsdFormulaCalls(node));
	const own = (row: number, cell: number) =>
		({ kind: 'cell', address: { section: VSD_OBJECT_SECTION, row, cell } }) as const;
	return [
		...vsdFormulaReferences(node),
		...(calls.has('BOUNDINGBOXDIST') ? [2, 3, 4, 5, 6, 7, 8].map((cell) => own(VSD_ROW_TRANSFORM, cell)) : []),
		...(calls.has('BOUNDINGBOXRECT') ? [own(VSD_MOVED.row, VSD_MOVED.cell)] : []),
	];
}

/** Give a cell another formula. The caller refreshes the cells that read it. */
export function storeVsdFormula(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	target: VsdCellAddress,
	node: VsdFormulaNode,
	names: VsdFormulaNames,
	result?: VsdFormulaResult,
): void {
	const address = localAddress(target);
	const record = sheet.own(address);
	if (!record) throw new VsdInheritedRecordError(sheet, address);
	const { type } = record.chunk;
	const form = vsdCellForm(type, address.cell);
	if (!form || (form.kind === 'none' && !keepsFormulaOnly(type, address.cell))) {
		throw new VsdError('unsupported-cell');
	}
	const pageId = sheets.page.id;
	const old = vsdFormulaIn(type, sheet.data(record), address.cell);
	const references = readBy(node);
	const at = (item: (typeof references)[number]): VsdSheet => vsdSheetOf(sheets, sheet, item.sheet);
	if (references.some((item) => at(item) === sheet && sameVsdAddress(item.address, address))) {
		throw new VsdError('circular-formula');
	}
	const constant = isConstant(type, address.cell, node);
	const bytes = constant ? undefined : encodeVsdFormula(node, names);
	// Everything that a formula names must exist, even when its value is not used.
	for (const item of vsdFormulaReferences(node)) readVsdCell(sheets, at(item), item.address);
	for (const id of vsdFormulaSheets(node)) sheets.get(id);
	const silent = type === 0x84 || (type === 0xa9 && address.cell === 3);
	const value = silent
		? vsdNumber(0)
		: result === undefined
			? evaluate(sheets, sheet, node)
			: resultValue(result);
	const stored: VsdStoredValue = storeVsdCellValue(
		type,
		sheet.data(record),
		address.cell,
		value,
		vsdValueTables(sheets, sheet),
		node.kind === 'text',
	);
	sheet.update(record, changeVsdStoredCell(type, address.cell, stored, bytes));
	if (old) {
		let before: ReturnType<typeof readBy> = [];
		try {
			before = readBy(parseVsdFormula(old));
		} catch (error) {
			// Glue and route formulas hold tokens of their own, which other parts keep in step.
			if (!(error instanceof VsdError)) throw error;
			throw new VsdError('unsupported-formula');
		}
		for (const item of before) {
			changeReaders(at(item), localAddress(item.address), address, sheet, pageId, false);
		}
	}
	for (const item of references) {
		if (isImplied(address, item.address, at(item) === sheet)) continue;
		changeReaders(at(item), localAddress(item.address), address, sheet, pageId, true);
	}
}

/** Default formulas of a text block, which a shape stores as soon as one of its cells changes. */
const TEXT_BLOCK_FORMULAS = [
	'Width*0.5',
	'Height*0.5',
	'Width*1',
	'Height*1',
	'TxtWidth*0.5',
	'TxtHeight*0.5',
];
const TEXT_BLOCK_FLAG = 66;

/** A text block without formulas; its flag says that they are still to be added. */
export function emptyVsdTextBlock(): Uint8Array {
	const data = new Uint8Array(TEXT_BLOCK_FLAG + 3);
	for (let cell = 0; cell < 6; cell++) data[cell * 9] = UNIT_DRAWING;
	data[54] = UNIT_ANGLE;
	data[TEXT_BLOCK_FLAG + 1] = 0x40;
	return data;
}

function completeTextBlock(sheets: VsdPageSheets, sheet: VsdSheet, names: VsdFormulaNames): void {
	const at = (cell: number): VsdCellAddress => ({
		section: VSD_OBJECT_SECTION,
		row: VSD_ROW_TEXT_TRANSFORM,
		cell,
	});
	if (sheet.master?.own(at(0))) return;
	const record = sheet.own(at(0));
	if (!record) throw new VsdInheritedRecordError(sheet, at(0));
	const data = sheet.data(record);
	if (data[TEXT_BLOCK_FLAG] || data[TEXT_BLOCK_FLAG + 1] !== 0x40) return;
	TEXT_BLOCK_FORMULAS.forEach((text, cell) => {
		storeVsdFormula(sheets, sheet, at(cell), readVsdFormulaText(text, names), names);
	});
}

/** Give a cell of a shape, or of the page for shape 0, another formula. */
export function setVsdFormula(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	name: string,
	text: string,
	result?: VsdFormulaResult,
): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) =>
		storeVsdNamedFormula(sheets, shapeId, name, text, result),
	);
}

/** The same within an edit of a page's sheets. */
export function storeVsdNamedFormula(
	sheets: VsdPageSheets,
	shapeId: number,
	name: string,
	text: string,
	result?: VsdFormulaResult,
): void {
	const sheet = sheets.get(shapeId);
	const address = localAddress(resolveVsdCell(name, vsdFormulaNames(sheets, sheet)));
	storeVsdFormulaText(sheets, sheet, address, text, result);
}

/** Store a formula in a cell and refresh what reads it. */
export function storeVsdFormulaText(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	address: VsdCellAddress,
	text: string,
	result?: VsdFormulaResult,
): void {
	const { id: shapeId } = sheet.shape;
	const names = vsdFormulaNames(sheets, sheet);
	const node = readVsdFormulaText(text, names);
	const { section, row } = address;
	const whole = section === VSD_OBJECT_SECTION;
	if (whole && row === VSD_ROW_TEXT_TRANSFORM) completeTextBlock(sheets, sheet, names);
	storeVsdFormula(sheets, sheet, address, node, names, result);
	settleVsdCells(sheets, [{ sheet, address }]);
	if (shapeId && whole && row === VSD_ROW_TRANSFORM) followVsdGlue(sheets, shapeId);
}

/** What a text field shows: its value in its format. */
export function vsdFieldText(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	row: number,
): string | undefined {
	try {
		const [value, picture] = [0, 2].map((cell) => readVsdCell(sheets, sheet, { section: 8, row, cell }));
		if (value!.kind === 'error') return ERROR_NAMES.get(value!.code);
		return formatVsdValue(value!, textOfValue(picture!));
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
}

export interface VsdCell {
	readonly name: string;
	/** What Visio shows for the cell: a formula, or the constant that it holds. */
	readonly formula: string;
	/** Current result. Lengths are inches, angles radians and colours `#rrggbb`. */
	readonly value: number | string | boolean;
	/** Unit in which Visio shows a number, such as `in`, `deg` or `%`. */
	readonly unit?: string;
	/** The formula has no result; the cell shows this error. */
	readonly error?: string;
	/** The shape has no value of its own for this cell. */
	readonly inherited: boolean;
}

const ERROR_NAMES: ReadonlyMap<number, string> = new Map([
	[VSD_FORMULA_ERRORS.divideByZero, '#DIV/0!'],
	[VSD_FORMULA_ERRORS.value, '#VALUE!'],
	[VSD_FORMULA_ERRORS.reference, '#REF!'],
	[VSD_FORMULA_ERRORS.dimension, '#DIM!'],
	[VSD_FORMULA_ERRORS.number, '#NUM!'],
	[VSD_FORMULA_ERRORS.notAvailable, '#N/A'],
]);

const hex = (value: number): string => value.toString(16).padStart(2, '0');

/** Read a cell of a shape, or of the page for shape 0. */
export function readVsdNamedCell(sheets: VsdPageSheets, shapeId: number, name: string): VsdCell {
	const sheet = sheets.get(shapeId);
	const names = vsdFormulaNames(sheets, sheet);
	const address = localAddress(resolveVsdCell(name, names));
	const record = findRecord(sheets, sheet, address);
	const value = readVsdCell(sheets, sheet, address);
	const own = sheet.own(address);
	let bytes: Uint8Array | undefined;
	for (let at: VsdSheet | undefined = sheet; at; at = at.master) {
		const found = at.own(address);
		if (!found) continue;
		const data = at.data(found);
		bytes = vsdFormulaIn(found.chunk.type, data, address.cell);
		if (bytes && at !== sheet) bytes = sheet.ownReferences(bytes) ?? bytes;
		if (isOwnCell(found.chunk.type, data, address.cell)) break;
	}
	if (!bytes && record?.style) bytes = vsdFormulaIn(record.type, record.data, address.cell);
	const formula = bytes
		? decompileVsdFormula(bytes, names)
		: record
			? constantText(record.type, address.cell, value, names)
			: `${TEXT_BLOCK_FORMULAS[address.cell] ?? '0 deg'}`;
	const page = sheet.header.type === PAGE_SHEET;
	const local = !!own && (page || isOwnCell(own.chunk.type, sheet.data(own), address.cell));
	const unit = value.kind === 'number' ? VSD_UNITS.get(value.unit)?.name : undefined;
	return Object.freeze({
		name: vsdCellName(address, names),
		formula,
		value: plainValue(value),
		...(unit ? { unit } : {}),
		...(value.kind === 'error' ? { error: ERROR_NAMES.get(value.code) ?? '#ERROR' } : {}),
		inherited: !local,
	});
}

function plainValue(value: VsdFormulaValue): number | string | boolean {
	switch (value.kind) {
		case 'number':
		case 'currency':
		case 'boolean':
		case 'text':
			return value.value;
		case 'color':
			return `#${hex(value.red)}${hex(value.green)}${hex(value.blue)}`;
		case 'error':
			return 0;
		case 'point':
			return `PNT(${value.x.value},${value.y.value})`;
	}
}

/** A constant the way Visio shows it as a formula. */
function constantText(
	type: number,
	cell: number,
	value: VsdFormulaValue,
	names: VsdFormulaNames,
): string {
	const form = vsdCellForm(type, cell)!;
	if (value.kind === 'color') {
		const { index = 0, red, green, blue } = value;
		// Colours that Visio does not always have are shown as they are.
		if (index >= STANDARD_COLORS && index !== 0xff) return `RGB(${red},${green},${blue})`;
		return `${index + (form.kind === 'color' && index !== 0xff ? form.shift : 0)}`;
	}
	if (value.kind === 'boolean') return value.value ? 'TRUE' : 'FALSE';
	if (value.kind === 'text') return `"${value.value.replaceAll('"', '""')}"`;
	if (value.kind !== 'number') return textOfValue(value);
	if (form.kind === 'none' || (type === 0xa4 && TRIGGERS.includes(cell))) return '';
	return writeVsdFormula({ kind: 'number', value: value.value, unit: value.unit, power: value.power }, names);
}
