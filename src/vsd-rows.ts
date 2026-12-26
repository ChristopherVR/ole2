/** User cells, shape data, actions and connection points: the rows that a shape can hold. */
import { storeVsdFormulaText, vsdFormulaIn, vsdFormulaNames } from './vsd-cell-edit.js';
import { eachVsdText, readVsdStoredCell, vsdCellForm, vsdFormLength } from './vsd-cell-values.js';
import { isLocalVsdCell, readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import {
	encodeVsdNameEntries,
	readVsdNameEntries,
	VsdEdit,
	type VsdNameEntry,
} from './vsd-edit.js';
import { firstVsdString, type VsdFormats } from './vsd-format.js';
import { decompileVsdFormula } from './vsd-formula-text.js';
import { VsdError } from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	f64,
	joinBytes,
	readVsdRecordLinks,
	u32,
	vsdChunk,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
} from './vsd-records.js';
import { addVsdShapeList, moveVsdReferences } from './vsd-geometry-edit.js';
import {
	applyVsdCellEdits,
	editVsdSheets,
	newVsdRecord,
	settleVsdCells,
	type VsdPageSheets,
} from './vsd-shape-edit.js';
import { vsdInstancePeer, type VsdSheet } from './vsd-sheet.js';
import { VsdPageChunks } from './vsd-structure.js';

const NAMES = 0xc9;
const NO_TEXT = 0xfffffffd;
const INHERITED_TEXT = 0xfffffffe;
const MAX_ROWS = 10_000;
const POINTS = { list: 0x71, record: 0x99, section: 7 } as const;

interface RowKind {
	readonly list: number;
	readonly record: number;
	readonly section: number;
}
const USER: RowKind = { list: 0x67, record: 0xb4, section: 0xf2 };
const PROPERTY: RowKind = { list: 0x6d, record: 0xb6, section: 0xf3 };
const ACTION: RowKind = { list: 0x6e, record: 0xa9, section: 0xf0 };
const HYPERLINK: RowKind = { list: 0x73, record: 0xc4, section: 0xf4 };

/** A number is in inches, radians or whatever unit its cell has. */
export type VsdRowValue = number | string | boolean;

export interface VsdUserRow {
	readonly name: string;
	/** Current result; absent for kinds of values that are not text, numbers or true and false. */
	readonly value?: VsdRowValue;
	/** Formula behind the value; absent for a constant. */
	readonly formula?: string;
	readonly prompt: string;
}
/** A formula replaces the value; giving both is refused. */
export type VsdUserChanges = Partial<Omit<VsdUserRow, 'name'>>;

const PROPERTY_TYPES = [
	'string',
	'list',
	'number',
	'boolean',
	'variable-list',
	'date',
	'duration',
	'currency',
] as const;
export interface VsdPropertyRow extends VsdUserRow {
	readonly label: string;
	/** Format picture, or the choices of a list separated by semicolons. */
	readonly format: string;
	readonly sortKey: string;
	readonly type: (typeof PROPERTY_TYPES)[number];
	readonly invisible: boolean;
	/** Ask for the value when someone creates an instance. */
	readonly ask: boolean;
}
export type VsdPropertyChanges = Partial<Omit<VsdPropertyRow, 'name'>>;

export interface VsdActionRow {
	readonly name: string;
	/** Text in the menu; `&` stands in front of the access key. */
	readonly menu: string;
	readonly prompt: string;
	/** Formula that runs when the entry is chosen, such as `SETF(GetRef(Width),"3 in")`. */
	readonly action: string;
	readonly checked: boolean;
	readonly disabled: boolean;
	readonly invisible: boolean;
	/** A line stands above the entry. */
	readonly beginGroup: boolean;
	readonly sortKey: string;
}
export type VsdActionChanges = Partial<Omit<VsdActionRow, 'name'>>;

export interface VsdHyperlinkRow {
	readonly name: string;
	/** Text that Visio shows for the link. */
	readonly description: string;
	/** File or web address; empty for a place in this drawing. */
	readonly address: string;
	/** Place in the target, such as a page name or an anchor. */
	readonly subAddress: string;
	/** Values that a web address takes, such as `x=1&y=2`. */
	readonly extraInfo: string;
	/** Frame of the web page to open the link in. */
	readonly frame: string;
	readonly sortKey: string;
	readonly newWindow: boolean;
	/** The link that opens when the shape has several. */
	readonly isDefault: boolean;
	readonly invisible: boolean;
}
export type VsdHyperlinkChanges = Partial<Omit<VsdHyperlinkRow, 'name'>>;

export interface VsdConnectionPoint {
	/** Place in the shape, from its lower left corner. */
	readonly x: number;
	readonly y: number;
	readonly directionX: number;
	readonly directionY: number;
}

/** Cells of text fields. */
const TEXTS: Readonly<Record<string, number>> = { prompt: 1, label: 2, format: 3, sortKey: 4 };
const ACTION_TEXTS: Readonly<Record<string, number>> = { menu: 0, prompt: 1, sortKey: 16 };
/** Switches of an action with a byte of their own, and those that share one. */
const ACTION_BYTES: Readonly<Record<string, readonly [offset: number, cell: number]>> = {
	checked: [21, 4],
	disabled: [22, 5],
};
const ACTION_SWITCH_BYTE = 23;
const ACTION_SWITCHES: Readonly<Record<string, readonly [bit: number, cell: number]>> = {
	invisible: [2, 7],
	beginGroup: [4, 8],
};
const HYPERLINK_TEXTS: Readonly<Record<string, number>> = {
	description: 0,
	address: 1,
	subAddress: 2,
	extraInfo: 3,
	frame: 4,
	sortKey: 15,
};
const HYPERLINK_SWITCH_BYTE = 20;
const HYPERLINK_SWITCHES: Readonly<Record<string, readonly [bit: number, cell: number]>> = {
	newWindow: [1, 5],
	isDefault: [4, 7],
	invisible: [8, 8],
};
const ACTION_CELL = 3;
const TYPE_BYTE = 25;
const TYPE_CELL = 5;
/** Both switches of shape data share a byte. */
const SWITCH_BYTE = 27;
const SWITCHES: Readonly<Record<string, readonly [bit: number, cell: number]>> = {
	invisible: [1, 6],
	ask: [2, 7],
};

/** Text cells of a kind of row, and its switches. */
const textsOf = (kind: RowKind): Readonly<Record<string, number>> =>
	kind === HYPERLINK ? HYPERLINK_TEXTS : kind === ACTION ? ACTION_TEXTS : TEXTS;
const switchesOf = (kind: RowKind) =>
	kind === HYPERLINK
		? ([HYPERLINK_SWITCH_BYTE, HYPERLINK_SWITCHES] as const)
		: kind === ACTION
			? ([ACTION_SWITCH_BYTE, ACTION_SWITCHES] as const)
			: ([SWITCH_BYTE, SWITCHES] as const);
/** Rows whose first cell holds a value or a formula. */
const hasValue = (kind: RowKind): boolean => kind === USER || kind === PROPERTY;

interface NamedRow {
	readonly entry: VsdNameEntry;
	readonly chunk: VsdChunk;
	readonly data: Uint8Array;
	/** The sheet that holds the row. */
	readonly sheet: VsdSheet;
	/** The same row in the master, for what this one inherits. */
	readonly master?: NamedRow;
}

/** Named rows of a shape. A list of its own is complete: it replaces the master's. */
function namedRows(sheet: VsdSheet, kind: RowKind): NamedRow[] {
	const list = sheet.first(kind.list);
	const master = sheet.master;
	if (!list) return master ? namedRows(master, kind) : [];
	const { bytes } = sheet.block;
	const chunks = sheet.children(list);
	const names = chunks.find((chunk) => chunk.type === NAMES);
	if (!names) return [];
	const inherited = master ? namedRows(master, kind) : [];
	return readVsdNameEntries(vsdChunkData(bytes, names)).flatMap((entry): NamedRow[] => {
		const same = ({ type, id }: VsdChunk): boolean => type === kind.record && id === entry.owner;
		const chunk = chunks.find(same);
		const source = inherited.find(({ entry: other }) => other.owner === entry.owner);
		// A row that is as in the master is only named here.
		if (!chunk) return source ? [{ ...source, entry }] : [];
		return [
			{
				entry,
				chunk,
				data: vsdChunkData(bytes, chunk),
				sheet,
				...(source ? { master: source } : {}),
			},
		];
	});
}

/** Result of a cell; undefined for a kind of value that this cannot tell. */
function resultOf(kind: RowKind, row: NamedRow, cell: number): VsdRowValue | undefined {
	const stored = readVsdStoredCell(kind.record, row.data, cell, (index) => row.sheet.textAt(index));
	if (stored.literal) {
		return firstVsdString(kind.record, row.data, cell) ?? (row.master ? resultOf(kind, row.master, cell) : '');
	}
	if (stored.inheritedText) return row.master ? resultOf(kind, row.master, cell) : '';
	const { value } = stored;
	if (value.kind === 'currency') return value.value;
	if (value.kind === 'number') return Number.isFinite(value.value) ? value.value : undefined;
	return value.kind === 'text' || value.kind === 'boolean' ? value.value : undefined;
}

function textOf(kind: RowKind, row: NamedRow, cell: number): string {
	return String(resultOf(kind, row, cell) ?? '');
}

/** Value and formula of a row's first cell. */
function valueOf(kind: RowKind, row: NamedRow, sheets: VsdPageSheets): { value?: VsdRowValue; formula?: string } {
	if (row.data.length < 9) throw new VsdError('cell-bounds');
	let value: VsdRowValue | undefined;
	try {
		value = resultOf(kind, row, 0);
	} catch (error) {
		// Areas, blocks of data and other rare values.
		if (!(error instanceof VsdError)) throw error;
	}
	const formula = formulaOf(kind, row, 0, sheets);
	return {
		...(value === undefined ? {} : { value }),
		...(formula === undefined || firstVsdString(kind.record, row.data, 0) === value ? {} : { formula }),
	};
}

function formulaOf(kind: RowKind, row: NamedRow, cell: number, sheets: VsdPageSheets): string | undefined {
	const { sheet, data } = row;
	const bytes = vsdFormulaIn(kind.record, data, cell);
	if (!bytes) {
		// A constant of the instance hides the master's formula.
		if (isLocalVsdCell(readVsdRecordCells(kind.record, data), cell)) return undefined;
		return row.master && formulaOf(kind, row.master, cell, sheets);
	}
	try {
		return decompileVsdFormula(bytes, vsdFormulaNames(sheets, sheet));
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
}

function rowName(formats: VsdFormats, { name }: VsdNameEntry): string {
	return formats.string(name) ?? `Row_${name}`;
}

export function readVsdUserRows(sheet: VsdSheet, sheets: VsdPageSheets): readonly VsdUserRow[] {
	return Object.freeze(
		namedRows(sheet, USER).map((row) => {
			return Object.freeze({
				name: rowName(sheets.formats, row.entry),
				...valueOf(USER, row, sheets),
				prompt: textOf(USER, row, 1),
			});
		}),
	);
}

export function readVsdProperties(sheet: VsdSheet, sheets: VsdPageSheets): readonly VsdPropertyRow[] {
	return Object.freeze(
		namedRows(sheet, PROPERTY).map((row) => {
			if (row.data.length < 31) throw new VsdError('cell-bounds');
			return Object.freeze({
				name: rowName(sheets.formats, row.entry),
				label: textOf(PROPERTY, row, 2),
				...valueOf(PROPERTY, row, sheets),
				type: PROPERTY_TYPES[row.data[TYPE_BYTE]!] ?? 'string',
				format: textOf(PROPERTY, row, 3),
				prompt: textOf(PROPERTY, row, 1),
				sortKey: textOf(PROPERTY, row, 4),
				invisible: !!(row.data[SWITCH_BYTE]! & 1),
				ask: !!(row.data[SWITCH_BYTE]! & 2),
			});
		}),
	);
}

export function readVsdActions(sheet: VsdSheet, sheets: VsdPageSheets): readonly VsdActionRow[] {
	return Object.freeze(
		namedRows(sheet, ACTION).map((row) => {
			if (row.data.length < 40) throw new VsdError('cell-bounds');
			return Object.freeze({
				name: rowName(sheets.formats, row.entry),
				menu: textOf(ACTION, row, 0),
				prompt: textOf(ACTION, row, 1),
				action: formulaOf(ACTION, row, 3, sheets)?.replace(/^""$/, '') ?? '',
				checked: !!row.data[21],
				disabled: !!row.data[22],
				invisible: !!(row.data[ACTION_SWITCH_BYTE]! & 2),
				beginGroup: !!(row.data[ACTION_SWITCH_BYTE]! & 4),
				sortKey: textOf(ACTION, row, 16),
			});
		}),
	);
}

export function readVsdHyperlinks(sheet: VsdSheet, sheets: VsdPageSheets): readonly VsdHyperlinkRow[] {
	return Object.freeze(
		namedRows(sheet, HYPERLINK).map((row) => {
			if (row.data.length < 42) throw new VsdError('cell-bounds');
			const text = (cell: number): string => textOf(HYPERLINK, row, cell);
			const switches = row.data[HYPERLINK_SWITCH_BYTE]!;
			return Object.freeze({
				name: rowName(sheets.formats, row.entry),
				description: text(0),
				address: text(1),
				subAddress: text(2),
				extraInfo: text(3),
				frame: text(4),
				sortKey: text(15),
				newWindow: !!(switches & 1),
				isDefault: !!(switches & 4),
				invisible: !!(switches & 8),
			});
		}),
	);
}

export function readVsdConnectionPoints(sheet: VsdSheet): readonly VsdConnectionPoint[] {
	const list = sheet.first(POINTS.list);
	if (!list) return sheet.master ? readVsdConnectionPoints(sheet.master) : Object.freeze([]);
	const { ids } = readVsdListIds(sheet.block.bytes, list);
	return Object.freeze(
		ids.map((_, row) => {
			const at = (cell: number): number => sheet.read({ section: POINTS.section, row, cell });
			return Object.freeze({ x: at(0), y: at(1), directionX: at(2), directionY: at(3) });
		}),
	);
}

/** New bytes of a record: some cells get text and others a stored constant. */
function changeRow(
	type: number,
	data: Uint8Array,
	texts: ReadonlyMap<number, string>,
	constants: readonly (readonly [cell: number, offset: number, value: Uint8Array])[],
): Uint8Array {
	const { layout } = readVsdRecordCells(type, data);
	const next = changeVsdRecordLinks(type, data, {
		formula: ({ cell, bytes }) =>
			texts.has(cell) || constants.some(([other]) => other === cell) ? undefined : bytes,
	});
	next[layout.flag] = 1;
	const bit = (cell: number, on: boolean): void => {
		const at = layout.flag + 1 + (cell >>> 3);
		next[at] = on ? next[at]! | (1 << (cell & 7)) : next[at]! & ~(1 << (cell & 7));
	};
	for (const [cell, offset, value] of constants) {
		next.set(value, offset);
		bit(cell, true);
	}
	for (const cell of texts.keys()) bit(cell, false);
	return joinBytes([next, ...[...texts].map(([cell, text]) => vsdFormula(cell, code.text(text)))]);
}

const TEXT_VALUE = joinBytes([Uint8Array.of(0xe8), u32(NO_TEXT, 0)]);

function checkText(value: unknown): string {
	if (typeof value !== 'string' || /[\u0000\ufffc-\uffff]|\p{Surrogate}/u.test(value)) {
		throw new VsdError('invalid-row-value');
	}
	return value;
}

/** Changes of a row as cells; a text value is stored in its formula. */
function applyChanges(
	kind: RowKind,
	data: Uint8Array,
	changes: Readonly<Record<string, unknown>>,
): Uint8Array {
	const texts = new Map<number, string>();
	const constants: [number, number, Uint8Array][] = [];
	const names = textsOf(kind);
	const setText = (cell: number, value: string): void => {
		const form = vsdCellForm(kind.record, cell);
		// The text is in the formula from now on, not among the shape's texts.
		if (form?.kind === 'text' && dataView(next).getUint32(form.at, true) !== NO_TEXT) {
			next = new Uint8Array(next);
			next.set(u32(NO_TEXT), form.at);
		}
		texts.set(cell, value);
	};
	let next = data;
	const [switchByte, switchCells] = switchesOf(kind);
	let switches = kind === USER ? 0 : data[switchByte]!;
	for (const [name, value] of Object.entries(changes)) {
		if (value === undefined) continue;
		if (name === 'value' && hasValue(kind)) {
			if (typeof value === 'string') {
				next = new Uint8Array(next);
				next.set(TEXT_VALUE, 0);
				texts.set(0, checkText(value));
			} else if (typeof value === 'boolean') {
				constants.push([0, 0, Uint8Array.of(0x61, +value, 0, 0, 0, 0, 0, 0, 0)]);
			} else if (typeof value === 'number' && Number.isFinite(value)) {
				// The unit stays when the cell had a number before.
				const unit = data[0]! >= 0x20 && data[0]! < 0x60 ? data[0]! : 0x20;
				constants.push([0, 0, joinBytes([Uint8Array.of(unit), f64(value)])]);
			} else throw new VsdError('invalid-row-value');
		} else if (Object.hasOwn(names, name) && (kind !== USER || name === 'prompt')) {
			setText(names[name]!, checkText(value));
		} else if (name === 'type' && kind === PROPERTY) {
			const type = PROPERTY_TYPES.indexOf(value as (typeof PROPERTY_TYPES)[number]);
			if (type < 0) throw new VsdError('invalid-row-value');
			constants.push([TYPE_CELL, TYPE_BYTE, Uint8Array.of(type, 0)]);
		} else if (Object.hasOwn(ACTION_BYTES, name) && kind === ACTION) {
			if (typeof value !== 'boolean') throw new VsdError('invalid-row-value');
			const [offset, cell] = ACTION_BYTES[name]!;
			constants.push([cell, offset, Uint8Array.of(+value)]);
		} else if (Object.hasOwn(switchCells, name) && kind !== USER) {
			if (typeof value !== 'boolean') throw new VsdError('invalid-row-value');
			const [bit, cell] = switchCells[name]!;
			switches = value ? switches | bit : switches & ~bit;
			constants.push([cell, switchByte, Uint8Array.of(switches)]);
		} else throw new VsdError('unsupported-row-field');
	}
	return texts.size || constants.length ? changeRow(kind.record, next, texts, constants) : data;
}

/** An empty row as Visio adds it. */
function emptyRow(kind: RowKind): Uint8Array {
	const empty = (...cells: number[]) => cells.map((cell) => vsdFormula(cell, code.text('')));
	const zero = joinBytes([Uint8Array.of(0x20), f64(0)]);
	if (kind === USER) {
		return joinBytes([zero, u32(NO_TEXT), Uint8Array.of(1, 1), ...empty(1)]);
	}
	if (kind === ACTION) {
		return joinBytes([
			u32(NO_TEXT, NO_TEXT, NO_TEXT),
			zero,
			// Checked, disabled and the switches.
			new Uint8Array(3),
			u32(NO_TEXT, NO_TEXT, NO_TEXT, NO_TEXT),
			new Uint8Array(12),
			Uint8Array.of(1, 0xf0, 3, 0, 0),
			...empty(0, 1, 2, 3, 14, 15, 16),
		]);
	}
	if (kind === HYPERLINK) {
		return joinBytes([
			u32(NO_TEXT, NO_TEXT, NO_TEXT, NO_TEXT, NO_TEXT),
			Uint8Array.of(0, 0x20),
			new Uint8Array(8),
			u32(INHERITED_TEXT, NO_TEXT),
			new Uint8Array(4),
			Uint8Array.of(1, 0xa0, 1, 0),
			...empty(0, 1, 2, 3, 4, 15),
		]);
	}
	return joinBytes([
		TEXT_VALUE,
		u32(NO_TEXT, NO_TEXT, NO_TEXT, NO_TEXT),
		// Type, two switches and the language, US English.
		Uint8Array.of(0, 0, 0, 0x09, 0x04, 0),
		Uint8Array.of(1, 0xe0, 0xc1, 0, 0),
		...empty(1, 2, 3, 4, 0),
	]);
}

interface OwnRows {
	readonly edit: VsdEdit;
	readonly chunks: VsdPageChunks;
	readonly header: VsdChunk;
	readonly list?: VsdChunk;
	readonly names?: VsdChunk;
	readonly entries: VsdNameEntry[];
}

function open(input: Uint8Array, pageId: number, shapeId: number, kind: RowKind): OwnRows {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find((item) => item.id === shapeId);
	if (!shape && shapeId) throw new VsdError('missing-shape');
	const chunks = new VsdPageChunks(page);
	// The page itself counts as shape 0.
	const header = shape ? chunks.header(shape) : chunks.sheet;
	const own = chunks.own(header);
	const list = own.find((chunk) => chunk.type === kind.list);
	const names = list && chunks.below(list).find((chunk) => chunk.type === NAMES);
	return {
		edit,
		chunks,
		header,
		...(list ? { list } : {}),
		...(names ? { names } : {}),
		entries: names ? readVsdNameEntries(vsdChunkData(chunks.bytes, names)) : [],
	};
}

function rowChunk(kind: RowKind, id: number, level: number, data: Uint8Array): Uint8Array {
	const record = newVsdRecord(kind.record, id, data, level);
	if (!listsRows(kind)) record[18] = 0x50;
	return record;
}

/** Lists of hyperlinks name their rows, and the names before them; the other lists do not. */
const listsRows = (kind: RowKind): boolean => kind === HYPERLINK;
const namesMarker = (kind: RowKind): number => (listsRows(kind) ? 0x51 : 0x50);

type Peer = (masterShapeId: number) => number | undefined;

/** A master's row as a row of the instance itself, with the results that the instance stored. */
function ownRow(kind: RowKind, row: NamedRow, peer: Peer, stored?: Uint8Array): Uint8Array {
	const links = readVsdRecordLinks(kind.record, row.data)!;
	const next = changeVsdRecordLinks(kind.record, row.data, {
		dependents: () => [],
		formula: ({ bytes, sheets }) => {
			const copy = new Uint8Array(bytes);
			for (const at of sheets) {
				const id = dataView(bytes).getUint32(at, true);
				const target = id ? peer(id) : 0;
				if (target === undefined) throw new VsdError('unsupported-inherited-row');
				dataView(copy).setUint32(at, target, true);
			}
			return copy;
		},
	});
	const cells = readVsdRecordCells(kind.record, next);
	if (stored) {
		cells.layout.cells.forEach((_, cell) => {
			const form = vsdCellForm(kind.record, cell);
			const size = form && form.kind !== 'none' ? vsdFormLength(form) : 0;
			if (!form || !size || form.at + size > Math.min(stored.length, cells.layout.flag)) return;
			if (form.kind === 'text' && dataView(stored).getUint32(form.at, true) >= INHERITED_TEXT - 1) return;
			next.set(stored.subarray(form.at, form.at + size), form.at);
		});
	}
	// Every cell without a formula is a constant from now on.
	const mask = kind === USER ? [1] : kind === PROPERTY ? [0xe1, 0xc1, 0, 0] : undefined;
	if (mask && !isLocalVsdCell(cells, 0)) {
		const formulas = new Set(links.formulas.map(({ cell }) => cell));
		mask.forEach((bits, i) => (next[cells.layout.flag + 1 + i]! |= bits));
		if (formulas.has(0)) next[cells.layout.flag + 1]! &= ~1;
	}
	next[cells.layout.flag] = 1;
	return next;
}

/** Texts of the master that its rows show by number, for the rows that an instance took over. */
function takeTexts(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	kind: RowKind,
	taken: ReadonlyMap<number, NamedRow>,
	stored: ReadonlyMap<number, Uint8Array>,
): Uint8Array {
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		for (const row of namedRows(sheet, kind)) {
			const source = taken.get(row.entry.owner);
			if (!source || row.sheet !== sheet) continue;
			const own = stored.get(row.entry.owner);
			const next = new Uint8Array(row.data);
			let changed = false;
			eachVsdText(kind.record, next, (at) => {
				const index = dataView(next).getUint32(at, true);
				if (index >= INHERITED_TEXT - 1) return;
				// A number that the instance stored already counts among its own texts.
				if (own && own.length >= at + 4 && dataView(own).getUint32(at, true) === index) return;
				const text = source.sheet.textAt(index);
				if (text === undefined) return;
				dataView(next).setUint32(at, sheet.addText(text), true);
				changed = true;
			});
			if (changed) sheet.replace(row.chunk, next);
		}
	});
}

/** Give an instance its own complete list of rows, which is how Visio stores a changed one. */
function ownRows(input: Uint8Array, pageId: number, shapeId: number, kind: RowKind): Uint8Array {
	let source: { rows: NamedRow[]; next: number; peer: Peer } | undefined;
	editVsdSheets(input, pageId, (sheets) => {
		const { master, shape } = sheets.get(shapeId);
		const list = master?.first(kind.list);
		const peer = vsdInstancePeer(shape, sheets.shapes);
		if (master && list) source = { rows: namedRows(master, kind), next: list.list, peer };
	});
	if (!source?.rows.length) return input;
	const { edit, chunks, header, list } = open(input, pageId, shapeId, kind);
	const { rows, next, peer } = source;
	const taken = new Map<number, NamedRow>();
	const stored = new Map<number, Uint8Array>();
	const take = (row: NamedRow, own?: Uint8Array): Uint8Array => {
		taken.set(row.chunk.id, row);
		if (own) stored.set(row.chunk.id, own);
		return ownRow(kind, row, peer, own);
	};
	const finish = (): Uint8Array => takeTexts(edit.apply(), pageId, shapeId, kind, taken, stored);
	if (list) {
		// Rows that so far only repeat the master.
		const splices: VsdSplice[] = [];
		const { flag } = readVsdRecordCells(kind.record, rows[0]!.data).layout;
		for (const chunk of chunks.below(list).filter((item) => item.type === kind.record)) {
			const data = vsdChunkData(chunks.bytes, chunk);
			const row = rows.find((item) => item.chunk.id === chunk.id);
			if (!row || data[flag]) continue;
			splices.push(replaceVsdChunkData(chunks.bytes, chunk, take(row, data)));
		}
		const names = chunks.below(list).find((item) => item.type === NAMES);
		const named = names ? readVsdNameEntries(vsdChunkData(chunks.bytes, names)) : [];
		const present = new Set(chunks.below(list).flatMap(({ type, id }) => (type === kind.record ? [id] : [])));
		const missing = rows.filter(
			({ chunk }) => !present.has(chunk.id) && named.some(({ owner }) => owner === chunk.id),
		);
		if (missing.length) {
			const ids = readVsdListIds(chunks.bytes, list);
			const added = missing.map(({ chunk }) => chunk.id);
			if (listsRows(kind)) {
				splices.push(
					replaceVsdListIds(chunks.bytes, list, [...ids.ids, ...added.filter((id) => !ids.ids.includes(id))]),
				);
			}
			splices.push({
				offset: chunks.below(list).at(-1)!.end,
				remove: 0,
				insert: joinBytes(
					missing.map((row) => rowChunk(kind, row.chunk.id, list.level + 1, take(row))),
				),
			});
		}
		if (!splices.length) return input;
		splices.push({ offset: list.start + 8, remove: 1, insert: Uint8Array.of(1) });
		edit.splice(chunks.block, ...splices);
		return finish();
	}
	const level = header.level + 1;
	const ids = listsRows(kind) ? [0, ...rows.map(({ chunk }) => chunk.id)] : [];
	const insert = vsdList(kind.list, header.list, level, ids, next);
	insert[insert.length - ids.length * 4 - 4 - 24] = 1;
	edit.splice(
		chunks.block,
		...addVsdShapeList(
			chunks,
			header,
			joinBytes([
				insert,
				vsdChunk(NAMES, 0, level + 1, encodeVsdNameEntries(rows.map(({ entry }) => entry)), namesMarker(kind)),
				...rows.map((row) => rowChunk(kind, row.chunk.id, level + 1, take(row))),
			]),
		),
	);
	for (const { entry } of rows) edit.markUsed(pageId, 0, entry.name);
	return finish();
}

/** Give an instance its own copy of the named rows in a section; the same bytes if it has one. */
export function ownVsdRows(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	section: number,
): Uint8Array {
	const kind = [USER, PROPERTY, ACTION, HYPERLINK].find((item) => item.section === section);
	return kind ? ownRows(input, pageId, shapeId, kind) : input;
}

function findRow({ edit, entries }: OwnRows, name: string): VsdNameEntry | undefined {
	const lower = String(name).toLowerCase();
	return entries.find((entry) => edit.string(entry.name)?.toLowerCase() === lower);
}

function quotedTexts(kind: RowKind, values: Record<string, unknown>): [number, string][] {
	const names = { ...textsOf(kind), ...(hasValue(kind) ? { value: 0 } : {}) };
	return Object.entries(names).flatMap(([name, cell]): [number, string][] => {
		const text = values[name];
		return typeof text === 'string' && text.includes('"') ? [[cell, text]] : [];
	});
}

/** Change a row, or add it when the shape has none with this name. */
function setRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	kind: RowKind,
	name: string,
	changes: object,
): Uint8Array {
	const { formula, action, ...values }: Record<string, unknown> = { ...changes };
	if (formula !== undefined && (!hasValue(kind) || values.value !== undefined)) {
		throw new VsdError('unsupported-row-field');
	}
	if (action !== undefined && kind !== ACTION) throw new VsdError('unsupported-row-field');
	const target = open(ownRows(input, pageId, shapeId, kind), pageId, shapeId, kind);
	const { edit, chunks, header, list, names, entries } = target;
	const found = findRow(target, name);
	let row: number;
	if (found && list) {
		const chunk = chunks
			.below(list)
			.find((item) => item.type === kind.record && item.id === found.owner);
		if (!chunk) throw new VsdError('missing-row');
		const data = vsdChunkData(chunks.bytes, chunk);
		const next = applyChanges(kind, data, values);
		if (next === data && formula === undefined && action === undefined) return input;
		if (next !== data) edit.splice(chunks.block, replaceVsdChunkData(chunks.bytes, chunk, next));
		row = found.name;
	} else {
		if (typeof name !== 'string' || !/^\p{L}[\p{L}\p{N}_.]{0,254}$/u.test(name) || /\p{Surrogate}/u.test(name)) {
			throw new VsdError('invalid-name');
		}
		if (entries.length >= MAX_ROWS) throw new VsdError('row-budget');
		const data = applyChanges(kind, emptyRow(kind), values);
		const level = header.level + 2;
		// Rows of one name in several shapes share the stored text.
		row = edit.addString(name);
		// Inherited rows are named under their id in the master, which the list does not count.
		const id = Math.max(list?.list ?? 1, ...entries.map(({ owner }) => owner + 1));
		const next = [...entries, { name: row, universal: row, owner: id, flag: 0 }];
		const record = rowChunk(kind, id, level, data);
		if (list && names) {
			edit.splice(
				chunks.block,
				replaceVsdListIds(
					chunks.bytes,
					list,
					listsRows(kind) ? [...readVsdListIds(chunks.bytes, list).ids, id] : [],
					id + 1,
				),
				replaceVsdChunkData(chunks.bytes, names, encodeVsdNameEntries(next)),
				{
					offset: chunks.below(list).at(-1)!.end,
					remove: 0,
					insert: record,
				},
			);
		} else if (list) throw new VsdError('unsupported-row-list');
		else {
			edit.splice(
				chunks.block,
				...addVsdShapeList(
					chunks,
					header,
					joinBytes([
						vsdList(kind.list, header.list, level - 1, listsRows(kind) ? [0, id] : [], id + 1),
						vsdChunk(NAMES, 0, level, encodeVsdNameEntries(next), namesMarker(kind)),
						record,
					]),
				),
			);
		}
		edit.markUsed(pageId, 0, row);
	}
	const { value } = values;
	const output = edit.apply();
	const text = formula ?? action;
	// Texts with quotation marks are kept in the shape's list of texts as well.
	const quoted = quotedTexts(kind, values);
	if (value === undefined && text === undefined && !quoted.length) return output;
	// Cells that read this one get their new results.
	return editVsdSheets(output, pageId, (sheets) => {
		const address = { section: kind.section, row, cell: action === undefined ? 0 : ACTION_CELL };
		const sheet = sheets.get(shapeId);
		for (const [cell, item] of quoted) {
			storeVsdFormulaText(sheets, sheet, { ...address, cell }, `"${item.replaceAll('"', '""')}"`);
		}
		if (text !== undefined) {
			if (typeof text !== 'string') throw new VsdError('invalid-row-value');
			// No action at all is an empty text.
			storeVsdFormulaText(sheets, sheet, address, text.trim() || '""');
		} else if (typeof value === 'number') {
			applyVsdCellEdits(sheets, shapeId, [{ address, value }]);
		} else settleVsdCells(sheets, [{ sheet, address }]);
	});
}

function deleteRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	kind: RowKind,
	name: string,
): Uint8Array {
	const target = open(ownRows(input, pageId, shapeId, kind), pageId, shapeId, kind);
	const { edit, chunks, list, names, entries } = target;
	const found = findRow(target, name);
	if (!found || !list || !names) throw new VsdError('missing-row');
	const chunk = chunks
		.below(list)
		.find((item) => item.type === kind.record && item.id === found.owner);
	if (!chunk) throw new VsdError('missing-row');
	edit.splice(
		chunks.block,
		...moveVsdReferences(
			chunks,
			shapeId,
			{ covers: (section) => section === kind.section, reason: 'referenced-row' },
			(section, row) => (row === found.name ? undefined : { section, row }),
			new Set([chunk]),
		),
		replaceVsdChunkData(
			chunks.bytes,
			names,
			encodeVsdNameEntries(entries.filter((entry) => entry !== found)),
		),
		...(listsRows(kind)
			? [replaceVsdListIds(chunks.bytes, list, readVsdListIds(chunks.bytes, list).ids.filter((id) => id !== chunk.id))]
			: []),
		removeVsdChunk(chunk),
	);
	return edit.apply();
}

type Edit<T> = (input: Uint8Array, pageId: number, shapeId: number, name: string, changes: T) => Uint8Array;
type Delete = (input: Uint8Array, pageId: number, shapeId: number, name: string) => Uint8Array;

export const setVsdUserRow: Edit<VsdUserChanges> = (input, page, shape, name, changes) =>
	setRow(input, page, shape, USER, name, changes);
export const setVsdProperty: Edit<VsdPropertyChanges> = (input, page, shape, name, changes) =>
	setRow(input, page, shape, PROPERTY, name, changes);
export const setVsdAction: Edit<VsdActionChanges> = (input, page, shape, name, changes) =>
	setRow(input, page, shape, ACTION, name, changes);
export const setVsdHyperlink: Edit<VsdHyperlinkChanges> = (input, page, shape, name, changes) =>
	setRow(input, page, shape, HYPERLINK, name, changes);
export const deleteVsdHyperlink: Delete = (input, page, shape, name) =>
	deleteRow(input, page, shape, HYPERLINK, name);
export const deleteVsdUserRow: Delete = (input, page, shape, name) =>
	deleteRow(input, page, shape, USER, name);
export const deleteVsdProperty: Delete = (input, page, shape, name) =>
	deleteRow(input, page, shape, PROPERTY, name);
export const deleteVsdAction: Delete = (input, page, shape, name) =>
	deleteRow(input, page, shape, ACTION, name);

function finite(...values: readonly unknown[]): void {
	if (!values.every((value) => typeof value === 'number' && Number.isFinite(value))) {
		throw new VsdError('invalid-connection-point');
	}
}

/** Add a connection point, which follows the size of the shape. */
export function addVsdConnectionPoint(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	point: { readonly x: number; readonly y: number },
): { bytes: Uint8Array; id: number } {
	const { x, y } = point;
	finite(x, y);
	const { edit, chunks, header, list } = open(input, pageId, shapeId, POINTS);
	const shape = chunks.page.shapes.find((item) => item.id === shapeId)!;
	const own = chunks.own(header);
	const transform = own.find((chunk) => chunk.type === 0x9b);
	if (!transform || !shape.transform) throw new VsdError('missing-explicit-transform');
	// An instance that takes its points from the master has no list to add to.
	if (!list && inheritsPoints(input, pageId, shapeId)) throw new VsdError('inherited-connection-points');
	const ids = list ? readVsdListIds(chunks.bytes, list).ids : [];
	if (ids.length >= MAX_ROWS) throw new VsdError('row-budget');
	const row = ids.length;
	const { width, height } = shape.transform;
	const shares = [width ? x / width : undefined, height ? y / height : undefined];
	const id = list?.list ?? 0;
	const inch = Uint8Array.of(0x40);
	const data = joinBytes([
		...[x, y, 0, 0].flatMap((value) => [inch, f64(value)]),
		Uint8Array.of(0, 0),
		u32(INHERITED_TEXT),
		Uint8Array.of(0, 0),
		Uint8Array.of(1, 0x3c | (shares[0] === undefined ? 1 : 0) | (shares[1] === undefined ? 2 : 0), 0, 0),
		...shares.flatMap((share, cell) =>
			share === undefined
				? []
				: [vsdFormula(cell, code.cell(cell + 2), code.number(share), code.multiply)],
		),
	]);
	const readers = new Map(
		shares.flatMap((share, cell) =>
			share === undefined
				? []
				: [[cell + 2, [{ sheet: shapeId, section: POINTS.section, row, cell }]] as const],
		),
	);
	const level = header.level + 2;
	const record = newVsdRecord(POINTS.record, id, data, level);
	edit.splice(
		chunks.block,
		replaceVsdChunkData(
			chunks.bytes,
			transform,
			changeVsdRecordLinks(0x9b, vsdChunkData(chunks.bytes, transform), { add: readers }),
		),
	);
	if (list) {
		edit.splice(
			chunks.block,
			replaceVsdListIds(chunks.bytes, list, [...ids, id], id + 1),
			{ offset: chunks.below(list).at(-1)?.end ?? list.end, remove: 0, insert: record },
		);
	} else {
		edit.splice(
			chunks.block,
			...addVsdShapeList(
				chunks,
				header,
				joinBytes([vsdList(POINTS.list, header.list, level - 1, [0]), record]),
			),
		);
	}
	return { bytes: edit.apply(), id: row };
}

function inheritsPoints(input: Uint8Array, pageId: number, shapeId: number): boolean {
	let found = false;
	editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		found = !sheet.first(POINTS.list) && !!sheet.master?.first(POINTS.list);
	});
	return found;
}

/** Move a connection point; ends that are glued to it move along. */
export function editVsdConnectionPoint(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
	point: { readonly x?: number; readonly y?: number },
): Uint8Array {
	const values = [point.x, point.y];
	finite(...values.filter((value) => value !== undefined));
	return editVsdSheets(input, pageId, (sheets) => {
		const sheet = sheets.get(shapeId);
		const list = sheet.first(POINTS.list);
		const count = list ? readVsdListIds(sheet.block.bytes, list).ids.length : 0;
		if (!Number.isInteger(index) || index < 0 || index >= count) {
			throw new VsdError('missing-connection-point');
		}
		const edits = values.flatMap((value, cell) => {
			const address = { section: POINTS.section, row: index, cell };
			return value === undefined || sheet.read(address) === value ? [] : [{ address, value }];
		});
		applyVsdCellEdits(sheets, shapeId, edits);
	});
}

/** Delete a connection point that nothing is glued to. */
export function deleteVsdConnectionPoint(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	index: number,
): Uint8Array {
	const { edit, chunks, list } = open(input, pageId, shapeId, POINTS);
	const ids = list ? readVsdListIds(chunks.bytes, list).ids : [];
	const chunk = list && chunks.below(list).find((item) => item.id === ids[index]);
	if (!list || !chunk || ids[index] === undefined) throw new VsdError('missing-connection-point');
	edit.splice(
		chunks.block,
		...moveVsdReferences(
			chunks,
			shapeId,
			{ covers: (section) => section === POINTS.section, reason: 'referenced-connection-point' },
			(section, row) =>
				row === index ? undefined : { section, row: row > index ? row - 1 : row },
			new Set([chunk]),
		),
		replaceVsdListIds(chunks.bytes, list, ids.filter((_, i) => i !== index)),
		removeVsdChunk(chunk),
	);
	return edit.apply();
}
