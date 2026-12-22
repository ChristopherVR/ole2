/** User cells, shape data, actions and connection points: the rows that a shape can hold. */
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
import { applyVsdCellEdits, editVsdSheets, newVsdRecord } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';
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

/** A number is in inches, radians or whatever unit its cell has. */
export type VsdRowValue = number | string | boolean;

export interface VsdUserRow {
	readonly name: string;
	/** Current result; absent for kinds of values that are not text, numbers or true and false. */
	readonly value?: VsdRowValue;
	readonly prompt: string;
}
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
	readonly menu: string;
	readonly prompt: string;
}
export type VsdActionChanges = Partial<Omit<VsdActionRow, 'name'>>;

export interface VsdConnectionPoint {
	/** Place in the shape, from its lower left corner. */
	readonly x: number;
	readonly y: number;
	readonly directionX: number;
	readonly directionY: number;
}

/** Cells of text fields. */
const TEXTS: Readonly<Record<string, number>> = { prompt: 1, label: 2, format: 3, sortKey: 4 };
const ACTION_TEXTS: Readonly<Record<string, number>> = { menu: 0, prompt: 1 };
const TYPE_BYTE = 25;
const TYPE_CELL = 5;
/** Both switches of shape data share a byte. */
const SWITCH_BYTE = 27;
const SWITCHES: Readonly<Record<string, readonly [bit: number, cell: number]>> = {
	invisible: [1, 6],
	ask: [2, 7],
};

interface NamedRow {
	readonly entry: VsdNameEntry;
	readonly chunk: VsdChunk;
	readonly data: Uint8Array;
	/** Record of the same row in the master, for what this one inherits. */
	readonly master?: Uint8Array;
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
	const inherited = master?.first(kind.list) ? master.children(master.first(kind.list)!) : [];
	return readVsdNameEntries(vsdChunkData(bytes, names)).flatMap((entry): NamedRow[] => {
		const same = ({ type, id }: VsdChunk): boolean => type === kind.record && id === entry.owner;
		const chunk = chunks.find(same);
		if (!chunk) return [];
		const source = inherited.find(same);
		return [
			{
				entry,
				chunk,
				data: vsdChunkData(bytes, chunk),
				...(source ? { master: vsdChunkData(master!.block.bytes, source) } : {}),
			},
		];
	});
}

function textOf(kind: RowKind, row: NamedRow, cell: number): string {
	return (
		firstVsdString(kind.record, row.data, cell) ??
		(row.master ? firstVsdString(kind.record, row.master, cell) : undefined) ??
		''
	);
}

/** Result of the value cell. */
function valueOf(kind: RowKind, row: NamedRow): VsdRowValue | undefined {
	const { data } = row;
	if (data.length < 9) throw new VsdError('cell-bounds');
	const unit = data[0]!;
	if (unit === 0xe8) return textOf(kind, row, 0);
	if (unit === 0x61) return data[1] !== 0;
	if (unit >= 0x20 && unit < 0x60) {
		const value = dataView(data).getFloat64(1, true);
		return Number.isFinite(value) ? value : undefined;
	}
	return undefined;
}

function rowName(formats: VsdFormats, { name }: VsdNameEntry): string {
	return formats.string(name) ?? `Row_${name}`;
}

export function readVsdUserRows(sheet: VsdSheet, formats: VsdFormats): readonly VsdUserRow[] {
	return Object.freeze(
		namedRows(sheet, USER).map((row) => {
			const value = valueOf(USER, row);
			return Object.freeze({
				name: rowName(formats, row.entry),
				...(value === undefined ? {} : { value }),
				prompt: textOf(USER, row, 1),
			});
		}),
	);
}

export function readVsdProperties(sheet: VsdSheet, formats: VsdFormats): readonly VsdPropertyRow[] {
	return Object.freeze(
		namedRows(sheet, PROPERTY).map((row) => {
			const value = valueOf(PROPERTY, row);
			if (row.data.length < 31) throw new VsdError('cell-bounds');
			return Object.freeze({
				name: rowName(formats, row.entry),
				label: textOf(PROPERTY, row, 2),
				...(value === undefined ? {} : { value }),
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

export function readVsdActions(sheet: VsdSheet, formats: VsdFormats): readonly VsdActionRow[] {
	return Object.freeze(
		namedRows(sheet, ACTION).map((row) =>
			Object.freeze({
				name: rowName(formats, row.entry),
				menu: textOf(ACTION, row, 0),
				prompt: textOf(ACTION, row, 1),
			}),
		),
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
	const names = kind === ACTION ? ACTION_TEXTS : TEXTS;
	let next = data;
	let switches = kind === PROPERTY ? data[SWITCH_BYTE]! : 0;
	for (const [name, value] of Object.entries(changes)) {
		if (value === undefined) continue;
		if (name === 'value' && kind !== ACTION) {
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
			texts.set(names[name]!, checkText(value));
		} else if (name === 'type' && kind === PROPERTY) {
			const type = PROPERTY_TYPES.indexOf(value as (typeof PROPERTY_TYPES)[number]);
			if (type < 0) throw new VsdError('invalid-row-value');
			constants.push([TYPE_CELL, TYPE_BYTE, Uint8Array.of(type, 0)]);
		} else if (Object.hasOwn(SWITCHES, name) && kind === PROPERTY) {
			if (typeof value !== 'boolean') throw new VsdError('invalid-row-value');
			const [bit, cell] = SWITCHES[name]!;
			switches = value ? switches | bit : switches & ~bit;
			constants.push([cell, SWITCH_BYTE, Uint8Array.of(switches)]);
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
	if (!shape) throw new VsdError('missing-shape');
	const chunks = new VsdPageChunks(page);
	const header = chunks.header(shape);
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

function rowChunk(type: number, id: number, level: number, data: Uint8Array): Uint8Array {
	const record = newVsdRecord(type, id, data, level);
	record[18] = 0x50;
	return record;
}

/** A master's row as a row of the instance itself. */
function ownRow(kind: RowKind, data: Uint8Array): Uint8Array {
	const links = readVsdRecordLinks(kind.record, data)!;
	if (links.formulas.some(({ sheets }) => sheets.length)) throw new VsdError('unsupported-inherited-row');
	const next = changeVsdRecordLinks(kind.record, data, { dependents: () => [] });
	const cells = readVsdRecordCells(kind.record, next);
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

/** Give an instance its own complete list of rows, which is how Visio stores a changed one. */
function ownRows(input: Uint8Array, pageId: number, shapeId: number, kind: RowKind): Uint8Array {
	let source: { rows: NamedRow[]; next: number } | undefined;
	editVsdSheets(input, pageId, (sheets) => {
		const { master } = sheets.get(shapeId);
		const list = master?.first(kind.list);
		if (master && list) source = { rows: namedRows(master, kind), next: list.list };
	});
	if (!source?.rows.length) return input;
	const { edit, chunks, header, list } = open(input, pageId, shapeId, kind);
	const { rows, next } = source;
	if (list) {
		// Rows that so far only repeat the master.
		const splices: VsdSplice[] = [];
		const { flag } = readVsdRecordCells(kind.record, rows[0]!.data).layout;
		for (const chunk of chunks.below(list).filter((item) => item.type === kind.record)) {
			const data = vsdChunkData(chunks.bytes, chunk);
			const row = rows.find((item) => item.chunk.id === chunk.id);
			if (!row || data[flag]) continue;
			splices.push(replaceVsdChunkData(chunks.bytes, chunk, ownRow(kind, row.data)));
		}
		if (!splices.length) return input;
		splices.push({ offset: list.start + 8, remove: 1, insert: Uint8Array.of(1) });
		edit.splice(chunks.block, ...splices);
		return edit.apply();
	}
	const level = header.level + 1;
	const insert = vsdList(kind.list, header.list, level, [], next);
	insert[insert.length - 4 - 24] = 1;
	edit.splice(
		chunks.block,
		...addVsdShapeList(
			chunks,
			header,
			joinBytes([
				insert,
				vsdChunk(NAMES, 0, level + 1, encodeVsdNameEntries(rows.map(({ entry }) => entry))),
				...rows.map(({ chunk, data }) =>
					rowChunk(kind.record, chunk.id, level + 1, ownRow(kind, data)),
				),
			]),
		),
	);
	for (const { entry } of rows) edit.markUsed(pageId, 0, entry.name);
	return edit.apply();
}

/** Give an instance its own copy of the named rows in a section; the same bytes if it has one. */
export function ownVsdRows(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	section: number,
): Uint8Array {
	const kind = [USER, PROPERTY, ACTION].find((item) => item.section === section);
	return kind ? ownRows(input, pageId, shapeId, kind) : input;
}

function findRow({ edit, entries }: OwnRows, name: string): VsdNameEntry | undefined {
	const lower = String(name).toLowerCase();
	return entries.find((entry) => edit.string(entry.name)?.toLowerCase() === lower);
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
	const values: Record<string, unknown> = { ...changes };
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
		if (values.value !== undefined && typeof values.value !== 'number') {
			// Formulas that read the row would need its new text.
			const links = readVsdRecordLinks(kind.record, data)!;
			if (links.dependents.get(0)?.length) throw new VsdError('unsupported-dependent-cell');
		}
		const next = applyChanges(kind, data, values);
		if (next === data) return input;
		edit.splice(chunks.block, replaceVsdChunkData(chunks.bytes, chunk, next));
		row = found.name;
	} else {
		if (kind === ACTION) throw new VsdError('missing-row');
		if (typeof name !== 'string' || !/^\p{L}[\p{L}\p{N}_.]{0,254}$/u.test(name) || /\p{Surrogate}/u.test(name)) {
			throw new VsdError('invalid-name');
		}
		if (entries.length >= MAX_ROWS) throw new VsdError('row-budget');
		const data = applyChanges(kind, emptyRow(kind), values);
		const level = header.level + 2;
		// Rows of one name in several shapes share the stored text.
		row = edit.findString(name) ?? edit.addString(name);
		const id = list?.list ?? 1;
		const next = [...entries, { name: row, universal: row, owner: id, flag: 0 }];
		const record = rowChunk(kind.record, id, level, data);
		if (list && names) {
			edit.splice(
				chunks.block,
				replaceVsdListIds(chunks.bytes, list, [], id + 1),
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
						vsdList(kind.list, header.list, level - 1, [], id + 1),
						vsdChunk(NAMES, 0, level, encodeVsdNameEntries(next)),
						record,
					]),
				),
			);
		}
		edit.markUsed(pageId, 0, row);
	}
	const { value } = values;
	const output = edit.apply();
	if (typeof value !== 'number') return output;
	// Cells that read this one get their new results.
	return editVsdSheets(output, pageId, (sheets) =>
		applyVsdCellEdits(sheets, shapeId, [
			{ address: { section: kind.section, row, cell: 0 }, value },
		]),
	);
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
