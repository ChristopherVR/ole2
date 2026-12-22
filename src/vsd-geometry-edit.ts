/** Adds and removes geometry rows and sections of a binary Visio v11 shape.
 *
 * A section is a list of row records. Formulas and dependent lists name rows by section and
 * position, so every reference to a row behind the change moves along with it. */
import { isLocalVsdCell, readVsdRecordCells, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import {
	dataView,
	readVsdListIds,
	removeVsdChunk,
	replaceVsdChunkData,
	replaceVsdListIds,
	VSD_CHUNK_HEADER,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { VsdEdit } from './vsd-edit.js';
import type { VsdNurbsPoint, VsdCurvePoint } from './vsd-geometry.js';
import {
	readVsdFormula,
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_LAST_GEOMETRY_SECTION,
	type VsdCellAddress,
} from './vsd-formula.js';
import { VsdError, type VsdGeometryRow } from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	f64,
	joinBytes,
	readVsdRecordLinks,
	u32,
	vsdCellBlock,
	vsdChunk,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
} from './vsd-records.js';
import { editVsdSheets, newVsdRecord } from './vsd-shape-edit.js';
import { VsdInheritedRecordError, type VsdSheet } from './vsd-sheet.js';
import { linkedVsdRecords, VsdPageChunks } from './vsd-structure.js';

const GEOMETRY = 0x6c;
const FLAGS = 0x89;
const SHAPE_DATA = 0x2c;
const POINT_DATA = 0xd1;
const POLYLINE = 0xc1;
const NURBS = 0xc3;
const LIST_COUNT = 8;
const MAX_ROWS = 10_000;
const MAX_POINTS = 100_000;
/** Mask of a flags row whose cells are all set. */
const ALL_FLAGS = 0x2f;
const NO_FILL = 1;
const NO_LINE = 2;
const NO_SHOW = 4;

type WithoutId<T> = T extends unknown ? Omit<T, 'id'> : never;
/** A geometry row as it is read, without its id. */
export type VsdNewGeometryRow = WithoutId<VsdGeometryRow>;

export interface VsdGeometryFlags {
	readonly noFill?: boolean;
	readonly noLine?: boolean;
	readonly noShow?: boolean;
}

/** Record type and the names of its coordinates, which alternate between x and y. */
const ROWS: Readonly<Record<string, readonly [type: number, ...names: string[]]>> = {
	moveTo: [0x8a, 'x', 'y'],
	lineTo: [0x8b, 'x', 'y'],
	arcTo: [0x8c, 'x', 'y'],
	infiniteLine: [0x8d, 'x', 'y', 'secondX', 'secondY'],
	ellipse: [0x8f, 'centerX', 'centerY', 'leftX', 'leftY', 'topX', 'topY'],
	ellipticalArcTo: [0x90, 'x', 'y', 'controlX', 'controlY'],
	splineStart: [0xa5, 'x', 'y'],
	splineKnot: [0xa6, 'x', 'y'],
	polylineTo: [POLYLINE, 'x', 'y'],
	nurbsTo: [NURBS, 'x', 'y'],
};
/** Rows that are a whole path of their own. */
const CLOSED_ROWS = new Set(['ellipse', 'infiniteLine']);

function finite(...values: readonly unknown[]): number[] {
	if (!values.every((value) => typeof value === 'number' && Number.isFinite(value))) {
		throw new VsdError('invalid-geometry');
	}
	return values as number[];
}

const tagged = (unit: number, value: number): Uint8Array =>
	joinBytes([Uint8Array.of(unit), f64(value)]);

function u16(value: unknown): Uint8Array {
	if (!Number.isInteger(value) || (value as number) < 1 || (value as number) > 25) {
		throw new VsdError('invalid-geometry');
	}
	return Uint8Array.of(value as number, 0);
}

/** Point list behind the header of its record; the row's formula repeats the same bytes. */
function pointList(row: Extract<VsdNewGeometryRow, { kind: 'polylineTo' | 'nurbsTo' }>): Uint8Array {
	const { relativeX = true, relativeY = true } = row;
	const points = [...row.points];
	if (!points.length || points.length > MAX_POINTS) throw new VsdError('invalid-geometry');
	const flags = Uint8Array.of(relativeX ? 0 : 1, relativeY ? 0 : 1);
	if (row.kind === 'polylineTo') {
		const values = points.map(({ x, y }) => f64(...finite(x, y)));
		return joinBytes([flags, u32(points.length), ...values]);
	}
	const values = (points as readonly VsdNurbsPoint[]).map(({ x, y, knot, weight }) =>
		f64(...finite(x, y, knot, weight)),
	);
	const [lastKnot] = finite(row.lastKnot) as [number];
	return joinBytes([f64(lastKnot), u16(row.degree), flags, u32(points.length), ...values]);
}

/** Shape data starts with its kind and a class id. */
function pointData(kind: 'polylineTo' | 'nurbsTo', list: Uint8Array): Uint8Array {
	const head = new Uint8Array(16);
	head.set([kind === 'polylineTo' ? 0x80 : 0x82, 1, 0xd0]);
	head.set([0xc0, 0, 0, 0, 0, 0, 0, 0x46], 8);
	return joinBytes([head, list]);
}

interface PointReference {
	readonly record: number;
	readonly bytes: Uint8Array;
}

/** Data of a new row. Coordinates are stored as shares of the shape's size, as when a shape is
 * drawn, so the path follows a later resize. */
function rowData(
	row: VsdNewGeometryRow,
	size: VsdCurvePoint,
	points?: PointReference,
): Uint8Array {
	const place = Object.hasOwn(ROWS, row.kind) ? ROWS[row.kind] : undefined;
	if (!place) throw new VsdError('invalid-geometry');
	const [type, ...names] = place;
	const values = finite(...names.map((name) => (row as Record<string, unknown>)[name]));
	const parts = values.map((value) => tagged(0x40, value));
	const formulas: Uint8Array[] = [];
	let mask = 0;
	values.forEach((value, cell) => {
		const length = cell & 1 ? size.y : size.x;
		const share = value / length;
		if (!Number.isFinite(share)) mask |= 1 << cell;
		else formulas.push(vsdFormula(cell, code.cell(cell & 1 ? 3 : 2), code.number(share), code.multiply));
	});
	const constant = (cell: number, bytes: Uint8Array): void => {
		parts.push(bytes);
		mask |= 1 << cell;
	};
	if (row.kind === 'arcTo') constant(2, tagged(0x40, finite(row.bow)[0]!));
	else if (row.kind === 'ellipticalArcTo') {
		const [angle, ratio] = finite(row.axisAngle, row.axisRatio) as [number, number];
		if (ratio <= 0) throw new VsdError('invalid-geometry');
		constant(4, tagged(0x50, angle));
		constant(5, tagged(0x20, ratio));
	} else if (row.kind === 'splineStart') {
		finite(row.secondKnot, row.firstKnot, row.lastKnot).forEach((knot, i) => constant(2 + i, f64(knot)));
		constant(5, u16(row.degree));
	} else if (row.kind === 'splineKnot') constant(2, f64(...finite(row.knot)));
	else if (row.kind === 'polylineTo' || row.kind === 'nurbsTo') {
		if (row.kind === 'nurbsTo') {
			finite(row.knot, row.weight, row.firstKnot, row.firstWeight).forEach((value, i) =>
				constant(2 + i, f64(value)),
			);
		}
		const token = row.kind === 'polylineTo' ? 0x8b : 0x8a;
		const { record, bytes } = points!;
		parts.push(Uint8Array.of(0xe9, token, 2, 0, 0), u32(record));
		formulas.push(vsdFormula(row.kind === 'polylineTo' ? 2 : 6, Uint8Array.of(token), bytes));
	}
	return joinBytes([...parts, Uint8Array.of(1, mask), ...formulas]);
}

/** Where a referenced geometry row goes: a new address, or undefined once it is gone. */
type MoveRow = (section: number, row: number) => { section: number; row: number } | undefined;

/** Point every reference to a shape's geometry rows at their new places. */
export function moveVsdReferences(
	chunks: VsdPageChunks,
	shapeId: number,
	{ covers, reason }: { covers: (section: number) => boolean; reason: string },
	move: MoveRow,
	gone: ReadonlySet<VsdChunk>,
): VsdSplice[] {
	const splices: VsdSplice[] = [];
	for (const { chunk, data, owner } of linkedVsdRecords(chunks)) {
		if (gone.has(chunk)) continue;
		let changed = false;
		const next = changeVsdRecordLinks(chunk.type, data, {
			formula: ({ bytes }) => {
				const copy = new Uint8Array(bytes);
				for (const token of readVsdFormula(bytes)!) {
					if (token.kind !== 'reference' || token.rowAt === undefined) continue;
					if ((token.address.sheet ?? owner.id) !== shapeId || !covers(token.address.section)) continue;
					const { section, row } = token.address;
					const target = move(section, row);
					// Visio would leave a reference error behind.
					if (!target) throw new VsdError(reason);
					if (target.section === section && target.row === row) continue;
					dataView(copy).setUint32(token.rowAt, target.row, true);
					copy[token.rowAt + 4] = target.section;
					changed = true;
				}
				return copy;
			},
			dependents: (_, entries) =>
				entries.flatMap((entry) => {
					if (entry.sheet !== shapeId || !covers(entry.section)) return [entry];
					const target = move(entry.section, entry.row);
					if (target?.section !== entry.section || target.row !== entry.row) changed = true;
					return target ? [{ ...entry, ...target }] : [];
				}),
		});
		if (changed) splices.push(replaceVsdChunkData(chunks.bytes, chunk, next));
	}
	return splices;
}

const GEOMETRY_ROWS = {
	covers: (section: number): boolean =>
		section >= VSD_FIRST_GEOMETRY_SECTION && section <= VSD_LAST_GEOMETRY_SECTION,
	reason: 'referenced-geometry-row',
};

interface Target {
	readonly edit: VsdEdit;
	readonly chunks: VsdPageChunks;
	readonly header: VsdChunk;
	/** Chunks of the shape itself, without those of shapes inside it. */
	readonly own: readonly VsdChunk[];
	/** Geometry lists in the order in which formulas count them. */
	readonly lists: readonly VsdChunk[];
	readonly size: VsdCurvePoint;
}

/** An instance inherits by position, which a new or missing row would shift. Give every geometry
 * cell the formula or value that it has now. */
function ownGeometry(sheet: VsdSheet, master: VsdSheet): VsdSplice[] {
	const { bytes } = sheet.block;
	const splices: VsdSplice[] = [];
	const masterLists = master.geometryLists();
	sheet.geometryLists().forEach((list, index) => {
		const masterList = masterLists[index];
		if (!masterList) return;
		const masterIds = readVsdListIds(master.block.bytes, masterList).ids;
		readVsdListIds(bytes, list).ids.forEach((id, position) => {
			const row = sheet.children(list).find((chunk) => chunk.id === id);
			const source = master
				.children(masterList)
				.find((chunk) => chunk.id === masterIds[position] && chunk.type === row?.type);
			if (!row || !source) return;
			const data = vsdChunkData(bytes, row);
			if (row.type === FLAGS) {
				if (data.length === 3 && data[2] !== ALL_FLAGS) {
					splices.push(replaceVsdChunkData(bytes, row, Uint8Array.of(data[0]!, 1, ALL_FLAGS)));
				}
				return;
			}
			if (!vsdCellLayout(row.type)) return;
			const next = ownRow(sheet.shape.id, row.type, data, master, source);
			if (next) splices.push(replaceVsdChunkData(bytes, row, next));
		});
	});
	return splices;
}

function ownRow(
	shapeId: number,
	type: number,
	data: Uint8Array,
	master: VsdSheet,
	source: VsdChunk,
): Uint8Array | undefined {
	const cells = readVsdRecordCells(type, data);
	const own = readVsdRecordLinks(type, data)!;
	const links = readVsdRecordLinks(type, vsdChunkData(master.block.bytes, source))!;
	const formulas: Uint8Array[] = [];
	const locals: number[] = [];
	cells.layout.cells.forEach((_, cell) => {
		if (isLocalVsdCell(cells, cell) || own.formulas.some((item) => item.cell === cell)) return;
		const formula = links.formulas.find((item) => item.cell === cell);
		if (formula) formulas.push(vsdCellBlock(2, cell, formula.bytes));
		else locals.push(cell);
	});
	if (!formulas.length && !locals.length) return undefined;
	const add = new Map(
		[...links.dependents].flatMap(([cell, entries]) => {
			const readers = entries
				.filter(({ sheet }) => sheet === master.shape.id)
				.map((entry) => ({ ...entry, sheet: shapeId }));
			return readers.length && !own.dependents.has(cell) ? [[cell, readers] as const] : [];
		}),
	);
	const next = joinBytes([changeVsdRecordLinks(type, data, { add }), ...formulas]);
	next[cells.layout.flag] = 1;
	for (const cell of locals) next[cells.layout.flag + 1 + (cell >>> 3)]! |= 1 << (cell & 7);
	return next;
}

/** Open a shape for a geometry change. One that shows its master's geometry gets its own copy. */
function openShape(input: Uint8Array, pageId: number, shapeId: number): Target {
	let size = { x: 0, y: 0 };
	const copied = editVsdSheets(input, pageId, (sheets) => {
		const sheet: VsdSheet = sheets.get(shapeId);
		// Visio attaches such a connector to the outline.
		if (sheet.hasGluedConnector()) throw new VsdError('glued-connector');
		if (!sheet.geometryLists().length && sheet.master?.geometryLists().length) {
			throw new VsdInheritedRecordError(sheet, {
				section: VSD_FIRST_GEOMETRY_SECTION,
				row: 0,
				cell: 0,
			});
		}
		if (sheet.master?.geometryLists().length) {
			sheets.blockEdits.set(sheet.block, ownGeometry(sheet, sheet.master));
		}
		const transform = sheet.shape.transform ?? sheet.master?.shape.transform;
		size = { x: transform?.width ?? 0, y: transform?.height ?? 0 };
	});
	const edit = new VsdEdit(copied);
	const page = edit.page(pageId);
	const chunks = new VsdPageChunks(page);
	const shape = page.shapes.find(({ id }) => id === shapeId)!;
	const header = chunks.header(shape);
	const own = chunks.own(header);
	const byId = new Map(own.filter(({ type }) => type === GEOMETRY).map((list) => [list.id, list]));
	const lists = readVsdListIds(chunks.bytes, header).ids.map((id) => byId.get(id));
	if (lists.length !== byId.size || lists.some((list) => !list)) {
		throw new VsdError('geometry-section-order');
	}
	return { edit, chunks, header, own, lists: lists as VsdChunk[], size };
}

/** Callers count sections in stored order. */
function sectionAt({ own, lists }: Target, index: number): { list: VsdChunk; section: number } {
	const list = own.filter(({ type }) => type === GEOMETRY)[index];
	if (!list) throw new VsdError('missing-geometry-section');
	return { list, section: VSD_FIRST_GEOMETRY_SECTION + lists.indexOf(list) };
}

/** Where new point lists go, and the changes that make room for them. */
function pointStore(target: Target, nextId: number) {
	const { chunks, own, header } = target;
	const stored = own.find(({ type }) => type === SHAPE_DATA);
	let next = stored?.list ?? 0;
	const added: Uint8Array[] = [];
	return {
		add(kind: 'polylineTo' | 'nurbsTo', bytes: Uint8Array): PointReference {
			const level = (stored?.level ?? header.level + 1) + 1;
			added.push(vsdChunk(POINT_DATA, next, level, pointData(kind, bytes)));
			return { record: next++, bytes };
		},
		/** Whether the shape gets its first list, which takes `nextId`. */
		get created(): boolean {
			return !stored && added.length > 0;
		},
		splices(): VsdSplice[] {
			if (!added.length) return [];
			if (stored) {
				const end = chunks.below(stored).at(-1)?.end ?? stored.end;
				return [
					replaceVsdListIds(chunks.bytes, stored, readVsdListIds(chunks.bytes, stored).ids, next),
					{ offset: end, remove: 0, insert: joinBytes(added) },
				];
			}
			const head = vsdList(SHAPE_DATA, nextId, header.level + 1, [], next, 0x50, new Uint8Array(20));
			const end = own.at(-1)?.end ?? header.end;
			return [{ offset: end, remove: 0, insert: joinBytes([head, ...added]) }];
		},
	};
}

type PointStore = ReturnType<typeof pointStore>;

function newRow(row: VsdNewGeometryRow, id: number, level: number, size: VsdCurvePoint, store: PointStore): Uint8Array {
	const points =
		row.kind === 'polylineTo' || row.kind === 'nurbsTo'
			? store.add(row.kind, pointList(row))
			: undefined;
	const data = rowData(row, size, points);
	return newVsdRecord(ROWS[row.kind]![0], id, data, level);
}

/** A path starts with a move and cannot hold rows that are a path of their own. */
function validatePath(kinds: readonly string[]): void {
	const [first] = kinds;
	if (kinds.length > MAX_ROWS) throw new VsdError('geometry-row-budget');
	const alone = first !== undefined && CLOSED_ROWS.has(first);
	const valid = kinds.every((kind, i) => {
		if (!Object.hasOwn(ROWS, kind)) return false;
		if (alone) return CLOSED_ROWS.has(kind);
		if (!i) return kind === 'moveTo';
		if (kind === 'splineKnot') return ['splineStart', 'splineKnot'].includes(kinds[i - 1]!);
		return !CLOSED_ROWS.has(kind);
	});
	if (!first || !valid) throw new VsdError('invalid-geometry-path');
}

const KIND_BY_TYPE = new Map(Object.entries(ROWS).map(([kind, [type]]) => [type, kind]));

/** Kinds of a section's rows in order, without its flags row. */
function rowKinds(rows: readonly VsdChunk[], ids: readonly number[]): string[] {
	return ids.flatMap((id) => {
		const row = rows.find((chunk) => chunk.id === id);
		if (!row) throw new VsdError('missing-geometry-row');
		return row.type === FLAGS ? [] : [KIND_BY_TYPE.get(row.type) ?? 'unknown'];
	});
}

/** Insert a row in front of position `index` of a section's rows, or at the end. */
export function addVsdGeometryRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
	row: VsdNewGeometryRow,
	index?: number,
): { bytes: Uint8Array; id: number } {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit, header } = target;
	const { list, section } = sectionAt(target, sectionIndex);
	const { ids } = readVsdListIds(chunks.bytes, list);
	const rows = chunks.below(list);
	const kinds = rowKinds(rows, ids);
	const flags = ids.length - kinds.length;
	const at = index ?? kinds.length;
	if (flags !== 1 || !Number.isInteger(at) || at < 0 || at > kinds.length) {
		throw new VsdError('missing-geometry-row');
	}
	kinds.splice(at, 0, row.kind);
	validatePath(kinds);
	const position = at + flags;
	const id = list.list;
	const store = pointStore(target, header.list);
	const chunk = newRow(row, id, list.level + 1, target.size, store);
	const following = rows.find((item) => item.id === ids[position]);
	const offset = following?.offset ?? rows.at(-1)?.end ?? list.end;
	const splices = moveVsdReferences(
		chunks,
		shapeId,
		GEOMETRY_ROWS,
		(s, r) => ({ section: s, row: s === section && r >= position ? r + 1 : r }),
		new Set(),
	);
	splices.push(
		replaceVsdListIds(chunks.bytes, list, [...ids.slice(0, position), id, ...ids.slice(position)], id + 1),
		{ offset, remove: 0, insert: chunk },
		...store.splices(),
	);
	if (store.created) {
		const { ids: sections } = readVsdListIds(chunks.bytes, header);
		splices.push(replaceVsdListIds(chunks.bytes, header, sections, header.list + 1));
	}
	edit.splice(chunks.block, ...splices);
	return { bytes: edit.apply(), id };
}

/** Points of a removed row; nothing else refers to them. */
function pointChunks({ chunks, own }: Target, rows: readonly VsdChunk[]): VsdChunk[] {
	const stored = own.find(({ type }) => type === SHAPE_DATA);
	if (!stored) return [];
	const ids = rows.flatMap((row) => {
		if (row.type !== POLYLINE && row.type !== NURBS) return [];
		const at = row.start + (row.type === POLYLINE ? 23 : 55);
		return [dataView(chunks.bytes).getUint32(at, true)];
	});
	return chunks.below(stored).filter((chunk) => ids.includes(chunk.id));
}

/** Delete one row of a section. */
export function deleteVsdGeometryRow(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
	rowId: number,
): Uint8Array {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit } = target;
	const { list, section } = sectionAt(target, sectionIndex);
	const { ids } = readVsdListIds(chunks.bytes, list);
	const rows = chunks.below(list);
	const position = ids.indexOf(rowId);
	const row = rows.find((chunk) => chunk.id === rowId);
	if (position < 0 || !row || row.type === FLAGS) throw new VsdError('missing-geometry-row');
	const rest = ids.filter((id) => id !== rowId);
	validatePath(rowKinds(rows, rest));
	const removed = [row, ...pointChunks(target, [row])];
	edit.splice(
		chunks.block,
		...moveVsdReferences(
			chunks,
			shapeId,
			GEOMETRY_ROWS,
			(s, r) => {
				if (s === section && r === position) return undefined;
				return { section: s, row: s === section && r > position ? r - 1 : r };
			},
			new Set(removed),
		),
		replaceVsdListIds(chunks.bytes, list, rest),
		...removed.map(removeVsdChunk),
	);
	return edit.apply();
}

function flagsData({ noFill, noLine, noShow }: VsdGeometryFlags): Uint8Array {
	const flags = (noFill ? NO_FILL : 0) | (noLine ? NO_LINE : 0) | (noShow ? NO_SHOW : 0);
	return Uint8Array.of(flags, 1, ALL_FLAGS);
}

/** The header of a shape with other geometry lists; it also counts all of its lists. */
/** Put a new list of rows, whose id is the header's next one, behind a shape's other content. */
export function addVsdShapeList(
	chunks: VsdPageChunks,
	header: VsdChunk,
	insert: Uint8Array,
): VsdSplice[] {
	const { ids } = readVsdListIds(chunks.bytes, header);
	return [
		shapeHeader({ chunks, header }, ids, header.list + 1, 1),
		{ offset: chunks.own(header).at(-1)?.end ?? header.end, remove: 0, insert },
	];
}

function shapeHeader(
	{ chunks, header }: { readonly chunks: { readonly bytes: Uint8Array }; readonly header: VsdChunk },
	ids: readonly number[],
	next: number,
	added: number,
): VsdSplice {
	const splice = replaceVsdListIds(chunks.bytes, header, ids, next);
	const insert = new Uint8Array(splice.insert);
	const at = VSD_CHUNK_HEADER + LIST_COUNT;
	dataView(insert).setUint16(at, dataView(insert).getUint16(at, true) + added, true);
	return { ...splice, insert };
}

/** The header of a sheet that gets one more list, under the id that the header names next. */
export function countVsdList(bytes: Uint8Array, header: VsdChunk): VsdSplice {
	const { ids } = readVsdListIds(bytes, header);
	return shapeHeader({ chunks: { bytes }, header }, ids, header.list + 1, 1);
}

/** Add a path behind the others and return its position. */
export function addVsdGeometrySection(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	rows: readonly VsdNewGeometryRow[],
	flags: VsdGeometryFlags = {},
): { bytes: Uint8Array; id: number } {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit, header, own, lists } = target;
	const path = [...rows];
	validatePath(path.map(({ kind }) => kind));
	if (lists.length >= VSD_LAST_GEOMETRY_SECTION - VSD_FIRST_GEOMETRY_SECTION) {
		throw new VsdError('geometry-section-budget');
	}
	const id = header.list;
	const level = header.level + 1;
	const store = pointStore(target, id + 1);
	const ids = [0, ...path.map((_, i) => i + 1)];
	const section = joinBytes([
		vsdList(GEOMETRY, id, level, ids, ids.length, 0x51),
		newVsdRecord(FLAGS, 0, flagsData(flags), level + 1),
		...path.map((row, i) => newRow(row, i + 1, level + 1, target.size, store)),
	]);
	const { ids: sections } = readVsdListIds(chunks.bytes, header);
	edit.splice(
		chunks.block,
		shapeHeader(target, [...sections, id], id + (store.created ? 2 : 1), 1),
		{ offset: own.at(-1)?.end ?? header.end, remove: 0, insert: section },
		...store.splices(),
	);
	return { bytes: edit.apply(), id: lists.length };
}

/** Delete a path of a shape. */
export function deleteVsdGeometrySection(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
): Uint8Array {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit, header } = target;
	const { list, section } = sectionAt(target, sectionIndex);
	const rows = chunks.below(list);
	const removed = [list, ...rows, ...pointChunks(target, rows)];
	const { ids } = readVsdListIds(chunks.bytes, header);
	edit.splice(
		chunks.block,
		...moveVsdReferences(
			chunks,
			shapeId,
			GEOMETRY_ROWS,
			(s, row) => (s === section ? undefined : { section: s > section ? s - 1 : s, row }),
			new Set(removed),
		),
		shapeHeader(target, ids.filter((id) => id !== list.id), header.list, -1),
		...removed.map(removeVsdChunk),
	);
	return edit.apply();
}

/** Say whether a path is filled, outlined and shown. */
export function editVsdGeometryFlags(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
	changes: VsdGeometryFlags,
): Uint8Array {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit } = target;
	const { list } = sectionAt(target, sectionIndex);
	const row = chunks.below(list).find((chunk) => chunk.type === FLAGS);
	if (!row) throw new VsdError('missing-geometry-row');
	const [stored = 0] = vsdChunkData(chunks.bytes, row);
	if (stored & ~7 || row.length !== 3) throw new VsdError('unsupported-geometry-flags');
	const { noFill, noLine, noShow } = changes;
	const data = flagsData({
		noFill: noFill ?? !!(stored & NO_FILL),
		noLine: noLine ?? !!(stored & NO_LINE),
		noShow: noShow ?? !!(stored & NO_SHOW),
	});
	edit.splice(chunks.block, replaceVsdChunkData(chunks.bytes, row, data));
	return edit.apply();
}

/** Replace the points between the ends of a polyline or NURBS row. */
export function editVsdGeometryPoints(
	input: Uint8Array,
	pageId: number,
	shapeId: number,
	sectionIndex: number,
	rowId: number,
	points: readonly (VsdCurvePoint | VsdNurbsPoint)[],
): Uint8Array {
	const target = openShape(input, pageId, shapeId);
	const { chunks, edit } = target;
	const { list } = sectionAt(target, sectionIndex);
	const row = chunks.below(list).find((chunk) => chunk.id === rowId);
	const [stored] = row ? pointChunks(target, [row]) : [];
	if (!row || !stored) throw new VsdError('missing-point-list');
	const nurbs = row.type === NURBS;
	const old = vsdChunkData(chunks.bytes, stored);
	const list0 = old.subarray(16);
	const view = dataView(list0);
	const at = nurbs ? 10 : 0;
	if (list0.length < at + 6) throw new VsdError('missing-point-list');
	const shared = {
		x: 0,
		y: 0,
		relativeX: list0[at] === 0,
		relativeY: list0[at + 1] === 0,
	};
	const bytes = pointList(
		nurbs
			? {
					...shared,
					kind: 'nurbsTo',
					knot: 0,
					weight: 0,
					firstKnot: 0,
					firstWeight: 0,
					lastKnot: view.getFloat64(0, true),
					degree: view.getUint16(8, true),
					points: points as readonly VsdNurbsPoint[],
				}
			: { ...shared, kind: 'polylineTo', points },
	);
	const cell = nurbs ? 6 : 2;
	const data = vsdChunkData(chunks.bytes, row);
	const token = nurbs ? 0x8a : 0x8b;
	let found = false;
	const next = changeVsdRecordLinks(row.type, data, {
		formula: (formula) => {
			if (formula.cell !== cell) return formula.bytes;
			if (formula.bytes[0] !== token) throw new VsdError('unsupported-point-formula');
			found = true;
			return joinBytes([Uint8Array.of(token), bytes, code.end]);
		},
	});
	if (!found) throw new VsdError('unsupported-point-formula');
	edit.splice(
		chunks.block,
		replaceVsdChunkData(chunks.bytes, row, next),
		replaceVsdChunkData(chunks.bytes, stored, joinBytes([old.subarray(0, 16), bytes])),
	);
	return edit.apply();
}
