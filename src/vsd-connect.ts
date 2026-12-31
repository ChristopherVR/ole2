/** Makes and removes connections between shapes and connectors. */
import { inheritedVsdRecord, vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdListIds } from './vsd-chunks.js';
import { addVsdConnectorMaster } from './vsd-connector-master.js';
import { VsdEdit } from './vsd-edit.js';
import { VSD_OBJECT_SECTION, VSD_ROW_ENDPOINTS, type VsdCellAddress } from './vsd-formula.js';
import {
	readVsdGlue,
	placeVsdRoutes,
	planVsdRoute,
	vsdConnectorLines,
	type VsdConnection,
} from './vsd-connections.js';
import { readVsdDrawing, VsdError, type VsdDrawingData } from './vsd-reader.js';
import {
	changeVsdRecordLinks,
	joinBytes,
	u32,
	f64,
	vsdCellBlock,
	vsdChunk,
	vsdDependent,
	vsdFormula,
	vsdFormulaCode as code,
	vsdList,
	type VsdDependentEntry,
} from './vsd-records.js';
import { vsdInstanceRecord } from './vsd-instance-places.js';
import { newVsdInstanceRows } from './vsd-instance-rows.js';
import { vsdPathDataList, vsdPathList } from './vsd-line-jumps.js';
import { vsdRouteRecords } from './vsd-route.js';
import {
	editVsdSheets,
	insertVsdProperties,
	newVsdRecord,
	refreshVsdCells,
	VsdPageSheets,
} from './vsd-shape-edit.js';
import { VsdSheet } from './vsd-sheet.js';
import {
	insertVsdConnector,
	linkedVsdRecords,
	releaseVsdGlue,
	VsdPageChunks,
} from './vsd-structure.js';

const NONE = 0xffffffff;
const TRANSFORM = 0x9b;
const ENDPOINTS = 0x9d;
const TEXT_TRANSFORM = 0x9c;
const EVENTS = 0x84;
const TRIGGERS = 0xa4;
const LAYOUT = 0xbf;
const CONTROLS = 0x70;
const CONTROL = 0xaa;
const NAMES = 0xc9;
const POINTS = 0x71;
const POINT = 0x99;
const POINT_SECTION = 7;
const TRIGGER_ROW = 0x11;
const BEGIN_TRIGGER = 0x0b;
const END_TRIGGER = 0x0c;
const MOVED = 3;
const EVENT_BYTES = 17;
const INSTANCE_BOUNDS = 0x28;

export type VsdEnd = VsdConnection['end'];

function addReaders(
	data: Uint8Array,
	cell: number,
	entries: readonly VsdDependentEntry[],
	type: number,
): Uint8Array {
	return changeVsdRecordLinks(type, data, { add: new Map([[cell, entries]]) });
}

const endCells = (sheet: number, end: VsdEnd): VsdDependentEntry[] =>
	(end === 'begin' ? [0, 1] : [2, 3]).map((cell) => ({
		sheet,
		section: VSD_OBJECT_SECTION,
		row: VSD_ROW_ENDPOINTS,
		cell,
	}));

/** Glue one end of a line to a connection point of another shape on the page. */
export function connectVsdPoint(
	input: Uint8Array,
	pageId: number,
	connectorId: number,
	end: VsdEnd,
	shapeId: number,
	pointIndex: number,
): Uint8Array {
	if (end !== 'begin' && end !== 'end') throw new VsdError('invalid-connection');
	if (connectorId === shapeId) throw new VsdError('invalid-connection');
	const linked = editVsdSheets(disconnect(input, pageId, connectorId, [end]), pageId, (sheets) => {
		const connector = sheets.get(connectorId);
		const target = sheets.get(shapeId);
		const { bytes } = connector.block;
		const ends = connector.first(ENDPOINTS);
		if (!connector.isOneDimensional()) throw new VsdError('two-dimensional-shape');
		// Visio finds a new path for a connector that it routes, and lines may carry other glue.
		if (!ends || connector.first(LAYOUT) || connector.master || connector.hasGluedConnector()) {
			throw new VsdError('unsupported-connector');
		}
		if (dependsOn(sheets, target, connectorId)) throw new VsdError('connection-cycle');
		const list = target.first(POINTS);
		const row = list && readVsdListIds(bytes, list).ids[pointIndex];
		const point =
			row === undefined
				? undefined
				: target.children(list!).find((chunk) => chunk.type === POINT && chunk.id === row);
		if (!point) throw new VsdError('missing-connection-point');
		const readers = endCells(connectorId, end);
		const place = (cell: number): Uint8Array =>
			joinBytes([
				Uint8Array.of(0x70),
				u32(shapeId, pointIndex),
				Uint8Array.of(POINT_SECTION, cell, 0),
			]);
		const formula = joinBytes([
			place(0),
			place(1),
			code.call(BEGIN_TRIGGER),
			Uint8Array.of(0x7a, 0x33, 0, 0, 0x40),
		]);
		const [first, second] = readers.map(({ cell }) => cell) as [number, number];
		const data = localCells(vsdChunkData(bytes, ends), first, second);
		connector.replace(
			ends,
			joinBytes([data, vsdFormula(first, formula), vsdFormula(second, formula)]),
		);
		let record = vsdChunkData(bytes, point);
		for (const cell of [0, 1]) record = addReaders(record, cell, readers, POINT);
		target.replace(point, record);
		for (const sheet of [target, connector]) {
			const events = sheet.first(EVENTS);
			if (events) {
				sheet.replace(events, addReaders(vsdChunkData(bytes, events), MOVED, readers, EVENTS));
			} else {
				const data = addReaders(new Uint8Array(EVENT_BYTES), MOVED, readers, EVENTS);
				sheet.splice(...insertVsdProperties(sheet, [[EVENTS, data]]));
			}
		}
	});
	return editVsdSheets(linked, pageId, (sheets) => {
		const sheet = sheets.get(connectorId);
		refreshVsdCells(
			sheets,
			endCells(connectorId, end).map(({ sheet: _, ...address }) => ({ sheet, address })),
		);
	});
}

/** Clear the marks of two constants that are about to get a formula. */
function localCells(data: Uint8Array, ...cells: readonly number[]): Uint8Array {
	const next = new Uint8Array(data);
	// The flag byte of an endpoint record follows its four values.
	const flag = 36;
	if (next.length <= flag) return joinBytes([next, Uint8Array.of(1, 0x0f & ~mask(cells))]);
	next[flag + 1]! &= ~mask(cells);
	return next;
}

const mask = (cells: readonly number[]): number => cells.reduce((bits, cell) => bits | (1 << cell), 0);

/** Whether a shape gets its place from another one, through glue of its own. */
function dependsOn(sheets: VsdPageSheets, start: VsdSheet, id: number): boolean {
	const seen = new Set<number>();
	const work = [start];
	for (let sheet = work.pop(); sheet; sheet = work.pop()) {
		if (sheet.shape.id === id) return true;
		if (seen.has(sheet.shape.id)) continue;
		seen.add(sheet.shape.id);
		for (const { shapeId } of readVsdGlue(sheet)) work.push(sheets.get(shapeId));
		const { parentId } = sheet.shape;
		if (sheets.shapes.some((shape) => shape.id === parentId)) work.push(sheets.get(parentId!));
	}
	return false;
}

/** Let go of the given ends; they stay where they are. */
function disconnect(
	input: Uint8Array,
	pageId: number,
	connectorId: number,
	ends: readonly VsdEnd[],
): Uint8Array {
	const edit = new VsdEdit(input);
	const page = edit.page(pageId);
	const shape = page.shapes.find((item) => item.id === connectorId);
	if (!shape) throw new VsdError('missing-shape');
	const glued = readVsdGlue(new VsdSheet(shape)).filter((item) => ends.includes(item.end));
	if (!glued.length) return input;
	const chunks = new VsdPageChunks(page);
	const released = {
		begin: glued.some((item) => item.end === 'begin'),
		end: glued.some((item) => item.end === 'end'),
	};
	edit.splice(
		chunks.block,
		...releaseVsdGlue(chunks, linkedVsdRecords(chunks), connectorId, released),
	);
	return edit.apply();
}

export function disconnectVsdShape(
	input: Uint8Array,
	pageId: number,
	connectorId: number,
	end?: VsdEnd,
): Uint8Array {
	if (end !== undefined && end !== 'begin' && end !== 'end') throw new VsdError('invalid-connection');
	const next = disconnect(input, pageId, connectorId, end ? [end] : ['begin', 'end']);
	if (next === input) throw new VsdError('missing-connection');
	return next;
}

/** The master of Visio's routed connector, which has layout values and a single path. */
function findConnectorMaster(drawing: VsdDrawingData): { id: number; sheet: VsdSheet } | undefined {
	for (const master of drawing.masters) {
		const [shape, ...others] = master.shapes;
		if (master.issue || others.length || !shape?.endpoints || !shape.headerRecord) continue;
		const sheet = new VsdSheet(shape);
		const needed = [LAYOUT, TRIGGERS, TEXT_TRANSFORM, CONTROLS].every((type) => sheet.first(type));
		if (needed && sheet.geometryLists().length === 1) return { id: master.id, sheet };
	}
	return undefined;
}

/** Draw a connector from one shape to another, with the path that Visio gives it. */
export function addVsdConnector(
	input: Uint8Array,
	pageId: number,
	from: number,
	to: number,
): { bytes: Uint8Array; id: number } {
	const known = findConnectorMaster(readVsdDrawing(input));
	const prepared = editVsdSheets(known ? input : addVsdConnectorMaster(input).bytes, pageId, (sheets) => {
		for (const id of new Set([from, to])) addPlacement(sheets.get(id));
	});
	const edit = new VsdEdit(prepared);
	const page = edit.page(pageId);
	const chunks = new VsdPageChunks(page);
	const id = chunks.nextShapeId;
	const sheets = new VsdPageSheets(edit.drawing, page);
	const glue: VsdConnection[] = [
		{ connectorId: id, end: 'begin', shapeId: from },
		{ connectorId: id, end: 'end', shapeId: to },
	];
	const lines = vsdConnectorLines(sheets);
	const route = planVsdRoute(sheets, glue, undefined, true, lines);
	const { id: masterId, sheet: master } = findConnectorMaster(edit.drawing)!;
	const { transform, endpoints, points, size: extent, label } = vsdRouteRecords(id, route.path);
	// Glue to a shape makes Visio lead the connectors anew that the shape has already.
	const led = new Map([from, to].flatMap((shape, turn) => lines.filter(({ ends }) => ends.includes(shape)).map((line) => [line.id, turn])));
	const arcs = placeVsdRoutes(sheets, [{ ...route, connectorId: id, ends: [from, to], glue }], lines, led.set(id, 2)).get(id)!;
	const [start, first] = [route.path[0]!, points[0]!];
	const jumps = arcs.map((jump) => ({ ...jump, x: jump.x - start.x + first.x, y: jump.y - start.y + first.y }));

	const source = (type: number, chunk = master.first(type)!): Uint8Array =>
		inheritedVsdRecord(type, vsdChunkData(master.block.bytes, chunk));
	const local = (data: Uint8Array, ...values: readonly (readonly [number, number])[]) => {
		for (const [at, value] of values) data[at] = value;
		return data;
	};
	const at = (section: number, row: number, cell: number): VsdCellAddress => ({ section, row, cell });
	const ends = [0, 1, 2, 3].map((cell) => vsdDependent(id, at(VSD_OBJECT_SECTION, VSD_ROW_ENDPOINTS, cell)));
	const trigger = (cell: number, sheet: number): Uint8Array =>
		vsdFormula(
			cell,
			joinBytes([Uint8Array.of(0x74, 0x4e, 0, 0, 0x60), u32(sheet)]),
			Uint8Array.of(0x7a, 0x73, 0, 0, 0x40),
		);
	// Glue settings: both ends follow the shape, and the third switch is the connector's own.
	const triggers = joinBytes([
		local(source(TRIGGERS), [4, 2], [5, 2], [12, 0xfe], [20, 0xfe], [40, 1], [42, 4]),
		trigger(BEGIN_TRIGGER, from),
		trigger(END_TRIGGER, to),
		...[BEGIN_TRIGGER, END_TRIGGER, 10].map((cell) => vsdCellBlock(3, cell, joinBytes(ends))),
	]);
	const place = (data: Uint8Array, cells: readonly number[]): Uint8Array => {
		for (const cell of cells) {
			dataView(data).setFloat64(cell * 9 + 1, cell % 2 ? label.y : label.x, true);
		}
		return data;
	};
	const controls = master.first(CONTROLS)!;
	const rows = master.children(controls);
	const names = rows.find((chunk) => chunk.type === NAMES);
	const control = rows.filter((chunk) => chunk.type === CONTROL);
	if (!names || control.length !== 1) throw new VsdError('missing-connector-master');
	const records: [number, Uint8Array][] = [
		[TRANSFORM, transform],
		[ENDPOINTS, endpoints],
		[EVENTS, new Uint8Array(EVENT_BYTES)],
		[TRIGGERS, triggers],
		[LAYOUT, local(source(LAYOUT), [5, 6], [31, 1], [33, 0x10])],
		[TEXT_TRANSFORM, place(source(TEXT_TRANSFORM), [0, 1])],
	];
	const size = master.shape.transform!;
	const bounds = vsdInstanceRecord(id, f64(0, 0, size.width, size.height), new Map([[master.shape.id, id]]));
	const { bytes } = master.block;
	// The handle of the text: its place is the connector's own, and its record has the marker of a
	// list item.
	const handle = newVsdRecord(
		CONTROL,
		control[0]!.id,
		place(local(source(CONTROL, control[0]), [40, 0xfe], [44, 1], [45, 3]), [0, 1, 2, 3]),
	);
	handle[18] = 0x50;
	const drawn = vsdPathList(4, 2, Uint8Array.of(1, 1, 0x2f), points, jumps, extent);
	const named = newVsdInstanceRows(master, 5, [CONTROLS]);
	const store = 5 + named.parts.length;
	const parts = [
		vsdList(0x68, 0, 2, records.map((_, i) => i)),
		...records.map(([type, data], i) => newVsdRecord(type, i, data)),
		vsdList(CONTROLS, 2, 2, [], control[0]!.id + 1),
		vsdChunk(NAMES, names.id, 3, vsdChunkData(bytes, names)),
		handle,
		vsdChunk(INSTANCE_BOUNDS, 3, 2, bounds),
		drawn.geometry,
		...named.parts,
		...(drawn.data.length ? [vsdPathDataList(store, 2, drawn.data)] : []),
	];
	for (const name of named.names) edit.markUsed(chunks.page.id, 0, name);
	[from, to].forEach((target, i) => {
		const sheet = sheets.get(target);
		const events = sheet.first(EVENTS)!;
		const reader = {
			...at(VSD_OBJECT_SECTION, TRIGGER_ROW, BEGIN_TRIGGER + i),
			sheet: id,
		};
		const data = addReaders(vsdChunkData(sheet.block.bytes, events), MOVED, [reader], EVENTS);
		sheet.replace(events, data);
	});
	for (const sheet of sheets.all()) edit.splice(sheet.block, ...sheet.splices());
	return insertVsdConnector(edit, chunks, parts, [4], store + (drawn.data.length ? 1 : 0), {
		page: masterId,
		shape: master.shape.id,
	});
}

/** Give a shape the event and layout records that Visio stores once a connector is glued to it. */
function addPlacement(sheet: VsdSheet): void {
	const missing: [number, Uint8Array][] = [];
	if (!sheet.first(EVENTS)) missing.push([EVENTS, new Uint8Array(EVENT_BYTES)]);
	if (!sheet.first(TRIGGERS)) {
		const data = new Uint8Array(45);
		data.set([1], 6);
		dataView(data).setUint32(12, 0xfffffffe, true);
		data.set([0, 0, 9, 4], 16);
		dataView(data).setUint32(20, 0xfffffffe, true);
		dataView(data).setFloat64(24, 1, true);
		data.set([1, 0, 0x20], 40);
		missing.push([TRIGGERS, data]);
	}
	if (missing.length) sheet.splice(...insertVsdProperties(sheet, missing));
}
