/** Connections between connectors and shapes: reading them, and keeping glued ends in place. */
import { readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdListIds } from './vsd-chunks.js';
import {
	readVsdFormula,
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	VSD_ROW_TRANSFORM,
	type VsdCellAddress,
} from './vsd-formula.js';
import { VsdError, type VsdShapeData } from './vsd-reader.js';
import { f64, joinBytes, readVsdRecordLinks, vsdList } from './vsd-records.js';
import {
	vsdRoute,
	vsdRouteRecords,
	vsdRouteTouches,
	type VsdBox,
	type VsdRoute,
} from './vsd-route.js';
import { newVsdRecord, refreshVsdCells, type VsdPageSheets } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const TRANSFORM = 0x9b;
const ENDPOINTS = 0x9d;
const TEXT_TRANSFORM = 0x9c;
const TRIGGERS = 0xa4;
const EVENTS = 0x84;
const LAYOUT = 0xbf;
const CONTROL = 0xaa;
const CONTROLS = 0x70;
const POINTS = 0x71;
const GEOMETRY = 0x6c;
const FLAGS = 0x89;
const MOVE_TO = 0x8a;
const LINE_TO = 0x8b;
/** Object row of the triggers, and its cells for the two ends. */
const TRIGGER_ROW = 0x11;
const BEGIN_TRIGGER = 0x0b;
/** Cell of the event record that changes when a shape moves. */
const MOVED = 3;
const POINT_SECTION = 7;
/** Function numbers of _WALKGLUE and of PAR, which takes the result of PNT. */
const WALK_GLUE = 0x70;
const PAR = 0x33;
/** Distance to other shapes below which Visio may lead a connector around them. */
const ROOM = 0.25;
const EPSILON = 1e-6;
const MAX_DEPTH = 64;

export interface VsdConnection {
	readonly connectorId: number;
	readonly end: 'begin' | 'end';
	/** Shape at that end. */
	readonly shapeId: number;
	/** Index of the shape's connection point; absent for glue to the shape as a whole. */
	readonly pointIndex?: number;
}

/** Last function of a formula, such as 0x70 for `_WALKGLUE(...)`. */
function lastCall(formula: Uint8Array): number | undefined {
	const at = formula.length - 6;
	return at >= 0 && formula[at] === 0x7a ? dataView(formula).getUint16(at + 1, true) : undefined;
}

/** Glue stored in a connector's own records. */
export function readVsdGlue(sheet: VsdSheet): VsdConnection[] {
	const chunk = sheet.first(ENDPOINTS);
	if (!chunk) return [];
	const { bytes } = sheet.block;
	const links = readVsdRecordLinks(ENDPOINTS, vsdChunkData(bytes, chunk))!;
	const triggers = sheet.first(TRIGGERS);
	const targets = triggers && readVsdRecordLinks(TRIGGERS, vsdChunkData(bytes, triggers));
	return ([0, 2] as const).flatMap((cell): VsdConnection[] => {
		const formula = links.formulas.find((item) => item.cell === cell);
		if (!formula) return [];
		const end = cell ? 'end' : 'begin';
		const connectorId = sheet.shape.id;
		if (lastCall(formula.bytes) === WALK_GLUE) {
			const wanted = BEGIN_TRIGGER + cell / 2;
			const trigger = targets?.formulas.find((item) => item.cell === wanted);
			const [at] = trigger?.sheets ?? [];
			if (!trigger || at === undefined) return [];
			const shapeId = dataView(trigger.bytes).getUint32(at, true);
			return shapeId === connectorId ? [] : [{ connectorId, end, shapeId }];
		}
		const point = gluePoint(formula.bytes);
		if (point?.x.sheet === undefined) return [];
		const { sheet: shapeId, section, row } = point.x;
		return [
			{
				connectorId,
				end,
				shapeId,
				...(section === POINT_SECTION ? { pointIndex: row } : {}),
			},
		];
	});
}

/** The two cells in `PAR(PNT(x,y))`, the place of a point of one shape as seen from another. */
export function gluePoint(
	formula: Uint8Array,
): { x: VsdCellAddress; y: VsdCellAddress } | undefined {
	if (lastCall(formula) !== PAR) return undefined;
	const tokens = readVsdFormula(formula)?.filter((token) => token.kind !== 'group');
	const [x, y] = tokens ?? [];
	if (tokens?.length !== 4 || x?.kind !== 'reference' || y?.kind !== 'reference') return undefined;
	if (x.address.sheet === undefined || x.address.sheet !== y.address.sheet) return undefined;
	return { x: x.address, y: y.address };
}

const cellAt = (cell: number) => ({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell });

function parentOf(sheets: VsdPageSheets, sheet: VsdSheet): VsdSheet | undefined {
	const { parentId } = sheet.shape;
	return sheets.shapes.some((shape) => shape.id === parentId) ? sheets.get(parentId!) : undefined;
}

/** Coordinates of a point in a shape's parent, or with `inverse` the other way round. */
function convert(sheet: VsdSheet, x: number, y: number, inverse = false): [number, number] {
	const [pinX, pinY, , , localX, localY, angle, flipX, flipY] = Array.from({ length: 9 }, (_, cell) =>
		sheet.read(cellAt(cell)),
	) as [number, number, number, number, number, number, number, number, number];
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const [signX, signY] = [flipX ? -1 : 1, flipY ? -1 : 1];
	if (inverse) {
		const [dx, dy] = [x - pinX, y - pinY];
		return [localX + (dx * cos + dy * sin) * signX, localY + (dy * cos - dx * sin) * signY];
	}
	const [dx, dy] = [(x - localX) * signX, (y - localY) * signY];
	return [pinX + dx * cos - dy * sin, pinY + dx * sin + dy * cos];
}

/** Value of `PAR(PNT(...))` in the parent of the sheet that holds it. */
export function evaluateGluePoint(
	sheets: VsdPageSheets,
	target: VsdSheet,
	point: { x: VsdCellAddress; y: VsdCellAddress },
): [number, number] {
	const source = sheets.get(point.x.sheet!);
	let at: [number, number] = [
		source.read({ ...point.x, sheet: undefined }),
		source.read({ ...point.y, sheet: undefined }),
	];
	const owners: VsdSheet[] = [];
	for (let owner = parentOf(sheets, target); owner; owner = parentOf(sheets, owner)) {
		if (owners.push(owner) > MAX_DEPTH) throw new VsdError('group-depth');
	}
	let depth = 0;
	for (let next: VsdSheet | undefined = source; next; next = parentOf(sheets, next)) {
		if (++depth > MAX_DEPTH) throw new VsdError('group-depth');
		at = convert(next, ...at);
	}
	for (const owner of owners.reverse()) at = convert(owner, ...at, true);
	return at;
}

/** A shape and everything in it. */
function treeOf(sheets: VsdPageSheets, root: number): Set<number> {
	const members = new Set([root]);
	for (let size = 0; size !== members.size; ) {
		size = members.size;
		for (const shape of sheets.shapes) {
			if (shape.parentId !== undefined && members.has(shape.parentId)) members.add(shape.id);
		}
	}
	return members;
}

/** Cells that Visio recalculates when a shape moves. */
function movedReaders(sheet: VsdSheet): VsdCellAddress[] {
	const chunk = sheet.first(EVENTS);
	if (!chunk) return [];
	const links = readVsdRecordLinks(EVENTS, vsdChunkData(sheet.block.bytes, chunk))!;
	if ([...links.dependents.keys()].some((cell) => cell !== MOVED)) {
		throw new VsdError('unsupported-dependent-cell');
	}
	return [...(links.dependents.get(MOVED) ?? [])];
}

/** After a shape moved or changed its size, bring the ends that are glued to it along. */
export function followVsdGlue(sheets: VsdPageSheets, shapeId: number): void {
	const members = treeOf(sheets, shapeId);
	const connectors = new Set<number>();
	const stale: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	for (const id of members) {
		for (const reader of movedReaders(sheets.get(id))) {
			const sheet = sheets.get(reader.sheet!);
			if (reader.section !== VSD_OBJECT_SECTION) throw new VsdError('glued-connector');
			if (reader.row === TRIGGER_ROW) connectors.add(reader.sheet!);
			else if (reader.row === VSD_ROW_ENDPOINTS) {
				// The path of a routed connector is Visio's.
				if (sheet.first(LAYOUT) || sheet.master?.first(LAYOUT)) throw new VsdError('glued-connector');
				stale.push({ sheet, address: { ...reader, sheet: undefined } });
			} else throw new VsdError('glued-connector');
		}
	}
	refreshVsdCells(sheets, stale);
	const routes: PlacedRoute[] = [];
	for (const id of connectors) {
		const sheet = sheets.get(id);
		const glue = readVsdGlue(sheet);
		// A trigger outlives glue that was taken off.
		if (!glue.length) continue;
		// A group takes along what is completely inside it.
		if (members.has(id) && glue.every((item) => members.has(item.shapeId))) continue;
		routes.push({ connectorId: id, ...reroute(sheets, sheet, glue) });
	}
	checkRoutes(sheets, routes);
}

function sameValues(a: readonly number[], b: readonly number[]): boolean {
	return a.length === b.length && a.every((value, i) => Math.abs(value - b[i]!) < EPSILON);
}

const refuseRoute = (): never => {
	throw new VsdError('glued-connector');
};

/** Box of an upright rectangle on the page, now or as it was read. */
function boxOf(sheets: VsdPageSheets, sheet: VsdSheet, stored: boolean): VsdBox {
	const { shape } = sheet;
	const names = ['pinX', 'pinY', 'width', 'height', 'localPinX', 'localPinY', 'angle'] as const;
	const { transform } = shape;
	if (!transform || parentOf(sheets, sheet)) return refuseRoute();
	const values = names.map((name, cell) => (stored ? transform[name] : sheet.read(cellAt(cell))));
	const flips = stored
		? [transform.flipX, transform.flipY]
		: [sheet.read(cellAt(7)), sheet.read(cellAt(8))];
	const [pinX, pinY, width, height, localX, localY, angle] = values as [
		number, number, number, number, number, number, number,
	];
	if (angle || flips.some(Boolean) || width <= 0 || height <= 0) return refuseRoute();
	const [left, bottom] = [pinX - localX, pinY - localY];
	return { left, bottom, right: left + width, top: bottom + height };
}

/** Connectors end at the outline, so only a shape whose outline is its box can be followed. */
function requireRectangle(sheet: VsdSheet): void {
	const own = sheet.geometryLists();
	const source = own.length || !sheet.master ? sheet : sheet.master;
	const lists = source.geometryLists();
	const [list] = lists;
	const points = [sheet, sheet.master].some((item) => {
		const chunk = item?.first(POINTS);
		return chunk && item!.children(chunk).length;
	});
	const { transform } = source.shape;
	if (lists.length !== 1 || !list || points || !transform) return refuseRoute();
	const rows = source.children(list);
	const drawn = rows.filter((row) => row.type === MOVE_TO || row.type === LINE_TO);
	const flags = rows.find((row) => row.type === FLAGS);
	if (rows.length !== 6 || drawn.length !== 5 || !flags) return refuseRoute();
	if (vsdChunkData(source.block.bytes, flags)[0]! & 4) return refuseRoute();
	const { width, height } = transform;
	const { ids } = readVsdListIds(source.block.bytes, list);
	const corners = ids.flatMap((id) => {
		const row = drawn.find((chunk) => chunk.id === id);
		if (!row) return [];
		const view = dataView(vsdChunkData(source.block.bytes, row));
		const [x, y] = [view.getFloat64(1, true) / width, view.getFloat64(10, true) / height];
		return [`${Math.round(x * 1e6) / 1e6 + 0},${Math.round(y * 1e6) / 1e6 + 0}`];
	});
	if (corners.length !== 5 || corners[0] !== corners[4] || new Set(corners).size !== 4) {
		return refuseRoute();
	}
	// Neighbours share a side: no path along a diagonal.
	const adjacent = corners.slice(1).every((corner, i) => {
		const [[ax, ay], [bx, by]] = [corners[i]!, corner].map((item) => item.split(','));
		return (ax === bx) !== (ay === by);
	});
	if (!adjacent || !corners.every((item) => /^[01],[01]$/.test(item))) return refuseRoute();
	// Rows of a master follow the size of an instance only through formulas.
	const scaled = (['width', 'height'] as const).every(
		(name) => sheet.shape.transform?.[name] === transform[name],
	);
	if (source !== sheet && !scaled) {
		ids.forEach((id, row) => {
			if (!drawn.some((chunk) => chunk.id === id)) return;
			for (const cell of [0, 1]) {
				const address = { section: VSD_FIRST_GEOMETRY_SECTION, row, cell };
				if (source.read(address) && !source.formula(address)) refuseRoute();
			}
		});
	}
}

/** Box and shape at both ends of a connector. */
export function vsdRouteEnds(
	sheets: VsdPageSheets,
	glue: readonly VsdConnection[],
	stored: boolean,
): [VsdBox, VsdBox] {
	const begin = glue.find((item) => item.end === 'begin');
	const end = glue.find((item) => item.end === 'end');
	if (!begin || !end || begin.shapeId === end.shapeId) return refuseRoute();
	if (begin.pointIndex !== undefined || end.pointIndex !== undefined) return refuseRoute();
	return [begin, end].map(({ shapeId }) => {
		const sheet = sheets.get(shapeId);
		requireRectangle(sheet);
		return boxOf(sheets, sheet, stored);
	}) as [VsdBox, VsdBox];
}

/** Move a connector whose stored path is the one that this library would choose too. */
function reroute(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	glue: readonly VsdConnection[],
): { route: VsdRoute; ends: number[] } {
	if (parentOf(sheets, sheet)) return refuseRoute();
	const before = vsdRoute(...vsdRouteEnds(sheets, glue, true));
	const after = vsdRoute(...vsdRouteEnds(sheets, glue, false));
	if (!before || !after) return refuseRoute();
	const { bytes } = sheet.block;
	const own = (type: number) => sheet.first(type) ?? refuseRoute();
	const data = (type: number): Uint8Array => vsdChunkData(bytes, own(type));
	const old = vsdRouteRecords(sheet.shape.id, before);
	const next = vsdRouteRecords(sheet.shape.id, after);
	for (const [type, record] of [
		[TRANSFORM, old.transform],
		[ENDPOINTS, old.endpoints],
	] as const) {
		if (!sameRecord(type, data(type), record)) refuseRoute();
	}
	const [list, ...others] = sheet.geometryLists();
	const controls = own(CONTROLS);
	const control = sheet.children(controls).filter((chunk) => chunk.type === CONTROL);
	if (!list || others.length || control.length !== 1) return refuseRoute();
	const rows = sheet.children(list);
	const flags = rows.find((row) => row.type === FLAGS);
	const drawn = readVsdListIds(bytes, list).ids.flatMap((id) => {
		const row = rows.find((chunk) => chunk.id === id && chunk !== flags);
		if (!row) return [];
		if (row.type !== MOVE_TO && row.type !== LINE_TO) return refuseRoute();
		const point = dataView(vsdChunkData(bytes, row));
		return [point.getFloat64(1, true), point.getFloat64(10, true)];
	});
	if (!flags || !sameValues(drawn, old.points.flatMap(({ x, y }) => [x, y]))) refuseRoute();
	sheet.replace(own(TRANSFORM), next.transform);
	sheet.replace(own(ENDPOINTS), next.endpoints);
	// The text and its control handle sit in the middle of the path until someone moves them.
	const { x, y } = old.label;
	for (const [chunk, cells] of [
		[own(TEXT_TRANSFORM), [0, 1]],
		[control[0]!, [0, 1, 2, 3]],
	] as const) {
		const record = vsdChunkData(bytes, chunk).slice();
		const view = dataView(record);
		const stored = cells.map((cell) => view.getFloat64(cell * 9 + 1, true));
		if (!sameValues(stored, cells.map((cell) => (cell % 2 ? y : x)))) refuseRoute();
		for (const cell of cells) {
			view.setFloat64(cell * 9 + 1, cell % 2 ? next.label.y : next.label.x, true);
		}
		sheet.replace(chunk, record);
	}
	const path = vsdPathList(list.id, list.level, vsdChunkData(bytes, flags!), next.points);
	const end = rows.at(-1)!.end;
	sheet.splice({ offset: list.offset, remove: end - list.offset, insert: path });
	return { route: after, ends: glue.map((item) => item.shapeId) };
}

/** Geometry list of a connector: constants that only its router changes. */
export function vsdPathList(
	id: number,
	level: number,
	flags: Uint8Array,
	points: readonly { x: number; y: number }[],
): Uint8Array {
	const inch = Uint8Array.of(0x40);
	return joinBytes([
		vsdList(GEOMETRY, id, level, [0, ...points.map((_, i) => i + 1)], points.length + 1, 0x51),
		newVsdRecord(FLAGS, 0, flags, level + 1),
		...points.map(({ x, y }, i) => {
			const data = joinBytes([inch, f64(x), inch, f64(y), Uint8Array.of(1, 3)]);
			return newVsdRecord(i ? LINE_TO : MOVE_TO, i + 1, data, level + 1);
		}),
	]);
}

/** Whether two records have the same numbers, formulas and readers, in any order. */
function sameRecord(type: number, a: Uint8Array, b: Uint8Array): boolean {
	const { layout } = readVsdRecordCells(type, a);
	const numbers = (data: Uint8Array): number[] =>
		layout.cells.flatMap((cell) => {
			if (!cell) return [];
			return [cell[1] === 8 ? dataView(data).getFloat64(cell[0], true) : data[cell[0]]!];
		});
	const describe = (data: Uint8Array): string => {
		const links = readVsdRecordLinks(type, data)!;
		return JSON.stringify([
			...links.formulas.map(({ cell, bytes }) => `${cell}=${bytes.join()}`),
			...[...links.dependents].flatMap(([cell, entries]) =>
				entries.map((item) => `${cell}<${item.sheet}.${item.section}.${item.row}.${item.cell}`),
			),
		].sort());
	};
	return sameValues(numbers(a), numbers(b)) && describe(a) === describe(b);
}

/** Box around any shape on the page, large enough for every rotation. */
function reach(sheets: VsdPageSheets, shape: VsdShapeData): VsdBox | undefined {
	const sheet = sheets.get(shape.id);
	if (sheet.isOneDimensional()) {
		const [x1, y1, x2, y2] = [0, 1, 2, 3].map((cell) =>
			sheet.read({ section: VSD_OBJECT_SECTION, row: VSD_ROW_ENDPOINTS, cell }),
		) as [number, number, number, number];
		return {
			left: Math.min(x1, x2),
			right: Math.max(x1, x2),
			bottom: Math.min(y1, y2),
			top: Math.max(y1, y2),
		};
	}
	const value = (cell: number): number => sheet.read(cellAt(cell));
	const corners = [0, 1].flatMap((x) =>
		[0, 1].map((y) => convert(sheet, x * value(2), y * value(3))),
	);
	const xs = corners.map(([x]) => x);
	const ys = corners.map(([, y]) => y);
	return {
		left: Math.min(...xs),
		right: Math.max(...xs),
		bottom: Math.min(...ys),
		top: Math.max(...ys),
	};
}

export interface PlacedRoute {
	readonly connectorId: number;
	readonly route: VsdRoute;
	/** Shapes that the connector joins. */
	readonly ends: readonly number[];
}

/** Refuse a path near anything else: Visio may go around it or draw lines side by side. */
export function checkRoutes(
	sheets: VsdPageSheets,
	routes: readonly PlacedRoute[],
): void {
	for (const { connectorId, route, ends } of routes) {
		for (const shape of sheets.shapes) {
			if (shape.id === connectorId || ends.includes(shape.id)) continue;
			if (sheets.shapes.some((item) => item.id === shape.parentId) || shape.kind === 'guide') continue;
			const other = routes.find((item) => item.connectorId === shape.id);
			const boxes = other
				? other.route.path.slice(1).map((to, i) => {
						const from = other.route.path[i]!;
						return {
							left: Math.min(from.x, to.x),
							right: Math.max(from.x, to.x),
							bottom: Math.min(from.y, to.y),
							top: Math.max(from.y, to.y),
						};
					})
				: [reach(sheets, shape)];
			if (boxes.some((box) => box && vsdRouteTouches(route, box, ROOM))) {
				throw new VsdError('obstructed-connector');
			}
		}
	}
}
