/** Connections between connectors and shapes: reading them, and keeping glued ends in place. */
import { readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import { readVsdNamedCell } from './vsd-cell-edit.js';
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
	vsdSimpleRoute,
	type VsdBox,
	type VsdRoutePoint,
	type VsdRouteTarget,
} from './vsd-route.js';
import { allowsSimpleVsdRoutes, reportVsdRoute, type VsdSimpleRoute } from './vsd-routing.js';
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
const ELLIPSE = 0x8f;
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
				if (sheet.first(LAYOUT) || sheet.master?.first(LAYOUT)) {
					if (!allowsSimpleVsdRoutes()) throw new VsdError('glued-connector');
					connectors.add(reader.sheet!);
				} else stale.push({ sheet, address: { ...reader, sheet: undefined } });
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
		routes.push(reroute(sheets, sheet, glue));
	}
	checkRoutes(sheets, routes);
}

function sameValues(a: readonly number[], b: readonly number[]): boolean {
	return a.length === b.length && a.every((value, i) => Math.abs(value - b[i]!) < EPSILON);
}

const refuseRoute = (): never => {
	throw new VsdError('glued-connector');
};

/** Place of the shape's own coordinates on the page, now or as it was read. */
function placeOf(sheets: VsdPageSheets, sheet: VsdSheet, stored: boolean) {
	const names = [
		'pinX', 'pinY', 'width', 'height', 'localPinX', 'localPinY', 'angle', 'flipX', 'flipY',
	] as const;
	const steps: number[][] = [];
	for (let at: VsdSheet | undefined = sheet; at; at = parentOf(sheets, at)) {
		if (steps.length > MAX_DEPTH) throw new VsdError('group-depth');
		const { transform } = at.shape;
		if (stored && !transform) return refuseRoute();
		const item = at;
		steps.push(names.map((name, cell) => Number(stored ? transform![name] : item.read(cellAt(cell)))));
	}
	const [own] = steps as [number[]];
	return {
		width: own[2]!,
		height: own[3]!,
		toPage: (x: number, y: number): VsdRoutePoint => {
			let point = { x, y };
			for (const [pinX, pinY, , , localX, localY, angle, flipX, flipY] of steps) {
				const dx = (point.x - localX!) * (flipX ? -1 : 1);
				const dy = (point.y - localY!) * (flipY ? -1 : 1);
				const [cos, sin] = [Math.cos(angle!), Math.sin(angle!)];
				point = { x: pinX! + dx * cos - dy * sin, y: pinY! + dx * sin + dy * cos };
			}
			return point;
		},
	};
}

type Outline =
	| { readonly kind: 'box' | 'ellipse' }
	| { readonly kind: 'polygon'; readonly corners: readonly (readonly [number, number])[] };

/** Outline of a shape in shares of its size; undefined for one that a connector's end cannot be
 * worked out for. */
function outlineOf(sheet: VsdSheet): Outline | undefined {
	const own = sheet.geometryLists();
	const source = own.length || !sheet.master ? sheet : sheet.master;
	const lists = source.geometryLists();
	const [list] = lists;
	const points = [sheet, sheet.master].some((item) => {
		const chunk = item?.first(POINTS);
		return chunk && item!.children(chunk).length;
	});
	const { transform } = source.shape;
	if (points || !transform) return undefined;
	// Glue to a group goes to its box.
	if (!lists.length) return sheet.shape.kind === 'group' ? { kind: 'box' } : undefined;
	if (lists.length !== 1 || !list || sheet.shape.kind === 'group') return undefined;
	const { bytes } = source.block;
	const rows = source.children(list);
	const flags = rows.find((row) => row.type === FLAGS);
	const { ids } = readVsdListIds(bytes, list);
	const drawn = ids.flatMap((id) => rows.filter((row) => row.id === id && row !== flags));
	if (!flags || drawn.length + 1 !== rows.length) return undefined;
	if (vsdChunkData(bytes, flags)[0]! & 4) return undefined;
	// Rows of a master follow the size of an instance only through formulas.
	const scaled = (['width', 'height'] as const).every(
		(name) => sheet.shape.transform?.[name] === transform[name],
	);
	const { width, height } = transform;
	if (!width || !height) return undefined;
	const share = (row: (typeof drawn)[number], cell: number): number => {
		const value = dataView(vsdChunkData(bytes, row)).getFloat64(cell * 9 + 1, true);
		const address = { section: VSD_FIRST_GEOMETRY_SECTION, row: ids.indexOf(row.id), cell };
		if (source !== sheet && !scaled && value && !source.formula(address)) return NaN;
		return Math.round((value / (cell % 2 ? height : width)) * 1e6) / 1e6 + 0;
	};
	const [first] = drawn;
	if (drawn.length === 1 && first!.type === ELLIPSE) {
		const at = [0, 1, 2, 3, 4, 5].map((cell) => share(first!, cell));
		const [x, y, ax, ay, bx, by] = at as [number, number, number, number, number, number];
		const half = (value: number): boolean => Math.abs(value) === 0.5;
		const level = half(ax - x) && ay === y && bx === x && half(by - y);
		return x === 0.5 && y === 0.5 && level ? { kind: 'ellipse' } : undefined;
	}
	if (drawn.length < 4 || drawn.some((row, i) => row.type !== (i ? LINE_TO : MOVE_TO))) return undefined;
	const corners = drawn.map((row): [number, number] => [share(row, 0), share(row, 1)]);
	const last = corners.pop()!;
	if (corners[0]![0] !== last[0] || corners[0]![1] !== last[1]) return undefined;
	// The outline has to fill the box and turn one way only.
	for (const axis of [0, 1] as const) {
		const values = corners.map((corner) => corner[axis]);
		if (Math.min(...values) !== 0 || Math.max(...values) !== 1) return undefined;
	}
	const turns = corners.map(([x, y], i) => {
		const [nextX, nextY] = corners[(i + 1) % corners.length]!;
		const [afterX, afterY] = corners[(i + 2) % corners.length]!;
		return (nextX - x) * (afterY - nextY) - (nextY - y) * (afterX - nextX);
	});
	if (!turns.every((turn) => turn > 1e-9) && !turns.every((turn) => turn < -1e-9)) return undefined;
	const isBox = corners.length === 4 && corners.every(([x, y]) => (x === 0 || x === 1) && (y === 0 || y === 1));
	return isBox ? { kind: 'box' } : { kind: 'polygon', corners };
}

/** What an end of a connector is glued to, as its router sees it. */
function targetOf(
	sheets: VsdPageSheets,
	{ shapeId, pointIndex }: VsdConnection,
	stored: boolean,
): VsdRouteTarget {
	const sheet = sheets.get(shapeId);
	const place = placeOf(sheets, sheet, stored);
	const { width, height, toPage } = place;
	const corner = (x: number, y: number): VsdRoutePoint => toPage(x * width, y * height);
	const group = sheet.shape.kind === 'group';
	const boxAround = (points: readonly VsdRoutePoint[]): VsdBox => ({
		left: Math.min(...points.map(({ x }) => x)),
		right: Math.max(...points.map(({ x }) => x)),
		bottom: Math.min(...points.map(({ y }) => y)),
		top: Math.max(...points.map(({ y }) => y)),
	});
	const corners = [corner(0, 0), corner(1, 0), corner(1, 1), corner(0, 1)];
	const box = boxAround(corners);
	if (pointIndex !== undefined) {
		const at = { section: POINT_SECTION, row: pointIndex };
		const point = toPage(sheet.read({ ...at, cell: 0 }), sheet.read({ ...at, cell: 1 }));
		return { box: boxAround([point]), outline: { corners: [] }, upright: true, group, exact: false };
	}
	const outline = outlineOf(sheet);
	const [first, second] = corners as [VsdRoutePoint, VsdRoutePoint];
	const turned = Math.abs(first.x - second.x) > EPSILON && Math.abs(first.y - second.y) > EPSILON;
	const exact = !!outline && width > 0 && height > 0 && !(group && turned);
	const kind = outline?.kind ?? 'box';
	if (kind === 'ellipse') {
		const centre = corner(0.5, 0.5);
		const axis = (x: number, y: number): VsdRoutePoint => {
			const end = corner(x, y);
			return { x: end.x - centre.x, y: end.y - centre.y };
		};
		return { box, outline: { centre, axes: [axis(1, 0.5), axis(0.5, 1)] }, upright: false, group, exact };
	}
	if (outline?.kind === 'polygon') {
		const shape = outline.corners.map(([x, y]) => corner(x, y));
		return { box, outline: { corners: shape }, upright: false, group, exact };
	}
	return { box, outline: { corners }, upright: !turned, group, exact };
}

/** Spacing cells of the page with the values for which the routes were compared. */
const PAGE_SPACING: readonly (readonly [string, number])[] = [
	['LineToNodeX', 0.125], ['LineToNodeY', 0.125],
	['BlockSizeX', 0.25], ['BlockSizeY', 0.25],
	['AvenueSizeX', 0.375], ['AvenueSizeY', 0.375],
];

function numberCell(sheets: VsdPageSheets, shapeId: number, name: string): number {
	return Number(readVsdNamedCell(sheets, shapeId, name).value);
}

/** Whether Visio leads connectors around a shape: it does so once a connector is glued to it. */
function isObstacle(sheets: VsdPageSheets, sheet: VsdSheet): boolean {
	const type = numberCell(sheets, sheet.shape.id, 'ObjType');
	return type === 0 ? sheet.hasGluedConnector() : !!(type & 1);
}

/** Shapes that a member of groups belongs to, from the inside out. */
function ownersOf(sheets: VsdPageSheets, id: number): number[] {
	const owners: number[] = [];
	for (let at = parentOf(sheets, sheets.get(id)); at; at = parentOf(sheets, at)) {
		if (owners.push(at.shape.id) > MAX_DEPTH) throw new VsdError('group-depth');
	}
	return owners;
}

type Reason = VsdSimpleRoute['reason'];

export interface PlannedRoute {
	readonly path: readonly VsdRoutePoint[];
	/** Set where Visio may choose another path. */
	readonly reason?: Reason;
}

/** Path between the shapes that a connector is glued to, on the page. */
export function planVsdRoute(
	sheets: VsdPageSheets,
	glue: readonly VsdConnection[],
	connectorId: number | undefined,
	stored: boolean,
): PlannedRoute {
	const begin = glue.find((item) => item.end === 'begin');
	const end = glue.find((item) => item.end === 'end');
	if (!begin || !end || begin.shapeId === end.shapeId) return refuseRoute();
	const [from, to] = [begin, end].map((item) => targetOf(sheets, item, stored)) as [
		VsdRouteTarget,
		VsdRouteTarget,
	];
	const own = connectorId === undefined ? 0 : numberCell(sheets, connectorId, 'ShapeRouteStyle');
	const style = own || numberCell(sheets, 0, 'RouteStyle');
	const taken = new Set([begin, end].flatMap(({ shapeId }) => [shapeId, ...ownersOf(sheets, shapeId)]));
	const obstacles = sheets.shapes.flatMap((shape) => {
		if (taken.has(shape.id) || shape.kind === 'guide') return [];
		const sheet = sheets.get(shape.id);
		if (parentOf(sheets, sheet) || sheet.isOneDimensional() || !isObstacle(sheets, sheet)) return [];
		const { width, height, toPage } = placeOf(sheets, sheet, stored);
		const corners = [toPage(0, 0), toPage(width, 0), toPage(0, height), toPage(width, height)];
		const [xs, ys] = [corners.map(({ x }) => x), corners.map(({ y }) => y)];
		return [{ left: Math.min(...xs), right: Math.max(...xs), bottom: Math.min(...ys), top: Math.max(...ys) }];
	});
	const route = vsdRoute(from, to, style, obstacles);
	const usual =
		(sheets.page.scale ?? 1) === 1 &&
		PAGE_SPACING.every(([name, value]) => Math.abs(numberCell(sheets, 0, name) - value) < EPSILON);
	if (route?.known && usual) return { path: route.path };
	const reason: Reason = route?.obstructed ? 'obstructed-connector' : 'glued-connector';
	return { path: (route ?? vsdSimpleRoute(from, to)).path, reason };
}

/** Report a path that Visio may not choose, or refuse it. */
export function acceptVsdRoute(sheets: VsdPageSheets, connectorId: number, reason: Reason | undefined): void {
	if (reason && !allowsSimpleVsdRoutes()) throw new VsdError(reason);
	reportVsdRoute(sheets.page.id, connectorId, reason);
}

/** Lead a connector to where its shapes are now. */
function reroute(sheets: VsdPageSheets, sheet: VsdSheet, glue: readonly VsdConnection[]): PlacedRoute {
	const { id } = sheet.shape;
	const simple = allowsSimpleVsdRoutes();
	const { bytes } = sheet.block;
	const own = (type: number) => sheet.first(type) ?? refuseRoute();
	const data = (type: number): Uint8Array => vsdChunkData(bytes, own(type));
	const [list, ...others] = sheet.geometryLists();
	const controls = own(CONTROLS);
	const control = sheet.children(controls).filter((chunk) => chunk.type === CONTROL);
	if (!list || others.length || control.length !== 1) return refuseRoute();
	const rows = sheet.children(list);
	const flags = rows.find((row) => row.type === FLAGS) ?? refuseRoute();
	const drawn = readVsdListIds(bytes, list).ids.flatMap((rowId) => {
		const row = rows.find((chunk) => chunk.id === rowId && chunk !== flags);
		if (!row) return [];
		if (row.type !== MOVE_TO && row.type !== LINE_TO) return [NaN];
		const point = dataView(vsdChunkData(bytes, row));
		return [point.getFloat64(1, true), point.getFloat64(10, true)];
	});
	// Ends at a connection point keep the formula that holds them there.
	const { formulas } = readVsdRecordLinks(ENDPOINTS, data(ENDPOINTS))!;
	const glued = [0, 1, 2, 3].map((cell) => {
		const formula = formulas.find((item) => item.cell === cell);
		return formula && gluePoint(formula.bytes) ? formula.bytes : undefined;
	});

	const after = planVsdRoute(sheets, glue, id, false);
	let { reason } = after;
	let label: VsdRoutePoint | undefined;
	try {
		// The path is Visio's to choose only while it is the one that Visio chose before.
		const before = planVsdRoute(sheets, glue, id, true);
		const old = vsdRouteRecords(id, before.path, glued);
		const same =
			!before.reason &&
			!parentOf(sheets, sheet) &&
			sameRecord(TRANSFORM, data(TRANSFORM), old.transform) &&
			sameRecord(ENDPOINTS, data(ENDPOINTS), old.endpoints) &&
			sameValues(drawn, old.points.flatMap(({ x, y }) => [x, y]));
		if (same) label = old.label;
		else reason ??= 'glued-connector';
	} catch (error) {
		if (!simple || !(error instanceof VsdError)) throw error;
		reason ??= 'glued-connector';
	}
	if (reason && !simple) throw new VsdError(reason);

	// A connector in a group stores its path in the coordinates of the group.
	const owners = ownersOf(sheets, id).reverse();
	const path = after.path.map(({ x, y }) => {
		let point: [number, number] = [x, y];
		for (const owner of owners) point = convert(sheets.get(owner), ...point, true);
		return { x: point[0], y: point[1] };
	});
	const next = vsdRouteRecords(id, path, glued);
	sheet.replace(own(TRANSFORM), next.transform);
	sheet.replace(own(ENDPOINTS), next.endpoints);
	// The text and its control handle sit in the middle of the path until someone moves them.
	const middle = label ?? (drawn.some(Number.isNaN) ? undefined : vsdPathMiddle(drawn));
	for (const [chunk, cells] of [
		[own(TEXT_TRANSFORM), [0, 1]],
		[control[0]!, [0, 1, 2, 3]],
	] as const) {
		const record = new Uint8Array(vsdChunkData(bytes, chunk));
		const view = dataView(record);
		const stored = cells.map((cell) => view.getFloat64(cell * 9 + 1, true));
		if (!middle || !sameValues(stored, cells.map((cell) => (cell % 2 ? middle.y : middle.x)))) {
			if (!simple) refuseRoute();
			reason ??= 'glued-connector';
			// Without a known path the text moves along too; a text that was moved stays.
			if (middle) continue;
		}
		for (const cell of cells) {
			view.setFloat64(cell * 9 + 1, cell % 2 ? next.label.y : next.label.x, true);
		}
		sheet.replace(chunk, record);
	}
	const lines = vsdPathList(list.id, list.level, vsdChunkData(bytes, flags), next.points);
	const end = rows.at(-1)!.end;
	sheet.splice({ offset: list.offset, remove: end - list.offset, insert: lines });
	return { connectorId: id, path: after.path, ends: glue.map((item) => item.shapeId), ...(reason ? { reason } : {}) };
}

/** Middle of a stored path, given as x and y in turn. */
function vsdPathMiddle(values: readonly number[]): VsdRoutePoint | undefined {
	const points = values.flatMap((x, i) => (i % 2 ? [] : [{ x, y: values[i + 1]! }]));
	return points.length > 1 ? vsdRouteRecords(0, points).middle : undefined;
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

/** Box around the ends of a line. */
function reach(sheet: VsdSheet): VsdBox {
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

export interface PlacedRoute extends PlannedRoute {
	readonly connectorId: number;
	/** Shapes that the connector joins. */
	readonly ends: readonly number[];
}

/** Refuse a path near another connector: Visio may draw them side by side, or a jump where they
 * cross. */
export function checkRoutes(sheets: VsdPageSheets, routes: readonly PlacedRoute[]): void {
	for (const route of routes) {
		const { connectorId, ends } = route;
		const near = sheets.shapes.some((shape) => {
			if (shape.id === connectorId || ends.includes(shape.id)) return false;
			const sheet = sheets.get(shape.id);
			if (parentOf(sheets, sheet) || shape.kind === 'guide' || !sheet.isOneDimensional()) return false;
			const other = routes.find((item) => item.connectorId === shape.id);
			const boxes = other
				? other.path.slice(1).map((to, i) => {
						const from = other.path[i]!;
						return {
							left: Math.min(from.x, to.x),
							right: Math.max(from.x, to.x),
							bottom: Math.min(from.y, to.y),
							top: Math.max(from.y, to.y),
						};
					})
				: [reach(sheet)];
			return boxes.some((box) => vsdRouteTouches(route, box, ROOM));
		});
		acceptVsdRoute(sheets, connectorId, near ? 'obstructed-connector' : route.reason);
	}
}
