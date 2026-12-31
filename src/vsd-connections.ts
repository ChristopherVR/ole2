/** Connections between connectors and shapes: reading them, and keeping glued ends in place. */
import { readVsdRecordCells, vsdChunkData } from './vsd-cells.js';
import { readVsdNamedCell, storeVsdNamedFormula } from './vsd-cell-edit.js';
import { dataView } from './vsd-chunks.js';
import {
	readVsdFormula,
	VSD_OBJECT_SECTION,
	VSD_ROW_ENDPOINTS,
	VSD_ROW_TRANSFORM,
	type VsdCellAddress,
} from './vsd-formula.js';
import { VsdError, type VsdShapeData } from './vsd-reader.js';
import { readVsdRecordLinks } from './vsd-records.js';
import {
	isHeedlessVsdStyle,
	isPlainVsdLine,
	isRightAngledVsdStyle,
	isVsdRouteBeside,
	isVsdSideCrossed,
	vsdRoutePast,
	vsdRouteRecords,
	vsdRouteTouches,
	vsdSimpleRoute,
	type VsdBox,
	type VsdRoutePoint,
	type VsdRoutePart,
	type VsdRouteTarget,
} from './vsd-route.js';
import type { VsdRouteSpacing } from './vsd-route-boxes.js';
import { vsdFacingEnd, vsdUnledTransform } from './vsd-route-unled.js';
import { bareVsdSides, vsdObstacle, vsdPathBoxes, type VsdShapeBox } from './vsd-route-lanes.js';
import { isVsdPathKept, wakeOfKeptVsdLine, stretchVsdPath } from './vsd-route-keep.js';
import { sideOfVsdDirection } from './vsd-route-points.js';
import { staysWithoutVsdShape, vsdWakeOf, type VsdLeavingReach, type VsdWake } from './vsd-route-wake.js';
import {
	hasJumpRoom,
	isRightAngledVsdPath,
	readVsdDrawnPath,
	readVsdJumpRule,
	sameJumps,
	areJumpsAmong,
	areJumpsDrawn,
	vsdPathsCross,
	vsdJumps,
	vsdPathList,
	vsdPathsConflict,
	type VsdDrawnPath,
	type VsdJumpRule,
	type VsdLineJump,
} from './vsd-line-jumps.js';
import { vsdFormulaAsksBounds } from './vsd-formula-text.js';
import { readVsdOutline } from './vsd-outline.js';
import { allowsSimpleVsdRoutes, isVsdLineOrderKnown, reportVsdRoute, type VsdSimpleRoute } from './vsd-routing.js';
import { refreshVsdCells, type VsdPageSheets } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const TRANSFORM = 0x9b;
const ENDPOINTS = 0x9d;
const TEXT_TRANSFORM = 0x9c;
const TRIGGERS = 0xa4;
const EVENTS = 0x84;
const LAYOUT = 0xbf;
const CONTROL = 0xaa;
const CONTROLS = 0x70;
const FLAGS = 0x89;
/** Values of `ConFixedCode` with which Visio leads a connector anew: usual, and as its connector tool stores it. */
const FREE_CODES = new Set([0, 4, 5, 6]);
/** Values with which it keeps the path: as needed, never, and on crossover. */
const KEEP_CODES = new Set([1, 2, 3]);
const KEEP_ALWAYS = 2;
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
/** Length of a line that only marks the side of a shape from which one goes. */
const STUB = 1 / 64;
const EPSILON = 1e-6;
/** Visio finds where a line meets a curve to about a millionth of an inch. */
const SAME = 2e-6;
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
	// Readers of the text and of the other events do not notice a move.
	return [...(links.dependents.get(MOVED) ?? [])];
}

/** After a shape moved or changed its size, bring the ends that are glued to it along, and the lines that
 * avoid it. Visio leaves those alone when a copy comes to its place, which `isNew` says. */
export function followVsdGlue(sheets: VsdPageSheets, shapeId: number, isNew = false): void {
	const members = treeOf(sheets, shapeId);
	const connectors = new Set<number>();
	const stale: { sheet: VsdSheet; address: VsdCellAddress }[] = [];
	for (const id of members) {
		for (const reader of movedReaders(sheets.get(id))) {
			const sheet = sheets.get(reader.sheet!);
			const formula = sheet.formula({ ...reader, sheet: undefined } as VsdCellAddress);
			if (reader.sheet === id && formula && vsdFormulaAsksBounds(formula.bytes)) continue;
			if (reader.section !== VSD_OBJECT_SECTION) throw new VsdError('glued-connector');
			if (reader.row === TRIGGER_ROW) connectors.add(reader.sheet!);
			else if (reader.row === VSD_ROW_ENDPOINTS) {
				// A connector that Visio routes gets a new path, not only a new end.
				if (sheet.first(LAYOUT) || sheet.master?.first(LAYOUT)) connectors.add(reader.sheet!);
				else stale.push({ sheet, address: { ...reader, sheet: undefined } });
			} else throw new VsdError('glued-connector');
		}
	}
	refreshVsdCells(sheets, stale);
	const work = [...connectors].flatMap((id) => {
		const sheet = sheets.get(id);
		const glue = readVsdGlue(sheet);
		// A trigger outlives glue that was taken off.
		if (!glue.length) return [];
		// A group takes along what is completely inside it.
		if (members.has(id) && glue.every((item) => members.has(item.shapeId))) return [];
		return [{ sheet, glue }];
	});
	const change: VsdAvoidedChange = isNew ? {} : {
		before: movedVsdPlace(sheets, shapeId, true),
		after: movedVsdPlace(sheets, shapeId, false),
		reach: reachOf(sheets.get(shapeId)),
	};
	leadVsdConnectors(sheets, work, change, members);
}

/** How far a shape reached that moved or got another size. A turn was measured with the usual spacing only. */
function reachOf(sheet: VsdSheet): VsdLeavingReach {
	const { transform } = sheet.shape;
	if (!transform) return 'unsure';
	const isSame = (name: 'width' | 'height' | 'angle', cell: number): boolean =>
		Math.abs(transform[name] - Number(sheet.read(cellAt(cell)))) < EPSILON;
	if (!isSame('angle', 6)) return 'unsure';
	return isSame('width', 2) && isSame('height', 3) ? 'half' : 'node';
}

/** Where a shape is that connectors avoid. */
export interface VsdAvoidedPlace {
	readonly box: VsdShapeBox;
	/** Whether it is a shape of the page, and not a part of a group. */
	readonly alone: boolean;
	/** Visio leads only a connector around it that takes more than one bend anyway. */
	readonly isPassed?: true;
}

/** Such a shape comes, goes or moves. */
export interface VsdAvoidedChange {
	readonly before?: VsdAvoidedPlace | undefined;
	readonly after?: VsdAvoidedPlace | undefined;
	/** Those of the shapes in `joined` that connectors avoid from now on. */
	readonly joining?: readonly VsdAvoidedPlace[];
	/** A connector that got another place in the order of the page. */
	readonly reordered?: number;
	/** A second shape that comes at the same time. */
	readonly beside?: VsdAvoidedPlace | undefined;
	/** How far around the shape its going away counts. */
	readonly reach?: VsdLeavingReach;
	/** Shapes that were not there when the drawing was read. */
	readonly added?: ReadonlySet<number>;
	/** Shapes that get a connector now: the one where it begins, and the one where it ends. */
	readonly joined?: ReadonlySet<number>;
}

/** The place of a shape, if connectors avoid it or something in it. */
export function avoidedVsdPlace(
	sheets: VsdPageSheets,
	shapeId: number,
	stored = false,
	joined?: ReadonlySet<number>,
): VsdAvoidedPlace | undefined {
	const sheet = sheets.get(shapeId);
	if (sheet.shape.kind === 'guide' || sheet.isOneDimensional()) return undefined;
	const glued = gluedShapes(sheets, joined);
	const avoided = [...treeOf(sheets, shapeId)].filter((id) =>
		!sheets.get(id).isOneDimensional() && isObstacle(sheets, sheets.get(id), glued));
	if (!avoided.length) return undefined;
	const alone = !parentOf(sheets, sheet) && avoided.every((id) => id === shapeId);
	return { box: boxOf(sheets, sheet, stored), alone };
}

/** The place of a shape that moves or is deleted. Visio leads the connectors near it anew even if they do not all avoid it. */
export function movedVsdPlace(sheets: VsdPageSheets, shapeId: number, stored: boolean): VsdAvoidedPlace | undefined {
	const sheet = sheets.get(shapeId);
	const isPlain = sheet.shape.kind !== 'group' && sheet.shape.kind !== 'guide' && !sheet.isOneDimensional()
		&& !parentOf(sheets, sheet) && objectTypeOf(sheets, shapeId) === 0;
	return avoidedVsdPlace(sheets, shapeId, stored) ?? (isPlain ? { box: boxOf(sheets, sheet, stored), alone: true, isPassed: true } : undefined);
}

/** Lead connectors anew: those glued to a shape that moved, and those that Visio leads anew because a
 * shape came near them or went away. */
export function leadVsdConnectors(
	sheets: VsdPageSheets,
	work: readonly { readonly sheet: VsdSheet; readonly glue: readonly VsdConnection[] }[],
	change: VsdAvoidedChange,
	members: ReadonlySet<number> = new Set(),
): void {
	const [rest, unled] = [work.filter(({ sheet }) => isLedType(sheets, sheet.shape.id)), work.filter(({ sheet }) => !isLedType(sheets, sheet.shape.id))];
	if (unled.length && unled.every(({ sheet, glue }) => moveUnledLine(sheets, sheet, glue))) return leadVsdConnectors(sheets, rest, change, members);
	const moving = new Set(work.map(({ sheet }) => sheet.shape.id));
	const near = nearConnectors(sheets, change, new Set([...members, ...moving]));
	if (!work.length && !near.length) return;
	const lines = vsdConnectorLines(sheets);
	const nearOf = new Map(near.map((item) => [item.sheet.shape.id, item]));
	const woken = near.filter(({ wake }) => wake === 'wakes');
	// The shapes stay as they are until all routes are chosen.
	const once = (make: () => readonly AvoidedShape[]): (() => readonly AvoidedShape[]) => {
		let made: readonly AvoidedShape[] | undefined;
		return () => (made ??= make());
	};
	const usual = once(() => avoidedShapes(sheets, false));
	const besideNew = change.joined ? once(() => avoidedShapes(sheets, false, change.joined)) : usual;
	// Visio takes all of them off the page, and leads them one by one in the order in which they were drawn. Each
	// one sees the lines that stay and those that were led before it.
	const lead = (items: readonly LedConnector[]): Map<number, PlannedRoute | undefined> => {
		const plans = new Map<number, PlannedRoute | undefined>();
		const inOrder = [...items].sort((a, b) => a.sheet.shape.id - b.sheet.shape.id);
		// Those with the codes 1 to 3 that are glued to the shape stay where they were until it is their turn.
		for (const { sheet, glue } of inOrder) {
			const { id } = sheet.shape;
			const kept = nearOf.has(id) ? undefined : keptRoute(sheets, sheet, glue);
			if (kept && kept !== 'led') plans.set(id, kept);
		}
		const keepers = new Set(inOrder.map(({ sheet }) => sheet.shape.id).filter((id) =>
			!nearOf.has(id) && KEEP_CODES.has(numberCell(sheets, id, 'ConFixedCode'))));
		const lifted = new Set(inOrder.map(({ sheet }) => sheet.shape.id).filter((id) => !keepers.has(id)));
		const among = new Map(lines.filter(({ id }) => !lifted.has(id)).map((line) => [line.id, line]));
		for (const { sheet, glue } of inOrder) {
			const { id } = sheet.shape;
			const near = nearOf.get(id);
			const choose = (others: readonly VsdConnectorLine[]) => planFreeEnd(glue, !!near, () =>
				chooseVsdPath(sheets, sheet, glue, others, near ? besideNew() : usual(), !!near));
			const place = (): PlannedRoute | undefined => {
				const plan = choose([...among.values()]);
				// How much room the others leave beside such lines was not found. It must not matter.
				const ends = inOrder.flatMap(({ sheet: other }) => (other.shape.id > id && plans.get(other.shape.id)?.isKept
					? endsOfVsdPath(other.shape.id, plans.get(other.shape.id)!.path) : []));
				const shared = [...among.values()].map((line) => (keepers.has(line.id) ? { ...line, ends: glue.map(({ shapeId }) => shapeId) } : line));
				const isSure = !keepers.size || [[...among.values(), ...ends], shared].every((others) => samePath(choose(others)?.path, plan?.path));
				return plan && !isSure ? { ...plan, reason: plan.reason ?? 'obstructed-connector' } : plan;
			};
			const plan = plans.get(id) ?? (near && !near.path ? undefined : place());
			const path = plan?.path ?? near?.path;
			if (path && isRightAngledVsdPath(path)) among.set(id, { id, ends: glue.map(({ shapeId }) => shapeId), path, jumps: [] });
			plans.set(id, plan);
		}
		return plans;
	};
	const sure = [...work, ...woken];
	const plans = lead(sure);
	// Where it is not known whether Visio leads one, that must not matter.
	const doubtful = near.filter(({ wake }) => wake === 'unsure');
	const others = doubtful.length ? lead([...sure, ...doubtful]) : plans;
	const turns = [...sure].map(({ sheet }) => sheet.shape.id).sort((a, b) => a - b);
	const led = new Map(turns.map((id, turn) => [id, turn]));
	// When its two ends are glued one after the other, a new connector makes Visio lead those at the first shape
	// before those at the second one. Where the line that was led last jumps, both ways must give the same.
	const [, second] = change.joined ?? [];
	if (second !== undefined && jumpRuleOf(sheets)?.over === 'last') {
		const late = new Map(sure.map(({ sheet, glue }) => [sheet.shape.id, glue.some(({ shapeId }) => shapeId === second)]));
		const crossed = (a: number, b: number): boolean => {
			const [one, two] = [a, b].map((id) => plans.get(id)?.path ?? nearOf.get(id)?.path);
			return !!one && !!two && vsdPathsCross(one, two);
		};
		const isFirst = turns.filter((id) => late.get(id));
		for (const id of turns.filter((other) => !late.get(other))) {
			for (const other of isFirst) if (other < id && crossed(id, other)) for (const item of [id, other]) led.set(item, NaN);
		}
	}
	const routes: PlacedRoute[] = [];
	for (const { sheet, glue } of [...sure, ...doubtful]) {
		const { id } = sheet.shape;
		const { path, wake } = nearOf.get(id) ?? {};
		const next = others.get(id);
		if (wake === 'unsure') led.set(id, NaN);
		const isSettled = wake === 'unsure' || samePath(plans.get(id)?.path, next?.path);
		// Led anew or not, such a connector keeps the path that it has.
		if (wake && isSettled && next && !next.reason && samePath(next.path, path)) continue;
		if (wake && (wake === 'unsure' || !next || !isSettled)) {
			acceptVsdRoute(sheets, id, 'obstructed-connector');
			continue;
		}
		const plan = next ?? refuseRoute();
		routes.push(reroute(sheets, sheet, glue, lines, isSettled ? plan : { ...plan, reason: plan.reason ?? 'obstructed-connector' }, change));
	}
	placeVsdRoutes(sheets, routes, lines, led);
}

/** The first and the last bit of a path. */
function endsOfVsdPath(id: number, path: readonly VsdRoutePoint[]): VsdConnectorLine[] {
	const bit = (from: VsdRoutePoint, to: VsdRoutePoint): VsdConnectorLine => {
		const part = Math.min(1, STUB / Math.hypot(to.x - from.x, to.y - from.y));
		return { id, ends: [], path: [from, { x: from.x + (to.x - from.x) * part, y: from.y + (to.y - from.y) * part }], jumps: [] };
	};
	return [bit(path[0]!, path[1]!), bit(path.at(-1)!, path.at(-2)!)];
}

interface LedConnector {
	readonly sheet: VsdSheet;
	readonly glue: readonly VsdConnection[];
}

/** A plan for a connector that may have an end that is not glued; undefined where such a one is not known. */
function planFreeEnd(glue: readonly VsdConnection[], isNear: boolean, plan: () => PlannedRoute): PlannedRoute | undefined {
	if (glue.length === 2 || !isNear) return plan();
	try {
		return plan();
	} catch (error) {
		if (error instanceof VsdError) return undefined;
		throw error;
	}
}

interface NearConnector {
	readonly sheet: VsdSheet;
	readonly glue: readonly VsdConnection[];
	/** Its path on the page, if it can be read. */
	readonly path?: readonly VsdRoutePoint[];
	readonly wake: Exclude<VsdWake, 'stays'>;
}

/** Connectors that Visio leads anew, or may lead anew, because of a shape that they avoid. */
function nearConnectors(
	sheets: VsdPageSheets,
	{ before, after, beside, joined, joining, reordered, reach }: VsdAvoidedChange,
	others: ReadonlySet<number>,
): NearConnector[] {
	if (!before && !after && !beside && reordered === undefined) return [];
	// Which box counts for a part of a group showed no rule; none changed while the group was far away.
	const alone = [before, after, beside].every((place) => place?.alone !== false);
	const spacing = spacingOf(sheets);
	return sheets.shapes.flatMap(({ id, endpoints, kind }) => {
		if (!endpoints || kind === 'guide' || others.has(id)) return [];
		const sheet = sheets.get(id);
		if (!sheet.first(LAYOUT) && !sheet.master?.first(LAYOUT)) return [];
		const style = numberCell(sheets, id, 'ShapeRouteStyle') || numberCell(sheets, 0, 'RouteStyle');
		if (isHeedlessVsdStyle(style)) return [];
		// Visio leads no line around shapes whose type is another one, glued or not.
		if (!isLedType(sheets, id)) return [];
		const { toPage } = vsdPlaceOf(sheets, sheet, false);
		const path = readVsdDrawnPath(sheet)?.path.map(({ x, y }) => toPage(x, y));
		// With these two values no shape on its way changes the path.
		const code = numberCell(sheets, id, 'ConFixedCode');
		const glue = readVsdGlue(sheet);
		// A new connector at a shape makes Visio lead all lines anew that end there.
		const isShared = isRightAngledVsdStyle(style) && (reordered === undefined ? glue.some(({ shapeId }) => !!joined?.has(shapeId))
			: id === reordered) && !KEEP_CODES.has(code);
		if (path && (code === 2 || code === 3)) return [];
		const wakes = !path ? [] : code !== 1 ? [vsdWakeOf(path, before?.box, after?.box, spacing, reach), vsdWakeOf(path, undefined, beside?.box, spacing)]
			// Of the shapes that get a connector only those count that lines did not avoid before.
			// If one of them moved there before, Visio leads the line anew now; if it always was there, it does not.
			: joined ? [joining?.some(({ box }) => vsdWakeOf(path, undefined, box, spacing) !== 'stays') ? 'unsure' : 'stays'] : [wakeOfKeptVsdLine(path, before?.box, after?.box, spacing)];
		const wake = !path || (wakes.includes('unsure') && !wakes.includes('wakes')) ? 'unsure' : wakes.includes('wakes') || isShared ? 'wakes' : 'stays';
		if (wake === 'stays') return [];
		if (glue.length < 2 && path && before && staysWithoutVsdShape(path, glue.length, before.box, after?.box, spacing)) return [];
		const usual = alone && !parentOf(sheets, sheet) && (FREE_CODES.has(code) || code === 1);
		return [{ sheet, glue, ...(path ? { path } : {}), wake: usual ? wake : 'unsure' }];
	});
}

/** Box around a shape on the page, now or as it was read. */
function boxOf(sheets: VsdPageSheets, sheet: VsdSheet, stored: boolean): VsdShapeBox {
	const { width, height, toPage } = vsdPlaceOf(sheets, sheet, stored);
	const corners = [toPage(0, 0), toPage(width, 0), toPage(0, height), toPage(width, height)];
	const [xs, ys] = [corners.map(({ x }) => x), corners.map(({ y }) => y)];
	const [origin, across, above] = corners as [VsdRoutePoint, VsdRoutePoint, VsdRoutePoint];
	const isUpright = across.y === origin.y && above.x === origin.x && across.x > origin.x && above.y > origin.y;
	const bare = bareVsdSides(width, height, isUpright);
	const box = { left: Math.min(...xs), right: Math.max(...xs), bottom: Math.min(...ys), top: Math.max(...ys) };
	return bare ? { ...box, bare } : box;
}

function sameValues(a: readonly number[], b: readonly number[]): boolean {
	return a.length === b.length && a.every((value, i) => Math.abs(value - b[i]!) < SAME);
}

const refuseRoute = (): never => {
	throw new VsdError('glued-connector');
};

/** Place of the shape's own coordinates on the page, now or as it was read. */
export function vsdPlaceOf(sheets: VsdPageSheets, sheet: VsdSheet, stored: boolean) {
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

/** What an end of a connector is glued to, as its router sees it. */
function targetOf(
	sheets: VsdPageSheets,
	{ shapeId, pointIndex }: VsdConnection,
	stored: boolean,
): VsdRouteTarget {
	const sheet = sheets.get(shapeId);
	const place = vsdPlaceOf(sheets, sheet, stored);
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
	// The other points do not matter to a connector that is glued to one of them.
	const outline = readVsdOutline(sheet, pointIndex === undefined);
	if (pointIndex !== undefined) {
		const at = { section: POINT_SECTION, row: pointIndex };
		const point = toPage(sheet.read({ ...at, cell: 0 }), sheet.read({ ...at, cell: 1 }));
		const gaps = { B: point.y - box.bottom, R: box.right - point.x, T: box.top - point.y, L: point.x - box.left };
		const sides = (Object.keys(gaps) as (keyof typeof gaps)[]).filter((side) => Math.abs(gaps[side]) < SAME);
		const level = corners.every(({ x, y }) =>
			(Math.abs(x - box.left) < SAME || Math.abs(x - box.right) < SAME) && (Math.abs(y - box.bottom) < SAME || Math.abs(y - box.top) < SAME));
		const isInside = Object.values(gaps).every((gap) => gap > SAME);
		const direction = { x: Number(sheet.read({ ...at, cell: 2 })), y: Number(sheet.read({ ...at, cell: 3 })) };
		const isLed = !!(direction.x || direction.y);
		const [origin, tip] = [toPage(0, 0), toPage(direction.x, direction.y)];
		const side = isLed ? sideOfVsdDirection({ x: tip.x - origin.x, y: tip.y - origin.y })
			: sides.length === 1 ? sides[0] : undefined;
		const isUsual = !group && level && outline && (isLed ? side && (isInside || sides.length === 1) : side || isInside);
		return {
			box: boxAround([point]), outline: { corners: [] }, upright: true, group, exact: false,
			...(isUsual ? { at: { box, point, ...(side ? { side } : {}) } } : {}),
		};
	}
	const [first, second] = corners as [VsdRoutePoint, VsdRoutePoint];
	const turned = Math.abs(first.x - second.x) > EPSILON && Math.abs(first.y - second.y) > EPSILON;
	const exact = !!outline && width > 0 && height > 0;
	if (outline?.kind === 'pinned') {
		// Points that a turned shape carries along do not lie in the middle of the box around it.
		return { box, outline: { corners }, upright: !turned, group, pinned: true, exact: exact && !turned };
	}
	const centre = corner(0, 0);
	/** A step in shares of the size, as a step on the page. */
	const step = ({ x, y }: VsdRoutePoint): VsdRoutePoint => {
		const end = corner(x, y);
		return { x: end.x - centre.x, y: end.y - centre.y };
	};
	if (outline?.kind === 'ellipse') {
		const axes = [step({ x: 0.5, y: 0 }), step({ x: 0, y: 0.5 })] as const;
		return { box, outline: { centre: corner(0.5, 0.5), axes }, upright: false, group, exact };
	}
	if (outline?.kind === 'polygon') {
		const shape = outline.corners.map(([x, y]) => corner(x, y));
		const arcs = outline.arcs.map(
			(arc) => arc && { ...arc, centre: corner(arc.centre.x, arc.centre.y), u: step(arc.u), v: step(arc.v) },
		);
		return { box, outline: { corners: shape, arcs }, upright: false, group, exact };
	}
	const parts = group && outline?.kind === 'box' ? partsOf(sheets, shapeId, stored) : undefined;
	// A part that fills the group stands for it, turned or not. Others were measured in groups that are not turned.
	const isFilled = parts?.some((part) => part.plain && part.corners.every((point, i) => samePath([point], [corners[i]!])));
	if (!parts || isFilled) return { box, outline: { corners }, upright: !turned, group, exact };
	return { box, outline: { corners }, upright: !turned, group, exact: exact && !turned, parts };
}

/** The shapes in a group. */
function partsOf(
	sheets: VsdPageSheets,
	groupId: number,
	stored: boolean,
): (VsdRoutePart & { readonly plain: boolean; readonly corners: readonly VsdRoutePoint[] })[] {
	return sheets.shapes.filter(({ parentId }) => parentId === groupId).map(({ id, kind }) => {
		const sheet = sheets.get(id);
		const box = boxOf(sheets, sheet, stored);
		const plain = kind !== 'guide' && kind !== 'group' && !sheet.isOneDimensional() && readVsdOutline(sheet, false)?.kind === 'box';
		const { width, height, toPage } = vsdPlaceOf(sheets, sheet, stored);
		const corners = [toPage(0, 0), toPage(width, 0), toPage(width, height), toPage(0, height)];
		const [from, to] = corners as [VsdRoutePoint, VsdRoutePoint];
		const isUpright = Math.abs(from.x - to.x) < SAME || Math.abs(from.y - to.y) < SAME;
		return { box, upright: plain && isUpright, plain, corners };
	});
}

/** Room that the page wants around shapes and lines. The scale of the page does not change it. */
function spacingOf(sheets: VsdPageSheets): VsdRouteSpacing {
	const pair = (name: string): VsdRoutePoint => ({
		x: numberCell(sheets, 0, `${name}X`),
		y: numberCell(sheets, 0, `${name}Y`),
	});
	return { lineToNode: pair('LineToNode'), blockSize: pair('BlockSize'), avenueSize: pair('AvenueSize') };
}

function numberCell(sheets: VsdPageSheets, shapeId: number, name: string): number {
	return Number(readVsdNamedCell(sheets, shapeId, name).value);
}

/** Shapes that a connector is glued to. The trigger in a shape stays when the glue is taken off. */
function gluedShapes(sheets: VsdPageSheets, joined: ReadonlySet<number> = new Set()): Set<number> {
	const glued = sheets.shapes.flatMap(({ id, endpoints, kind }) =>
		endpoints && kind !== 'guide' ? readVsdGlue(sheets.get(id)).map(({ shapeId }) => shapeId) : []);
	return new Set([...joined, ...glued]);
}

function objectTypeOf(sheets: VsdPageSheets, id: number): number {
	try {
		return numberCell(sheets, id, 'ObjType');
	} catch (error) {
		// A drawing that was not made by Visio can lack the page that supplies the cell.
		if (!(error instanceof VsdError) || error.reason !== 'missing-cell') throw error;
		return 0;
	}
}

/** Whether `ObjType` lets Visio lead a line. It stays so where the drawing lacks the cell. */
function isLedType(sheets: VsdPageSheets, id: number): boolean {
	try {
		const type = numberCell(sheets, id, 'ObjType');
		return type !== 0 && type !== 1;
	} catch (error) {
		if (!(error instanceof VsdError) || error.reason !== 'missing-cell') throw error;
		return true;
	}
}

/** Whether Visio leads connectors around a shape: it does so while a connector is glued to it. */
function isObstacle(sheets: VsdPageSheets, sheet: VsdSheet, glued: ReadonlySet<number>): boolean {
	const type = objectTypeOf(sheets, sheet.shape.id);
	return type === 0 ? glued.has(sheet.shape.id) : !!(type & 1);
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
	/** Visio does not choose it: it is the path from before, made longer. */
	readonly isKept?: true;
}

interface AvoidedShape {
	readonly id: number;
	readonly box: VsdShapeBox;
	readonly owners: readonly number[];
	/** Visio leads only a connector around it that takes more than one bend anyway. */
	readonly isPassed?: true;
}

/** Shapes of the page that connectors are led around. */
function avoidedShapes(sheets: VsdPageSheets, stored: boolean, joined?: ReadonlySet<number>): AvoidedShape[] {
	const glued = gluedShapes(sheets, joined);
	return sheets.shapes.flatMap(({ id, kind }) => {
		if (kind === 'guide') return [];
		const sheet = sheets.get(id);
		if (sheet.isOneDimensional()) return [];
		const place = () => ({ id, box: boxOf(sheets, sheet, stored), owners: ownersOf(sheets, id) });
		if (isObstacle(sheets, sheet, glued)) return [place()];
		return objectTypeOf(sheets, id) === 0 && !parentOf(sheets, sheet) ? [{ ...place(), isPassed: true as const }] : [];
	});
}

/** Half the distance that lines keep from each other. */
const LINE_ROOM = 1 / 16;

/** Path between the shapes that a connector is glued to, on the page. */
export function planVsdRoute(
	sheets: VsdPageSheets,
	glue: readonly VsdConnection[],
	connectorId: number | undefined,
	stored: boolean,
	/** Connectors of the page whose lines are known. */
	lines: readonly VsdConnectorLine[] = [],
	/** What is or was different from the drawing. */
	{ gone, added, joined, avoided }: Pick<VsdAvoidedChange, 'added' | 'joined'> & {
		readonly gone?: VsdAvoidedPlace;
		/** `avoidedShapes` of the page, where it is asked for many connectors. */
		readonly avoided?: readonly AvoidedShape[];
	} = {},
): PlannedRoute {
	const begin = glue.find((item) => item.end === 'begin');
	const end = glue.find((item) => item.end === 'end');
	if (begin && end && begin.shapeId === end.shapeId) return refuseRoute();
	const own = connectorId === undefined ? 0 : numberCell(sheets, connectorId, 'ShapeRouteStyle');
	const style = own || numberCell(sheets, 0, 'RouteStyle');
	const isSingle = !begin || !end;
	const target = (item: VsdConnection | undefined, cell: number): VsdRouteTarget =>
		item ? targetOf(sheets, item, stored) : freeTargetOf(sheets, connectorId, cell);
	const [from, to] = [target(begin, 0), target(end, 2)];
	if (isSingle && (from.pinned || to.pinned)) return refuseRoute();
	const ends = glue.map(({ shapeId }) => shapeId);
	const spacing = spacingOf(sheets);
	const others = isRightAngledVsdStyle(style)
		? lines.filter(({ id }) => id !== connectorId)
		: [];
	const paths = others.map(({ path }) => path);
	const taken = new Set(ends.flatMap((id) => [id, ...ownersOf(sheets, id)]));
	const found = (avoided ?? avoidedShapes(sheets, stored, joined)).filter(({ id, owners }) =>
		!taken.has(id) && !added?.has(id)
		// A part of a group is avoided by itself, beside another part that is joined too. The parts of a joined group are not.
		&& !owners.some((owner) => ends.includes(owner) || added?.has(owner)));
	const obstacles = found.filter(({ isPassed }) => !isPassed).map(({ box }) => vsdObstacle(box, paths));
	const passed = found.filter(({ isPassed }) => isPassed).map(({ box }) => vsdObstacle(box, paths));
	if (gone) (gone.isPassed ? passed : obstacles).push(vsdObstacle(gone.box, paths));
	// Beside a line that ends at one of the same shapes a straight connector keeps half the distance of lines.
	const pieces = others.flatMap((line) => {
		const isShared = line.ends.some((id) => ends.includes(id));
		return vsdPathBoxes(line.path).map((box) => (isShared ? { ...box, room: LINE_ROOM } : box));
	});
	/** A joined shape with the places where other connectors leave it. */
	const leftBy = (end: VsdRouteTarget): VsdRouteTarget => (end.at || end.free ? end : { ...end, box: vsdObstacle(end.box, paths) });
	const route = vsdRoutePast(leftBy(from), leftBy(to), style, obstacles, passed, spacing, pieces);
	// In tree and flowchart styles other connectors change the way to an end that is not glued. No rule for that was found.
	// Between right angles they change where it leaves a whole shape.
	const isTurned = isSingle && !isPlainVsdLine(style) && !!route?.known && turnsLooseVsdEnd(route.path, from, to, isRightAngledVsdStyle(style), [
		...others.flatMap(({ path, ends: joined }) => extentOf(path, joined.length)),
		...unknownLines(sheets, new Set([connectorId, ...lines.map(({ id }) => id)]), ends),
	]);
	if (route?.known && !isTurned) return { path: route.path };
	if (route?.known) return { path: route.path, reason: 'obstructed-connector' };
	const reason: Reason = route?.obstructed ? 'obstructed-connector' : 'glued-connector';
	return { path: (route ?? vsdSimpleRoute(from, to)).path, reason };
}

/** Whether other connectors may change the way to an end that is not glued. */
function turnsLooseVsdEnd(path: readonly VsdRoutePoint[], from: VsdRouteTarget, to: VsdRouteTarget, isRightAngled: boolean, pieces: readonly VsdBox[]): boolean {
	if (!isRightAngled) return isVsdRouteBeside(path, [from.box, to.box], pieces);
	const whole = from.free ? to : from;
	return !whole.at && isVsdSideCrossed(path, whole.box, whole === from, pieces);
}

/** Where a connector may run. One with an end that is not glued can turn within its corners. */
function extentOf(path: readonly VsdRoutePoint[], glued: number): VsdBox[] {
	const boxes = vsdPathBoxes(path);
	return glued === 2 || !boxes.length ? boxes : [boxes.reduce((a, b) => ({
		left: Math.min(a.left, b.left), right: Math.max(a.right, b.right), bottom: Math.min(a.bottom, b.bottom), top: Math.max(a.top, b.top),
	}))];
}

/** Where connectors run that do not take part in the rules for lanes, such as those with an end that is not glued. One that
 * is joined to the same shape moves with it, so it may be anywhere. */
function unknownLines(sheets: VsdPageSheets, known: ReadonlySet<number | undefined>, ends: readonly number[]): VsdBox[] {
	return sheets.shapes.flatMap(({ id, endpoints, kind }) => {
		if (!endpoints || kind === 'guide' || known.has(id)) return [];
		const sheet = sheets.get(id);
		const glue = readVsdGlue(sheet);
		// One between two shapes is led later, and does not count before.
		if (glue.some(({ shapeId }) => ends.includes(shapeId))) return glue.length === 2 ? [] : [{ left: -Infinity, right: Infinity, bottom: -Infinity, top: Infinity }];
		const { width = 0, height = 0 } = sheet.shape.transform ?? {};
		const { toPage } = vsdPlaceOf(sheets, sheet, true);
		const path = (readVsdDrawnPath(sheet)?.path ?? [{ x: 0, y: 0 }, { x: width, y: height }]).map(({ x, y }) => toPage(x, y));
		return extentOf(path, glue.length);
	});
}

/** The place of an end that is not glued. */
function freeTargetOf(sheets: VsdPageSheets, connectorId: number | undefined, cell: number): VsdRouteTarget {
	const sheet = connectorId === undefined ? refuseRoute() : sheets.get(connectorId);
	if (parentOf(sheets, sheet)) return refuseRoute();
	const at = { section: VSD_OBJECT_SECTION, row: VSD_ROW_ENDPOINTS };
	const [x, y] = [Number(sheet.read({ ...at, cell })), Number(sheet.read({ ...at, cell: cell + 1 }))];
	const box = { left: x, right: x, bottom: y, top: y };
	return { box, outline: { corners: [] }, upright: true, group: false, exact: true, free: true };
}

function samePath(a: readonly VsdRoutePoint[] | undefined, b: readonly VsdRoutePoint[] | undefined): boolean {
	return !!a && !!b && sameValues(a.flatMap(({ x, y }) => [x, y]), b.flatMap(({ x, y }) => [x, y]));
}

/** A connector between two shapes of the page with upright and level lines, as it is drawn. */
export interface VsdConnectorLine extends VsdDrawnPath {
	readonly id: number;
	readonly ends: readonly number[];
}

/** Connectors whose lines take part in the rules for lanes and crossings. */
export function vsdConnectorLines(sheets: VsdPageSheets): VsdConnectorLine[] {
	const usual = [['LineToLineX', 0.125], ['LineToLineY', 0.125]] as const;
	const has = (id: number, cells: readonly (readonly [string, number])[]): boolean =>
		cells.every(([name, value]) => Math.abs(numberCell(sheets, id, name) - value) < 1e-4);
	const candidates = sheets.shapes.filter(({ endpoints, kind, parentId }) =>
		endpoints && kind !== 'guide' && !sheets.shapes.some(({ id }) => id === parentId));
	if (!candidates.length || !has(0, usual) || !jumpRuleOf(sheets)) return [];
	return candidates.flatMap(({ id }) => {
		const sheet = sheets.get(id);
		if (!sheet.first(LAYOUT) && !sheet.master?.first(LAYOUT)) return [];
		const ends = readVsdGlue(sheet).map(({ shapeId }) => shapeId);
		const plain = [['ConLineJumpCode', 0], ['ConLineJumpStyle', 0], ['ConLineJumpDirX', 0]] as const;
		if (ends.length !== 2 || !has(id, plain)) return [];
		const style = numberCell(sheets, id, 'ShapeRouteStyle') || numberCell(sheets, 0, 'RouteStyle');
		const drawn = isRightAngledVsdStyle(style) ? readVsdDrawnPath(sheet) : undefined;
		if (!drawn || !isRightAngledVsdPath(drawn.path)) return [];
		const { toPage } = vsdPlaceOf(sheets, sheet, false);
		const place = (points: readonly VsdRoutePoint[]) => points.map(({ x, y }) => toPage(x, y));
		const path = place(drawn.path);
		return isRightAngledVsdPath(path) ? [{ id, ends, path, jumps: drawn.jumps.map((jump) => ({ ...jump, ...toPage(jump.x, jump.y) })) }] : [];
	});
}

/** How lines of the page jump over each other, if that is known. */
function jumpRuleOf(sheets: VsdPageSheets): VsdJumpRule | undefined {
	const rule = readVsdJumpRule((name) => numberCell(sheets, 0, name));
	const ordered = rule?.over !== 'front' && rule?.over !== 'back';
	return ordered || sheets.page.topLevelShapeIds ? rule : undefined;
}

/** Turn of each connector that Visio leads in one edit. NaN where it may stay as it is. */
export type VsdLedOrder = ReadonlyMap<number, number>;

/** Whether a line was led after another one; undefined where that is not known. For lines that stay as they
 * were, `before` says it: the later one has the jumps. */
function isLedLater(
	rule: VsdJumpRule,
	id: number,
	other: number,
	before: readonly VsdConnectorLine[],
	led: VsdLedOrder,
): boolean | undefined {
	if (led.has(id) || led.has(other)) {
		const [own, its] = [led.get(id) ?? -1, led.get(other) ?? -1];
		return own > its ? true : own < its ? false : undefined;
	}
	const [one, two] = [id, other].map((item) => before.find((line) => line.id === item));
	if (!one || !two) return undefined;
	const jumps = (over: VsdConnectorLine, under: VsdConnectorLine): boolean => {
		const all = vsdJumps(over.path, [{ path: under.path, inFront: false }], rule);
		return all.length > 0 && areJumpsDrawn(all, over.jumps);
	};
	const [first, second] = [jumps(one, two), jumps(two, one)];
	return first === second ? undefined : first;
}

/** Whether a line crosses one that was led in the same edit, and it is not known which of the two was later. */
function isTurnUnknown(
	sheets: VsdPageSheets,
	{ id, path }: Pick<VsdConnectorLine, 'id' | 'path'>,
	lines: readonly VsdConnectorLine[],
	led: VsdLedOrder,
): boolean {
	const rule = jumpRuleOf(sheets);
	return rule?.over === 'last' && lines.some((line) =>
		line.id !== id && (led.has(id) || led.has(line.id)) &&
		isLedLater(rule, id, line.id, [], led) === undefined && vsdPathsCross(path, line.path));
}

const PLACES = new WeakMap<readonly number[], ReadonlyMap<number, number>>();
/** The place of each shape in the order of the page. */
function placesOf(order: readonly number[]): ReadonlyMap<number, number> {
	const known = PLACES.get(order);
	if (known) return known;
	const places = new Map(order.map((id, i) => [id, i]));
	PLACES.set(order, places);
	return places;
}

/** Places where a line jumps over others. A connector that is not on the page yet comes in front. */
function jumpsOver(
	sheets: VsdPageSheets,
	{ id, path }: Pick<VsdConnectorLine, 'id' | 'path'>,
	lines: readonly VsdConnectorLine[],
	/** The lines before they were led. */
	before: readonly VsdConnectorLine[] = lines,
	led: VsdLedOrder = new Map(),
): VsdLineJump[] {
	const rule = jumpRuleOf(sheets);
	if (rule?.over === 'last') {
		const under = lines.filter((line) => line.id !== id && isLedLater(rule, id, line.id, before, led));
		return vsdJumps(path, under.map((line) => ({ path: line.path, inFront: false })), rule);
	}
	const order = placesOf(sheets.page.topLevelShapeIds ?? []);
	const place = (shape: number): number => order.get(shape) ?? order.size;
	const others = lines.filter((line) => line.id !== id)
		.map((line) => ({ path: line.path, inFront: place(line.id) > place(id) }));
	return rule ? vsdJumps(path, others, rule) : [];
}

/** Whether the arcs of a line are what Visio draws. By the order of lines it draws none again once the
 * drawing was saved, so a line can have fewer. */
function hasUsualJumps(
	sheets: VsdPageSheets,
	line: VsdConnectorLine,
	lines: readonly VsdConnectorLine[],
): boolean {
	const all = jumpsOver(sheets, line, lines);
	const rule = jumpRuleOf(sheets);
	const unsettled = rule?.over === 'last' && lines.some(({ id, path }) =>
		id !== line.id && isLedLater(rule, line.id, id, lines, new Map()) === undefined && vsdPathsCross(line.path, path));
	if (unsettled) return false;
	return losesJumps(sheets) ? areJumpsAmong(line.jumps, all) : sameJumps(line.jumps, all);
}

/** Whether Visio draws the lines of this page without arcs when it draws them again. */
function losesJumps(sheets: VsdPageSheets): boolean {
	const over = jumpRuleOf(sheets)?.over;
	return (over === 'front' || over === 'back') && !isVsdLineOrderKnown(sheets.page.id);
}

/** Report a path that Visio may not choose, or refuse it. */
export function acceptVsdRoute(sheets: VsdPageSheets, connectorId: number, reason: Reason | undefined): void {
	if (reason && !allowsSimpleVsdRoutes()) throw new VsdError(reason);
	reportVsdRoute(sheets.page.id, connectorId, reason);
}

/** The path of a connector that Visio does not lead anew, after one of its shapes moved; undefined where it is not known. */
function keptPath(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	glue: readonly VsdConnection[],
	drawn: readonly VsdRoutePoint[],
	code: number,
): VsdRoutePoint[] | 'led' | undefined {
	if (glue.length !== 2 || glue[0]!.shapeId === glue[1]!.shapeId) return undefined;
	const own = vsdPlaceOf(sheets, sheet, false);
	const path = drawn.map(({ x, y }) => own.toPage(x, y));
	if (!isRightAngledVsdPath(path)) return undefined;
	const steps: { end: 'begin' | 'end'; step: VsdRoutePoint }[] = [];
	for (const { end, shapeId } of glue) {
		const cornersOf = (stored: boolean): VsdRoutePoint[] => {
			const { width, height, toPage } = vsdPlaceOf(sheets, sheets.get(shapeId), stored);
			return [toPage(0, 0), toPage(width, 0), toPage(0, height)];
		};
		const [was, is] = [cornersOf(true), cornersOf(false)];
		const step = { x: is[0]!.x - was[0]!.x, y: is[0]!.y - was[0]!.y };
		// Only shapes that keep their size and turn were measured.
		if (!is.every(({ x, y }, i) => Math.abs(x - was[i]!.x - step.x) < EPSILON && Math.abs(y - was[i]!.y - step.y) < EPSILON)) return undefined;
		if (Math.abs(step.x) > EPSILON || Math.abs(step.y) > EPSILON) steps.push({ end, step });
	}
	if (steps.length !== 1) return undefined;
	const [{ end, step }] = steps as [(typeof steps)[number]];
	const kept = stretchVsdPath(path, end, step);
	if (code === KEEP_ALWAYS) return kept;
	const isKept = isVsdPathKept(path, kept, end, glue.some(({ pointIndex }) => pointIndex !== undefined));
	if (!isKept || code !== 1) return isKept ? kept : isKept === false ? 'led' : undefined;
	// The shape counts as one that comes near the rest of the path, too.
	const shape = sheets.get(glue.find((item) => item.end === end)!.shapeId);
	const rest = end === 'begin' ? path.slice(1) : path.slice(0, -1);
	if (rest.length < 3) return kept;
	const wake = wakeOfKeptVsdLine(rest, boxOf(sheets, shape, true), boxOf(sheets, shape, false), spacingOf(sheets));
	return wake === 'stays' ? kept : wake === 'wakes' ? 'led' : undefined;
}

/** Formulas of the ends of a connector: null where an end is loose, undefined for one of another kind. */
function endFormulas(sheet: VsdSheet, glue: readonly VsdConnection[]): Parameters<typeof vsdRouteRecords>[2] {
	const data = vsdChunkData(sheet.block.bytes, sheet.first(ENDPOINTS) ?? refuseRoute());
	const { formulas } = readVsdRecordLinks(ENDPOINTS, data)!;
	return [0, 1, 2, 3].map((cell) => {
		const formula = formulas.find((item) => item.cell === cell);
		if (!glue.some(({ end }) => end === (cell < 2 ? 'begin' : 'end'))) return null;
		return formula && gluePoint(formula.bytes) ? formula.bytes : undefined;
	});
}

/** Whether a connector has the formulas that Visio's router writes, and a path of straight lines. */
function isUsualVsdConnector(sheets: VsdPageSheets, sheet: VsdSheet, glue: readonly VsdConnection[]): boolean {
	const shown = readVsdDrawnPath(sheet);
	if (!shown || parentOf(sheets, sheet)) return false;
	const glued = endFormulas(sheet, glue);
	return [TRANSFORM, ENDPOINTS].every((type) =>
		hasUsualFormulas(type, vsdChunkData(sheet.block.bytes, sheet.first(type) ?? refuseRoute()), sheet.shape.id, shown.path, glued));
}

/** The path of a connector that Visio does not lead anew when its shape moves, made longer; 'led' where it does so
 * after all, and undefined where that is not known. */
function keptRoute(sheets: VsdPageSheets, sheet: VsdSheet, glue: readonly VsdConnection[]): PlannedRoute | 'led' | undefined {
	const code = numberCell(sheets, sheet.shape.id, 'ConFixedCode');
	if (!KEEP_CODES.has(code)) return 'led';
	if (!isUsualVsdConnector(sheets, sheet, glue)) return undefined;
	const path = keptPath(sheets, sheet, glue, readVsdDrawnPath(sheet)!.path, code);
	return path && path !== 'led' ? { path, isKept: true } : path;
}

/** The path that Visio leads a connector along. */
function chooseVsdPath(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	glue: readonly VsdConnection[],
	among: readonly VsdConnectorLine[],
	avoided: readonly AvoidedShape[],
	/** Another shape came near it, and those that it joins stay where they are. */
	isNear: boolean,
): PlannedRoute {
	const plan = planVsdRoute(sheets, glue, sheet.shape.id, false, among, { avoided });
	const isSure = isNear || keptRoute(sheets, sheet, glue) === 'led';
	return isSure ? plan : { ...plan, reason: plan.reason ?? 'glued-connector' };
}

/** Move a line that Visio does not lead with its ends. False where it is not known where these go. */
function moveUnledLine(sheets: VsdPageSheets, sheet: VsdSheet, glue: readonly VsdConnection[]): boolean {
	const { id } = sheet.shape;
	const [begin, end] = (['begin', 'end'] as const).map((side) => glue.find((item) => item.end === side));
	if (!begin || !end || begin.shapeId === end.shapeId || numberCell(sheets, id, 'WalkPreference') !== 0) return false;
	if (!isUsualVsdConnector(sheets, sheet, glue) || readVsdDrawnPath(sheet)!.jumps.length) return false;
	const [from, to] = [targetOf(sheets, begin, false), targetOf(sheets, end, false)];
	const boxOfEnd = ({ box, at, group, exact, upright, pinned, parts }: VsdRouteTarget): VsdBox | undefined =>
		at?.box ?? (exact && upright && !group && !pinned && !parts ? box : undefined);
	const [a, b] = [boxOfEnd(from), boxOfEnd(to)];
	if (!a || !b) return false;
	const [first, last] = [from.at?.point ?? vsdFacingEnd(a, b), to.at?.point ?? vsdFacingEnd(b, a)];
	if (!first || !last) return false;
	const shown = readVsdDrawnPath(sheet)!.path;
	const [head, tail] = [shown[0]!, shown.at(-1)!];
	const usual = vsdRouteRecords(id, [head, tail]).size;
	const thin = {
		...(usual.x !== tail.x - head.x ? { x: usual.x } : {}),
		...(usual.y !== tail.y - head.y ? { y: usual.y } : {}),
	};
	const patch = (type: number, values: readonly number[]): void => {
		const own = sheet.first(type)!;
		const record = new Uint8Array(vsdChunkData(sheet.block.bytes, own));
		values.forEach((value, cell) => dataView(record).setFloat64(cell * 9 + 1, value, true));
		sheet.replace(own, record);
	};
	// Whether other lines get or lose a jump over it was not measured.
	const isAlone = (): boolean => {
		const lines = vsdConnectorLines(sheets);
		const own = lines.find((line) => line.id === id);
		return sheets.shapes.every((shape) => {
			if (!shape.endpoints || shape.kind === 'guide' || shape.id === id) return true;
			const other = lines.find((line) => line.id === shape.id);
			return !!own && !!other && !vsdPathsCross(own.path, other.path);
		});
	};
	if (!isAlone()) return false;
	patch(TRANSFORM, vsdUnledTransform(first, last, thin));
	patch(ENDPOINTS, [first.x, first.y, last.x, last.y]);
	return isAlone();
}

/** Lead a connector to where its shapes are now, along the path that was chosen. */
function reroute(
	sheets: VsdPageSheets,
	sheet: VsdSheet,
	glue: readonly VsdConnection[],
	lines: readonly VsdConnectorLine[],
	after: PlannedRoute,
	change: VsdAvoidedChange,
): PlacedRoute {
	const { id } = sheet.shape;
	const { before: left, after: entered, added } = change;
	const was = { ...(left && !entered ? { gone: left } : {}), ...(added ? { added } : {}) };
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
	const shown = readVsdDrawnPath(sheet);
	const drawn = shown ? shown.path.flatMap(({ x, y }) => [x, y]) : [NaN];
	const line = lines.find((item) => item.id === id);
	// Ends at a connection point keep the formula that holds them there.
	const glued = endFormulas(sheet, glue);
	// Where the ends of a line of another type go when its shape moves was not measured.
	let reason = after.reason ?? (isLedType(sheets, id) ? undefined : 'glued-connector');
	let label: VsdRoutePoint | undefined;
	const code = numberCell(sheets, id, 'ConFixedCode');
	// Visio leads it anew whatever path it has, one that was made by hand or by another program too.
	if (!((FREE_CODES.has(code) || KEEP_CODES.has(code)) && isUsualVsdConnector(sheets, sheet, glue))) try {
		// The path is Visio's to choose only while it is the one that Visio chose before.
		const before = planVsdRoute(sheets, glue, id, true, lines, was);
		const old = vsdRouteRecords(id, before.path, glued);
		const same =
			!before.reason &&
			!parentOf(sheets, sheet) &&
			(line ? hasUsualJumps(sheets, line, lines) : !shown?.jumps.length) &&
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
	// Once Visio led it anew, it goes on doing so.
	if (KEEP_CODES.has(code) && !after.isKept && !reason) storeVsdNamedFormula(sheets, id, 'ConFixedCode', '6');
	return {
		connectorId: id,
		path: after.path,
		ends: glue.map((item) => item.shapeId),
		glue,
		points: next.points,
		size: next.size,
		...(reason ? { reason } : {}),
	};
}

/** Draw a connector's path anew. */
function drawPath(
	sheet: VsdSheet,
	points: readonly VsdRoutePoint[],
	jumps: readonly VsdLineJump[],
	/** Width and height of the connector. */
	size: VsdRoutePoint,
): void {
	const { bytes } = sheet.block;
	const [list] = sheet.geometryLists();
	const rows = list ? sheet.children(list) : [];
	const flags = rows.find((row) => row.type === FLAGS);
	if (!list || !flags) return refuseRoute();
	const first = sheet.nextPointList;
	const { geometry, data } = vsdPathList(list.id, list.level, vsdChunkData(bytes, flags), points, jumps, size, first);
	sheet.splice({ offset: list.offset, remove: rows.at(-1)!.end - list.offset, insert: geometry });
	sheet.setPointLists(data);
}

/** Middle of a stored path, given as x and y in turn. */
function vsdPathMiddle(values: readonly number[]): VsdRoutePoint | undefined {
	const points = values.flatMap((x, i) => (i % 2 ? [] : [{ x, y: values[i + 1]! }]));
	return points.length > 1 ? vsdRouteRecords(0, points).middle : undefined;
}

/** Whether a record of a connector has the formulas that Visio's router writes, whatever its path is. */
function hasUsualFormulas(type: number, data: Uint8Array, id: number, path: readonly VsdRoutePoint[], glued: Parameters<typeof vsdRouteRecords>[2]): boolean {
	const usual = vsdRouteRecords(id, path, glued);
	return describeRecord(type, data) === describeRecord(type, type === TRANSFORM ? usual.transform : usual.endpoints);
}

/** The formulas and readers of a record, in a fixed order. */
function describeRecord(type: number, data: Uint8Array): string {
	const links = readVsdRecordLinks(type, data)!;
	return JSON.stringify([
		...links.formulas.map(({ cell, bytes }) => `${cell}=${bytes.join()}`),
		...[...links.dependents].flatMap(([cell, entries]) =>
			entries.map((item) => `${cell}<${item.sheet}.${item.section}.${item.row}.${item.cell}`),
		),
	].sort());
}

/** Whether two records have the same numbers, formulas and readers, in any order. */
function sameRecord(type: number, a: Uint8Array, b: Uint8Array): boolean {
	const { layout } = readVsdRecordCells(type, a);
	const numbers = (data: Uint8Array): number[] =>
		layout.cells.flatMap((cell) => {
			if (!cell) return [];
			return [cell[1] === 8 ? dataView(data).getFloat64(cell[0], true) : data[cell[0]]!];
		});
	return sameValues(numbers(a), numbers(b)) && describeRecord(type, a) === describeRecord(type, b);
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
	readonly glue: readonly VsdConnection[];
	/** The path in the connector's own coordinates, for a connector that is on the page already. */
	readonly points?: readonly VsdRoutePoint[];
	/** The width and height of such a connector. */
	readonly size?: VsdRoutePoint;
}

/** Draw paths that were chosen, with arcs where they cross others. Refuses a path so near another
 * connector that Visio may draw it in another way. Gives the arcs of each path on the page. */
export function placeVsdRoutes(
	sheets: VsdPageSheets,
	routes: readonly PlacedRoute[],
	lines: readonly VsdConnectorLine[],
	led: VsdLedOrder = new Map(routes.map(({ connectorId }) => [connectorId, 0])),
): Map<number, readonly VsdLineJump[]> {
	const routeOf = new Map(routes.map((route) => [route.connectorId, route]));
	const style = (id: number): number =>
		(sheets.shapes.some((shape) => shape.id === id) && numberCell(sheets, id, 'ShapeRouteStyle')) ||
		numberCell(sheets, 0, 'RouteStyle');
	const before = new Map(lines.map((line) => [line.id, line]));
	const isLine = ({ connectorId, points }: PlacedRoute): boolean =>
		points ? before.has(connectorId) : isRightAngledVsdStyle(style(connectorId));
	// Every line as it is from now on.
	const after: VsdConnectorLine[] = [
		...lines.filter(({ id }) => !routeOf.has(id)),
		...routes.filter((route) => isLine(route) && isRightAngledVsdPath(route.path))
			.map(({ connectorId: id, ends, path }) => ({ id, ends, path, jumps: [] })),
	];
	const drawn = new Set(after.map(({ id }) => id));
	const rule = jumpRuleOf(sheets);
	const bare = losesJumps(sheets);
	const arcs = new Map<number, readonly VsdLineJump[]>();
	for (const route of routes) {
		const { connectorId, ends, glue, path, points, size } = route;
		const line = after.find(({ id }) => id === connectorId);
		const near = sheets.shapes.some((shape) => {
			if (shape.id === connectorId || ends.includes(shape.id)) return false;
			const other = after.find(({ id }) => id === shape.id);
			if (line && other && rule) return vsdPathsConflict(path, other.path, rule);
			const sheet = sheets.get(shape.id);
			if (parentOf(sheets, sheet) || shape.kind === 'guide' || !sheet.isOneDimensional()) return false;
			const moved = routeOf.get(shape.id);
			const boxes = moved ? vsdPathBoxes(moved.path) : [reach(sheet)];
			return boxes.some((box) => vsdRouteTouches(route, box, ROOM));
		});
		const jumps = line && !bare ? jumpsOver(sheets, line, after, lines, led) : [];
		const clear = !near && hasJumpRoom(jumps) && !(line && isTurnUnknown(sheets, line, after, led));
		acceptVsdRoute(sheets, connectorId, clear ? route.reason : 'obstructed-connector');
		const kept = clear ? jumps : [];
		arcs.set(connectorId, kept);
		if (!points || !size) continue;
		const [from, to] = [path[0]!, points[0]!];
		drawPath(sheets.get(connectorId), points,
			kept.map((jump) => ({ ...jump, x: jump.x - from.x + to.x, y: jump.y - from.y + to.y })), size);
	}
	for (const id of redrawCrossedLines(sheets, lines, after, new Set(routeOf.keys()), led)) {
		acceptVsdRoute(sheets, id, 'obstructed-connector');
	}
	return arcs;
}

/** Lines that stay where they are get arcs over new lines, and lose those over lines that moved or are gone.
 * Lines that are `led` in the same edit, or lose what held one of their ends, Visio draws again where they are.
 * Returns those of which it is not known what Visio draws; they stay as they are. */
function redrawCrossedLines(
	sheets: VsdPageSheets,
	lines: readonly VsdConnectorLine[],
	after: readonly VsdConnectorLine[],
	changed: ReadonlySet<number>,
	led: VsdLedOrder,
): number[] {
	const unknown: number[] = [];
	const bare = losesJumps(sheets);
	const moving = [lines, after].flatMap((all) => all.filter(({ id }) => changed.has(id) || led.has(id)));
	for (const line of lines) {
		if (changed.has(line.id)) continue;
		// Only lines that cross one of these, or did, can get other jumps.
		if (!led.has(line.id) && !moving.some(({ path }) => vsdPathsCross(line.path, path))) continue;
		// Visio draws a line again when it leads it or one that it crosses, or crossed.
		const isLed = (id: number): boolean => changed.has(id) || led.has(id);
		const drawnAgain = (): boolean => isLed(line.id) || [lines, after].some((all) =>
			all.some(({ id, path }) => isLed(id) && vsdPathsCross(line.path, path)));
		const [old, next] = bare
			? [line.jumps, drawnAgain() ? [] : line.jumps]
			: [jumpsOver(sheets, line, lines), jumpsOver(sheets, line, after, lines, led)];
		const isUnknown = isTurnUnknown(sheets, line, after, led) || (bare && [...led.values()].some(Number.isNaN));
		if (sameJumps(old, next) && (bare || !isUnknown)) continue;
		if (isUnknown || !hasUsualJumps(sheets, line, lines) || !hasJumpRoom(next)) {
			unknown.push(line.id);
			continue;
		}
		drawJumps(sheets, line, next);
	}
	return unknown;
}

/** Draw a line where it is, with other jumps. */
function drawJumps(sheets: VsdPageSheets, line: VsdConnectorLine, jumps: readonly VsdLineJump[]): void {
	const sheet = sheets.get(line.id);
	const { path } = readVsdDrawnPath(sheet)!;
	const [from, to] = [line.path[0]!, path[0]!];
	const { width, height } = sheet.shape.transform ?? refuseRoute();
	drawPath(sheet, path, jumps.map((jump) => ({ ...jump, x: jump.x - from.x + to.x, y: jump.y - from.y + to.y })), { x: width, y: height });
}

/** Lines whose jumps are not those that Visio draws, before a connector gets another place in the order of
 * the page; undefined where that order does not matter or the shape is no line of the page. */
export function unusualVsdLines(sheets: VsdPageSheets, connectorId: number): ReadonlySet<number> | undefined {
	const over = jumpRuleOf(sheets)?.over;
	if (over !== 'last' && over !== 'front' && over !== 'back') return undefined;
	const lines = vsdConnectorLines(sheets);
	if (!lines.some(({ id }) => id === connectorId)) return undefined;
	return new Set(lines.filter((line) => !hasUsualJumps(sheets, line, lines)).map(({ id }) => id));
}

/** Draw the jumps anew that a connector has over others and they over it, after it got another place in the
 * order of the page. */
export function orderVsdJumps(sheets: VsdPageSheets, connectorId: number, unusual: ReadonlySet<number>): void {
	const lines = vsdConnectorLines(sheets);
	const led: VsdLedOrder = new Map([[connectorId, 0]]);
	const own = lines.find(({ id }) => id === connectorId);
	for (const line of own ? lines : []) {
		if (line !== own && !vsdPathsCross(line.path, own!.path)) continue;
		const next = jumpsOver(sheets, line, lines, lines, led);
		if (sameJumps(line.jumps, next)) continue;
		if (unusual.has(line.id) || !hasJumpRoom(next)) reportVsdRoute(sheets.page.id, line.id, 'obstructed-connector');
		else drawJumps(sheets, line, next);
	}
}

/** Change the arcs of the lines that stay, before shapes and connectors are deleted. */
export function clearVsdJumpsOver(sheets: VsdPageSheets, gone: ReadonlySet<number>): void {
	const lines = vsdConnectorLines(sheets);
	const released = lines.filter(({ id, ends }) => !gone.has(id) && ends.some((end) => gone.has(end)));
	const left = lines.filter(({ id }) => !gone.has(id));
	const unknown = redrawCrossedLines(sheets, lines, left, gone, new Map(released.map(({ id }) => [id, 0])));
	for (const id of unknown) reportVsdRoute(sheets.page.id, id, 'obstructed-connector');
}
