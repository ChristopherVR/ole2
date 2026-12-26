/** Paths of connectors that cross: Visio draws a small arc in the level line. Measured with Visio 16
 * (test/fixtures/vsd/native-crossings.vsd). */
import { vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdListIds } from './vsd-chunks.js';
import { f64, joinBytes, vsdList } from './vsd-records.js';
import { vsdPathBoxes } from './vsd-route-lanes.js';
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';
import { newVsdRecord } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const GEOMETRY = 0x6c;
const FLAGS = 0x89;
const MOVE_TO = 0x8a;
const LINE_TO = 0x8b;
const ARC_TO = 0x8c;
/** Half the width of an arc, and its height. */
const REACH = 1 / 24;
const EPSILON = 1e-6;
const SAME = 2e-6;
/** Nearer to a corner, or to another arc, Visio may leave an arc out. */
const CORNER_ROOM = 0.1;
const JUMP_ROOM = 0.5;
/** Parallel lines nearer than this may be drawn side by side. */
const LINE_ROOM = 0.25;

export interface VsdDrawnPath {
	readonly path: readonly VsdRoutePoint[];
	/** Middles of the arcs. */
	readonly jumps: readonly VsdRoutePoint[];
}

/** The path in the only geometry of a connector, in its own coordinates; undefined where it has other
 * rows than lines and arcs over other lines. */
export function readVsdDrawnPath(sheet: VsdSheet): VsdDrawnPath | undefined {
	const [list, ...others] = sheet.geometryLists();
	if (!list || others.length) return undefined;
	const { bytes } = sheet.block;
	const rows = sheet.children(list);
	const path: VsdRoutePoint[] = [];
	const jumps: VsdRoutePoint[] = [];
	let last: VsdRoutePoint | undefined;
	for (const id of readVsdListIds(bytes, list).ids) {
		const row = rows.find((chunk) => chunk.id === id && chunk.type !== FLAGS);
		if (!row) continue;
		if (row.type !== MOVE_TO && row.type !== LINE_TO && row.type !== ARC_TO) return undefined;
		const view = dataView(vsdChunkData(bytes, row));
		const point = { x: view.getFloat64(1, true), y: view.getFloat64(10, true) };
		if (row.type === ARC_TO) {
			const step = last ? point.x - last.x : 0;
			const bow = view.getFloat64(19, true);
			const usual =
				Math.abs(Math.abs(step) - 2 * REACH) < SAME &&
				Math.abs(point.y - last!.y) < SAME &&
				Math.abs(bow + Math.sign(step) * REACH) < SAME;
			if (!usual) return undefined;
			// The line up to the arc is no corner.
			path.pop();
			jumps.push({ x: point.x - step / 2, y: point.y });
		} else path.push(point);
		last = point;
	}
	return { path, jumps };
}

/** Geometry list of a connector: constants that only its router changes. */
export function vsdPathList(
	id: number,
	level: number,
	flags: Uint8Array,
	points: readonly VsdRoutePoint[],
	jumps: readonly VsdRoutePoint[] = [],
): Uint8Array {
	const cell = (value: number): Uint8Array => joinBytes([Uint8Array.of(0x40), f64(value)]);
	const rows: [number, Uint8Array][] = [];
	points.forEach(({ x, y }, i) => {
		const before = points[i - 1];
		if (before && Math.abs(before.y - y) < EPSILON) {
			const way = Math.sign(x - before.x);
			const on = jumps.filter((jump) =>
				Math.abs(jump.y - y) < SAME && (jump.x - before.x) * way > 0 && (x - jump.x) * way > 0);
			for (const jump of [...on].sort((a, b) => (a.x - b.x) * way)) {
				rows.push([LINE_TO, joinBytes([cell(jump.x - way * REACH), cell(y), Uint8Array.of(1, 3)])]);
				rows.push([ARC_TO, joinBytes([cell(jump.x + way * REACH), cell(y), cell(-way * REACH), Uint8Array.of(1, 7)])]);
			}
		}
		rows.push([i ? LINE_TO : MOVE_TO, joinBytes([cell(x), cell(y), Uint8Array.of(1, 3)])]);
	});
	return joinBytes([
		vsdList(GEOMETRY, id, level, [0, ...rows.map((_, i) => i + 1)], rows.length + 1, 0x51),
		newVsdRecord(FLAGS, 0, flags, level + 1),
		...rows.map(([type, data], i) => newVsdRecord(type, i + 1, data, level + 1)),
	]);
}

const isUpright = (box: VsdBox): boolean => box.right - box.left < EPSILON;
const isLevel = (box: VsdBox): boolean => box.top - box.bottom < EPSILON;

/** Whether a path has only upright and level lines. */
export const isRightAngledVsdPath = (path: readonly VsdRoutePoint[]): boolean =>
	path.length > 1 && vsdPathBoxes(path).every((box) => isUpright(box) || isLevel(box));

/** Places where the level lines of a path cross the upright lines of others. */
export function vsdJumps(
	path: readonly VsdRoutePoint[],
	others: readonly (readonly VsdRoutePoint[])[],
): VsdRoutePoint[] {
	const upright = others.flatMap((other) => vsdPathBoxes(other).filter(isUpright));
	return vsdPathBoxes(path).filter((box) => isLevel(box) && !isUpright(box)).flatMap((box) =>
		upright
			.filter(({ left: x, bottom, top }) =>
				x > box.left && x < box.right && box.bottom > bottom && box.bottom < top)
			.map(({ left: x }) => ({ x, y: box.bottom })));
}

/** Whether the arcs of a line are far enough apart for Visio to draw each of them. */
export const hasJumpRoom = (jumps: readonly VsdRoutePoint[]): boolean =>
	jumps.every((a, i) =>
		jumps.every((b, k) => k <= i || Math.abs(a.y - b.y) > EPSILON || Math.abs(a.x - b.x) >= JUMP_ROOM));

export const sameJumps = (a: readonly VsdRoutePoint[], b: readonly VsdRoutePoint[]): boolean =>
	a.length === b.length &&
	a.every((item) => b.some(({ x, y }) => Math.abs(item.x - x) < SAME && Math.abs(item.y - y) < SAME));

/** Whether two paths are so near each other, or cross so near a corner, that Visio may draw them in
 * another way. */
export function vsdPathsConflict(a: readonly VsdRoutePoint[], b: readonly VsdRoutePoint[]): boolean {
	const lines = vsdPathBoxes(b);
	return vsdPathBoxes(a).some((one) => lines.some((other) => {
		const x = Math.max(one.left - other.right, other.left - one.right);
		const y = Math.max(one.bottom - other.top, other.bottom - one.top);
		if (isUpright(one) === isUpright(other)) return x < LINE_ROOM && y < LINE_ROOM;
		const [up, flat] = isUpright(one) ? [one, other] : [other, one];
		const inside = Math.min(
			up.left - flat.left, flat.right - up.left, flat.bottom - up.bottom, up.top - flat.bottom,
		);
		return inside > -CORNER_ROOM && inside < CORNER_ROOM && x < CORNER_ROOM && y < CORNER_ROOM;
	}));
}
