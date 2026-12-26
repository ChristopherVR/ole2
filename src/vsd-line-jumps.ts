/** Paths of connectors that cross: Visio draws a small arc in the level line, or what the page asks for.
 * Measured with Visio 16 (test/fixtures/vsd/native-crossings.vsd, line-jumps.json). */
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
/** Half the width of a usual arc, and its height. */
const REACH = 1 / 24;
const EPSILON = 1e-6;
const SAME = 2e-6;
/** Nearer to a corner, or to another arc, Visio may leave an arc out. */
const CORNER_ROOM = 0.1;
const JUMP_ROOM = 0.5;
/** Parallel lines nearer than this may be drawn side by side. */
const LINE_ROOM = 0.25;
const MAX_JUMPS = 10_000;

export interface VsdDrawnPath {
	readonly path: readonly VsdRoutePoint[];
	readonly jumps: readonly VsdLineJump[];
}

/** An arc or a gap in a line, by its middle. */
export interface VsdLineJump extends VsdRoutePoint {
	/** Whether it is in an upright line. */
	readonly upright: boolean;
	/** Half its width. */
	readonly reach: number;
	/** Side to which the arc goes, to the left of a line that goes up or right for 1; 0 for a gap. */
	readonly bow: -1 | 0 | 1;
}

/** Which lines of a page jump over others, and how. */
export interface VsdJumpRule {
	/** None, level lines, upright lines, or the line in front or behind. */
	readonly over: 'none' | 'level' | 'upright' | 'front' | 'back';
	readonly level: Pick<VsdLineJump, 'reach' | 'bow'>;
	readonly upright: Pick<VsdLineJump, 'reach' | 'bow'>;
}

/** The rule in the cells of a page. The line that Visio led last is not known, and other forms than arcs
 * and gaps are not drawn here. */
export function readVsdJumpRule(cell: (name: string) => number): VsdJumpRule | undefined {
	const over = ({ 0: 'none', 1: 'level', 2: 'upright', 4: 'front', 5: 'back', 6: 'none' } as const)[cell('LineJumpCode')];
	const style = cell('LineJumpStyle');
	if (!over || ![0, 1, 2].includes(style)) return undefined;
	const form = (axis: 'X' | 'Y'): Pick<VsdLineJump, 'reach' | 'bow'> => ({
		reach: (cell(`LineToLine${axis}`) * cell(`LineJumpFactor${axis}`)) / 2,
		bow: style === 2 ? 0 : cell(`PageLineJumpDir${axis}`) === 2 ? -1 : 1,
	});
	const rule = { over, level: form('X'), upright: form('Y') };
	return rule.level.reach > EPSILON && rule.upright.reach > EPSILON ? rule : undefined;
}

/** The arc or gap from one point to another; undefined where Visio's router would not draw it. */
function jumpBetween(from: VsdRoutePoint, to: VsdRoutePoint, bow = 0): VsdLineJump | undefined {
	const upright = Math.abs(to.x - from.x) < SAME;
	if (!upright && Math.abs(to.y - from.y) >= SAME) return undefined;
	const step = upright ? to.y - from.y : to.x - from.x;
	const reach = Math.abs(step) / 2;
	if (reach < SAME || (bow && Math.abs(Math.abs(bow) - reach) >= SAME)) return undefined;
	return {
		x: (from.x + to.x) / 2,
		y: (from.y + to.y) / 2,
		upright,
		reach,
		bow: bow ? (bow * step < 0 ? 1 : -1) : 0,
	};
}

/** The path in the only geometry of a connector, in its own coordinates; undefined where it has other
 * rows than lines, and arcs or gaps over other lines. */
export function readVsdDrawnPath(sheet: VsdSheet): VsdDrawnPath | undefined {
	const [list, ...others] = sheet.geometryLists();
	if (!list || others.length) return undefined;
	const { bytes } = sheet.block;
	const rows = sheet.children(list);
	const path: VsdRoutePoint[] = [];
	const jumps: VsdLineJump[] = [];
	let last: VsdRoutePoint | undefined;
	for (const id of readVsdListIds(bytes, list).ids) {
		const row = rows.find((chunk) => chunk.id === id && chunk.type !== FLAGS);
		if (!row) continue;
		if (row.type !== MOVE_TO && row.type !== LINE_TO && row.type !== ARC_TO) return undefined;
		const view = dataView(vsdChunkData(bytes, row));
		const point = { x: view.getFloat64(1, true), y: view.getFloat64(10, true) };
		if (row.type === ARC_TO) {
			const jump = last && jumpBetween(last, point, view.getFloat64(19, true));
			if (!jump || jumps.length > MAX_JUMPS) return undefined;
			// The line up to the arc is no corner.
			path.pop();
			jumps.push(jump);
		} else if (row.type === MOVE_TO && last) {
			const jump = jumpBetween(last, point);
			if (!jump || path.length < 2) return undefined;
			path.pop();
			jumps.push(jump);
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
	jumps: readonly VsdLineJump[] = [],
): Uint8Array {
	const cell = (value: number): Uint8Array => joinBytes([Uint8Array.of(0x40), f64(value)]);
	const rows: [number, Uint8Array][] = [];
	points.forEach(({ x, y }, i) => {
		const before = points[i - 1];
		for (const upright of before ? [false, true] : []) {
			const [along, across] = upright ? (['y', 'x'] as const) : (['x', 'y'] as const);
			const [from, to] = [before!, { x, y }];
			if (Math.abs(from[across] - to[across]) >= EPSILON) continue;
			const way = Math.sign(to[along] - from[along]);
			const on = jumps.filter((jump) => jump.upright === upright &&
				Math.abs(jump[across] - to[across]) < SAME && (jump[along] - from[along]) * way > 0 && (to[along] - jump[along]) * way > 0);
			for (const { [along]: middle, reach, bow } of [...on].sort((a, b) => (a[along] - b[along]) * way)) {
				const place = (at: number): Uint8Array[] => (upright ? [cell(x), cell(at)] : [cell(at), cell(y)]);
				rows.push([LINE_TO, joinBytes([...place(middle - way * reach), Uint8Array.of(1, 3)])]);
				rows.push(bow
					? [ARC_TO, joinBytes([...place(middle + way * reach), cell(-way * reach * bow), Uint8Array.of(1, 7)])]
					: [MOVE_TO, joinBytes([...place(middle + way * reach), Uint8Array.of(1, 3)])]);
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

/** A line that another one crosses, and whether it is in front of that. */
export interface VsdCrossedLine {
	readonly path: readonly VsdRoutePoint[];
	readonly inFront: boolean;
}

/** Places where a path jumps over others. */
export function vsdJumps(
	path: readonly VsdRoutePoint[],
	others: readonly VsdCrossedLine[],
	{ over, level, upright }: VsdJumpRule,
): VsdLineJump[] {
	if (over === 'none') return [];
	const crossed = over === 'front' || over === 'back' ? others.filter(({ inFront }) => inFront === (over === 'back')) : others;
	const lines = crossed.flatMap((other) => vsdPathBoxes(other.path));
	return vsdPathBoxes(path).flatMap((box) => {
		const [up, flat] = [isUpright(box), isLevel(box)];
		if (up === flat || over === (up ? 'level' : 'upright')) return [];
		return lines
			.filter((line) => (up ? isLevel(line) : isUpright(line)) &&
				(up
					? line.bottom > box.bottom && line.bottom < box.top && box.left > line.left && box.left < line.right
					: line.left > box.left && line.left < box.right && box.bottom > line.bottom && box.bottom < line.top))
			.map((line) => (up
				? { x: box.left, y: line.bottom, upright: true, ...upright }
				: { x: line.left, y: box.bottom, upright: false, ...level }));
	});
}

/** Whether two paths cross at a right angle, away from their corners. */
export const vsdPathsCross = (a: readonly VsdRoutePoint[], b: readonly VsdRoutePoint[]): boolean =>
	(['level', 'upright'] as const).some((over) => {
		const size = { reach: REACH, bow: 0 } as const;
		return vsdJumps(a, [{ path: b, inFront: false }], { over, level: size, upright: size }).length > 0;
	});

/** How much more room a jump needs than a usual one. */
const sizeOf = (reach: number): number => Math.max(1, reach / REACH);

/** Whether the arcs of a line are far enough apart for Visio to draw each of them. */
export const hasJumpRoom = (jumps: readonly VsdLineJump[]): boolean =>
	jumps.every((a, i) =>
		jumps.every((b, k) => {
			if (k <= i || a.upright !== b.upright) return true;
			const [along, across] = a.upright ? (['y', 'x'] as const) : (['x', 'y'] as const);
			return Math.abs(a[across] - b[across]) > EPSILON || Math.abs(a[along] - b[along]) >= JUMP_ROOM * sizeOf(a.reach);
		}));

/** Whether all the arcs of a line are among others. */
export const areJumpsAmong = (some: readonly VsdLineJump[], all: readonly VsdLineJump[]): boolean =>
	some.every((item) => all.some((other) => sameJumps([item], [other])));

export const sameJumps = (a: readonly VsdLineJump[], b: readonly VsdLineJump[]): boolean =>
	a.length === b.length &&
	a.every((item) => b.some(({ x, y, upright, reach, bow }) =>
		Math.abs(item.x - x) < SAME && Math.abs(item.y - y) < SAME &&
		item.upright === upright && item.bow === bow && Math.abs(item.reach - reach) < SAME));

/** Whether two paths are so near each other, or cross so near a corner, that Visio may draw them in
 * another way. */
export function vsdPathsConflict(
	a: readonly VsdRoutePoint[],
	b: readonly VsdRoutePoint[],
	{ level, upright }: VsdJumpRule,
): boolean {
	const lines = vsdPathBoxes(b);
	const room = CORNER_ROOM * sizeOf(Math.max(level.reach, upright.reach));
	return vsdPathBoxes(a).some((one) => lines.some((other) => {
		const x = Math.max(one.left - other.right, other.left - one.right);
		const y = Math.max(one.bottom - other.top, other.bottom - one.top);
		if (isUpright(one) === isUpright(other)) return x < LINE_ROOM && y < LINE_ROOM;
		const [up, flat] = isUpright(one) ? [one, other] : [other, one];
		const inside = Math.min(
			up.left - flat.left, flat.right - up.left, flat.bottom - up.bottom, up.top - flat.bottom,
		);
		return inside > -room && inside < room && x < room && y < room;
	}));
}
