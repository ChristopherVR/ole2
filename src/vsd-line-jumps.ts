/** Paths of connectors that cross: Visio draws a small arc in the level line, or what the page asks for.
 * Measured with Visio 16 (test/fixtures/vsd/native-crossings.vsd, line-jumps.json, sided-line-jumps.json). */
import { vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdListIds } from './vsd-chunks.js';
import { readVsdCurveRow } from './vsd-geometry.js';
import { VSD_POINT_DATA, VSD_SHAPE_DATA as SHAPE_DATA, vsdPointData, vsdPointList } from './vsd-point-lists.js';
import { f64, joinBytes, u32, vsdChunk, vsdFormula, vsdList } from './vsd-records.js';
import { vsdPathBoxes } from './vsd-route-lanes.js';
import type { VsdBox, VsdRoutePoint } from './vsd-route-boxes.js';
import { newVsdRecord } from './vsd-shape-edit.js';
import type { VsdSheet } from './vsd-sheet.js';

const GEOMETRY = 0x6c;
const FLAGS = 0x89;
const MOVE_TO = 0x8a;
const LINE_TO = 0x8b;
const ARC_TO = 0x8c;
const POLYLINE_TO = 0xc1;
/** Half the width of a usual arc, and its height. */
const REACH = 1 / 24;
const EPSILON = 1e-6;
const SAME = 2e-6;
/** Nearer to a corner than half its width Visio leaves an arc out, and arcs that overlap become one. That close to
 * these limits it is not known. */
const DOUBT = 0.001;
const MAX_JUMPS = 10_000;

export interface VsdDrawnPath {
	readonly path: readonly VsdRoutePoint[];
	readonly jumps: readonly VsdLineJump[];
}

type Place = readonly [along: number, across: number];

/** Corners of the jumps with straight sides, by the value of `LineJumpStyle`: first half of each, from its
 * middle and in halves of its width. The other half is the mirror of this one. */
const SIDED: ReadonlyMap<number, readonly Place[]> = new Map([
	[3, [[-1, 1]]],
	[4, [[0, 1]]],
	[5, [[-0.5, 0.86]]],
	[6, [[-0.7, 0.7], [0, 1]]],
	[7, [[-0.8, 0.58], [-0.3, 0.96]]],
	[8, [[-0.86, 0.5], [-0.5, 0.86], [0, 1]]],
	[9, [[-0.9, 0.44], [-0.62, 0.78], [-0.22, 0.98]]],
]);

/** All corners of a jump with straight sides. */
function cornersOf(sided: number): Place[] {
	const half = SIDED.get(sided)!;
	return [...half, ...half.filter(([along]) => along).map(([along, across]): Place => [-along, across]).reverse()];
}

/** An arc, a gap or a jump with straight sides in a line, by its middle. */
export interface VsdLineJump extends VsdRoutePoint {
	/** Whether it is in an upright line. */
	readonly upright: boolean;
	/** Half its width. */
	readonly reach: number;
	/** Side to which the arc goes, to the left of a line that goes up or right for 1; 0 for a gap. */
	readonly bow: -1 | 0 | 1;
	/** The `LineJumpStyle` of a jump with straight sides. */
	readonly sided?: number;
	/** So close to the next one that Visio may draw both as one. */
	readonly doubtful?: true;
}

type JumpForm = Pick<VsdLineJump, 'reach' | 'bow' | 'sided'>;

/** Which lines of a page jump over others, and how. */
export interface VsdJumpRule {
	/** None, level lines, upright lines, the line that was led last, or the line in front or behind. */
	readonly over: 'none' | 'level' | 'upright' | 'last' | 'front' | 'back';
	readonly level: JumpForm;
	readonly upright: JumpForm;
}

/** The rule in the cells of a page. */
export function readVsdJumpRule(cell: (name: string) => number): VsdJumpRule | undefined {
	const over = ({ 0: 'none', 1: 'level', 2: 'upright', 3: 'last', 4: 'front', 5: 'back', 6: 'none' } as const)[cell('LineJumpCode')];
	const style = cell('LineJumpStyle');
	if (!over || !([0, 1, 2].includes(style) || SIDED.has(style))) return undefined;
	const form = (axis: 'X' | 'Y'): JumpForm => ({
		reach: (cell(`LineToLine${axis}`) * cell(`LineJumpFactor${axis}`)) / 2,
		bow: style === 2 ? 0 : cell(`PageLineJumpDir${axis}`) === 2 ? -1 : 1,
		...(SIDED.has(style) ? { sided: style } : {}),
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

/** The jump with straight sides that goes through these corners. */
function sidedJump(from: VsdRoutePoint, to: VsdRoutePoint, corners: readonly VsdRoutePoint[]): VsdLineJump | undefined {
	const gap = jumpBetween(from, to);
	if (!gap) return undefined;
	const way = Math.sign(gap.upright ? to.y - from.y : to.x - from.x);
	const places = corners.map(({ x, y }): Place => {
		const [along, left] = gap.upright ? [y - gap.y, gap.x - x] : [x - gap.x, y - gap.y];
		return [(along * way) / gap.reach, left / gap.reach];
	});
	for (const sided of SIDED.keys()) {
		const known = cornersOf(sided);
		for (const bow of [1, -1] as const) {
			const same = known.length === places.length && known.every(([along, across], i) =>
				Math.abs(along - places[i]![0]) < 1e-4 && Math.abs(across * bow - places[i]![1]) < 1e-4);
			if (same) return { ...gap, bow, sided };
		}
	}
	return undefined;
}

/** The path in the only geometry of a connector, in its own coordinates; undefined where it has other
 * rows than lines, and jumps over other lines. */
export function readVsdDrawnPath(sheet: VsdSheet): VsdDrawnPath | undefined {
	const [list, ...others] = sheet.geometryLists();
	if (!list || others.length) return undefined;
	const { bytes } = sheet.block;
	const rows = sheet.children(list);
	const store = sheet.first(SHAPE_DATA);
	const stored = new Map((store ? sheet.children(store) : []).map((chunk) => [chunk.id, vsdChunkData(bytes, chunk)]));
	const { width, height } = sheet.shape.transform ?? { width: NaN, height: NaN };
	const path: VsdRoutePoint[] = [];
	const jumps: VsdLineJump[] = [];
	let last: VsdRoutePoint | undefined;
	for (const id of readVsdListIds(bytes, list).ids) {
		const row = rows.find((chunk) => chunk.id === id && chunk.type !== FLAGS);
		if (!row) continue;
		if (row.type !== MOVE_TO && row.type !== LINE_TO && row.type !== ARC_TO && row.type !== POLYLINE_TO) return undefined;
		const view = dataView(vsdChunkData(bytes, row));
		const point = { x: view.getFloat64(1, true), y: view.getFloat64(10, true) };
		if (row.type === ARC_TO) {
			const jump = last && jumpBetween(last, point, view.getFloat64(19, true));
			if (!jump || jumps.length > MAX_JUMPS) return undefined;
			// The line up to the arc is no corner.
			path.pop();
			jumps.push(jump);
		} else if (row.type === POLYLINE_TO) {
			const line = readVsdCurveRow(row.type, id, vsdChunkData(bytes, row), stored);
			const jump = last && line?.kind === 'polylineTo'
				? sidedJump(last, point, line.points.map(({ x, y }) => ({
					x: line.relativeX ? x * width : x,
					y: line.relativeY ? y * height : y,
				})))
				: undefined;
			if (!jump || jumps.length > MAX_JUMPS) return undefined;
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

/** Records of a drawn path. */
export interface VsdPathRecords {
	readonly geometry: Uint8Array;
	/** Points of the jumps with straight sides, for the shape's data list. */
	readonly data: readonly Uint8Array[];
}

/** Geometry list of a connector: constants that only its router changes. `size` is the width and height of
 * the connector, in which the corners of jumps are stored. */
export function vsdPathList(
	id: number,
	level: number,
	flags: Uint8Array,
	points: readonly VsdRoutePoint[],
	jumps: readonly VsdLineJump[] = [],
	size: VsdRoutePoint = { x: NaN, y: NaN },
	/** Number of the first point list. */
	firstList = 0,
): VsdPathRecords {
	const cell = (value: number): Uint8Array => joinBytes([Uint8Array.of(0x40), f64(value)]);
	const rows: [number, Uint8Array][] = [];
	const data: Uint8Array[] = [];
	const sidedRow = ({ x, y, reach, bow, upright, sided }: VsdLineJump, way: number, to: readonly Uint8Array[]): Uint8Array => {
		const corners = cornersOf(sided!).map(([along, across]) => {
			const [step, left] = [along * way * reach, across * bow * reach];
			return upright ? { x: (x - left) / size.x, y: (y + step) / size.y } : { x: (x + step) / size.x, y: (y + left) / size.y };
		});
		const list = vsdPointList({ kind: 'polylineTo', x: 0, y: 0, relativeX: true, relativeY: true, points: corners });
		data.push(vsdPointData('polylineTo', list));
		return joinBytes([
			...to, Uint8Array.of(0xe9, 0x8b, 2, 0, 0), u32(firstList + data.length - 1), Uint8Array.of(1, 3),
			vsdFormula(2, Uint8Array.of(0x8b), list),
		]);
	};
	points.forEach(({ x, y }, i) => {
		const before = points[i - 1];
		for (const upright of before ? [false, true] : []) {
			const [along, across] = upright ? (['y', 'x'] as const) : (['x', 'y'] as const);
			const [from, to] = [before!, { x, y }];
			if (Math.abs(from[across] - to[across]) >= EPSILON) continue;
			const way = Math.sign(to[along] - from[along]);
			const on = jumps.filter((jump) => jump.upright === upright &&
				Math.abs(jump[across] - to[across]) < SAME && (jump[along] - from[along]) * way > 0 && (to[along] - jump[along]) * way > 0);
			for (const jump of [...on].sort((a, b) => (a[along] - b[along]) * way)) {
				const { [along]: middle, reach, bow, sided } = jump;
				const place = (at: number): Uint8Array[] => (upright ? [cell(x), cell(at)] : [cell(at), cell(y)]);
				const end = place(middle + way * reach);
				rows.push([LINE_TO, joinBytes([...place(middle - way * reach), Uint8Array.of(1, 3)])]);
				if (sided) rows.push([POLYLINE_TO, sidedRow(jump, way, end)]);
				else if (bow) rows.push([ARC_TO, joinBytes([...end, cell(-way * reach * bow), Uint8Array.of(1, 7)])]);
				else rows.push([MOVE_TO, joinBytes([...end, Uint8Array.of(1, 3)])]);
			}
		}
		rows.push([i ? LINE_TO : MOVE_TO, joinBytes([cell(x), cell(y), Uint8Array.of(1, 3)])]);
	});
	const geometry = joinBytes([
		vsdList(GEOMETRY, id, level, [0, ...rows.map((_, i) => i + 1)], rows.length + 1, 0x51),
		newVsdRecord(FLAGS, 0, flags, level + 1),
		...rows.map(([type, content], i) => newVsdRecord(type, i + 1, content, level + 1)),
	]);
	return { geometry, data };
}

/** The data list of a shape that has no other data than the points of its jumps. */
export const vsdPathDataList = (id: number, level: number, data: readonly Uint8Array[]): Uint8Array =>
	joinBytes([
		vsdList(SHAPE_DATA, id, level, [], data.length, 0x50, new Uint8Array(20)),
		...data.map((content, i) => vsdChunk(VSD_POINT_DATA, i, level + 1, content)),
	]);

const isUpright = (box: VsdBox): boolean => box.right - box.left < EPSILON;
const isLevel = (box: VsdBox): boolean => box.top - box.bottom < EPSILON;

/** Whether a path has only upright and level lines. */
export const isRightAngledVsdPath = (path: readonly VsdRoutePoint[]): boolean =>
	path.length > 1 && vsdPathBoxes(path).every((box) => isUpright(box) || isLevel(box));

/** A line that another one crosses, and whether it is in front of that. Where the line that was led last
 * jumps, only those that were led before are given. */
export interface VsdCrossedLine {
	readonly path: readonly VsdRoutePoint[];
	readonly inFront: boolean;
}

/** How far from the ends of both an upright and a level line these cross; less than 0 where they do not. */
const insideOf = (up: VsdBox, flat: VsdBox): number =>
	Math.min(up.left - flat.left, flat.right - up.left, flat.bottom - up.bottom, up.top - flat.bottom);

/** Jumps that overlap become one, from the start of the first to the end of the last. */
function mergeJumps(arcs: readonly VsdLineJump[], upright: boolean): VsdLineJump[] {
	const along = upright ? 'y' : 'x';
	const merged: VsdLineJump[] = [];
	for (const arc of [...arcs].sort((a, b) => a[along] - b[along])) {
		const last = merged[merged.length - 1];
		// The middle of the crossing before this one.
		const gap = last ? arc[along] - (last[along] + last.reach) + arc.reach : Infinity;
		const doubtful = Math.abs(gap - 2 * arc.reach) < DOUBT ? { doubtful: true } as const : {};
		if (!last || gap >= 2 * arc.reach) merged.push({ ...arc, ...doubtful });
		else {
			const [from, to] = [last[along] - last.reach, arc[along] + arc.reach];
			merged[merged.length - 1] = { ...last, ...doubtful, [along]: (from + to) / 2, reach: (to - from) / 2 };
		}
	}
	return merged;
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
		const form = up ? upright : level;
		const jumps = lines
			.filter((line) => (up ? isLevel(line) : isUpright(line)) && (up ? insideOf(box, line) : insideOf(line, box)) > form.reach)
			.map((line) => ({ x: up ? box.left : line.left, y: up ? line.bottom : box.bottom, upright: up, ...form }));
		return mergeJumps(jumps, up);
	});
}

/** Whether two paths cross at a right angle. */
export const vsdPathsCross = (a: readonly VsdRoutePoint[], b: readonly VsdRoutePoint[]): boolean =>
	(['level', 'upright'] as const).some((over) => {
		const size = { reach: 0, bow: 0 } as const;
		return vsdJumps(a, [{ path: b, inFront: false }], { over, level: size, upright: size }).length > 0;
	});

/** Whether it is known which jumps of a line Visio draws as one. */
export const hasJumpRoom = (jumps: readonly VsdLineJump[]): boolean => !jumps.some(({ doubtful }) => doubtful);

/** Whether a line has these arcs, each on its own or as part of a wider one. */
export const areJumpsDrawn = (some: readonly VsdLineJump[], drawn: readonly VsdLineJump[]): boolean =>
	some.every((item) => drawn.some((other) => {
		const [along, across] = item.upright ? (['y', 'x'] as const) : (['x', 'y'] as const);
		return item.upright === other.upright && item.bow === other.bow && item.sided === other.sided &&
			Math.abs(item[across] - other[across]) < SAME && Math.abs(item[along] - other[along]) + item.reach < other.reach + SAME;
	}));

/** Whether all the arcs of a line are among others. */
export const areJumpsAmong = (some: readonly VsdLineJump[], all: readonly VsdLineJump[]): boolean =>
	some.every((item) => all.some((other) => sameJumps([item], [other])));

export const sameJumps = (a: readonly VsdLineJump[], b: readonly VsdLineJump[]): boolean =>
	a.length === b.length &&
	a.every((item) => b.some(({ x, y, upright, reach, bow, sided }) =>
		Math.abs(item.x - x) < SAME && Math.abs(item.y - y) < SAME &&
		item.upright === upright && item.bow === bow && item.sided === sided && Math.abs(item.reach - reach) < SAME));

/** Whether two paths cross so near a corner that Visio may draw no jump there. */
export function vsdPathsConflict(
	a: readonly VsdRoutePoint[],
	b: readonly VsdRoutePoint[],
	{ level, upright }: VsdJumpRule,
): boolean {
	const lines = vsdPathBoxes(b);
	return vsdPathBoxes(a).some((one) => lines.some((other) => {
		if (isUpright(one) === isUpright(other)) return false;
		const inside = isUpright(one) ? insideOf(one, other) : insideOf(other, one);
		return [level, upright].some(({ reach }) => Math.abs(inside - reach) < DOUBT);
	}));
}
