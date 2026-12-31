/** Outline of a shape as the router of connectors sees it, in shares of the shape's size. */
import { vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdListIds, type VsdChunk } from './vsd-chunks.js';
import { VSD_FIRST_GEOMETRY_SECTION } from './vsd-formula.js';
import { readVsdCurveRow } from './vsd-geometry.js';
import { vsdArcThrough, vsdBowArc, type VsdArc } from './vsd-path.js';
import type { VsdGeometryRow } from './vsd-reader.js';
import type { VsdSheet } from './vsd-sheet.js';

type Corner = readonly [number, number];

export type VsdOutline =
	| { readonly kind: 'box' | 'ellipse' }
	/** Connection points in the middle of all four sides, where lines end whatever the outline is. */
	| { readonly kind: 'pinned' }
	| {
			readonly kind: 'polygon';
			readonly corners: readonly Corner[];
			/** Curved sides, each behind the corner of the same number. */
			readonly arcs: readonly (VsdArc | undefined)[];
	  };

const POINTS = 0x71;
const POINT = 0x99;
const POINT_SECTION = 7;
const FLAGS = 0x89;
const MOVE_TO = 0x8a;
const LINE_TO = 0x8b;
const ARC_TO = 0x8c;
const ELLIPSE = 0x8f;
const ELLIPTICAL_ARC = 0x90;
const POLYLINE = 0xc1;
const SHAPE_DATA = 0xd1;
const HIDDEN = 4;
const MAX_CORNERS = 100;
const MIDDLES = ['0.5,0', '1,0.5', '0.5,1', '0,0.5'];
const CENTRE = '0.5,0.5';

/** Whether two sides of a polygon meet anywhere but at the corner between them. */
function crossesItself(corners: readonly Corner[]): boolean {
	const count = corners.length;
	const side = (i: number): readonly [Corner, Corner] => [corners[i]!, corners[(i + 1) % count]!];
	const turn = (a: Corner, b: Corner, c: Corner): number => {
		const value = (b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]);
		return Math.abs(value) < 1e-9 ? 0 : Math.sign(value);
	};
	for (let i = 0; i < count; i++) {
		const [a, b] = side(i);
		// A side that turns back, or one that goes straight on.
		if (!turn(a, b, corners[(i + 2) % count]!)) return true;
		for (let j = i + 2; j < count; j++) {
			if (!i && j === count - 1) continue;
			const [c, d] = side(j);
			const turns = [turn(a, b, c), turn(a, b, d), turn(c, d, a), turn(c, d, b)] as const;
			if (turns[0] * turns[1] > 0 || turns[2] * turns[3] > 0) continue;
			// Sides on one line may lie apart, like the two tops of a U.
			const apart = [0, 1].some(
				(axis) =>
					Math.max(a[axis]!, b[axis]!) < Math.min(c[axis]!, d[axis]!) ||
					Math.max(c[axis]!, d[axis]!) < Math.min(a[axis]!, b[axis]!),
			);
			if (turns.some(Boolean) || !apart) return true;
		}
	}
	return false;
}

const rounded = (value: number): number => Math.round(value * 1e6) / 1e6 + 0;

/** Undefined for a shape that the end of a connector cannot be worked out for. */
export function readVsdOutline(sheet: VsdSheet, withPoints = true): VsdOutline | undefined {
	const { master } = sheet;
	const size = sheet.shape.transform;
	const original = master?.shape.transform;
	/** Whether what the master stores is right for the shape as it is. */
	const scaled = !master || (size?.width === original?.width && size?.height === original?.height);
	const pointSource = withPoints && [sheet, master].find((item) => {
		const list = item?.first(POINTS);
		return list && item!.children(list).length;
	});
	if (pointSource) {
		const frame = pointSource.shape.transform;
		if (!frame?.width || !frame.height) return undefined;
		const { bytes } = pointSource.block;
		const list = pointSource.first(POINTS)!;
		const rows = pointSource.children(list).filter(({ type }) => type === POINT);
		const { ids } = readVsdListIds(bytes, list);
		const places = new Set(
			rows.map((row) => {
				const data = dataView(vsdChunkData(bytes, row));
				return [0, 1].map((cell) => {
					const value = data.getFloat64(cell * 9 + 1, true);
					const address = { section: POINT_SECTION, row: ids.indexOf(row.id), cell };
					if (pointSource !== sheet && !scaled && value && !pointSource.formula(address)) return NaN;
					return rounded(value / (cell ? frame.height : frame.width));
				}).join();
			}),
		);
		const pinned = MIDDLES.every((place) => places.has(place));
		for (const place of [...(pinned ? MIDDLES : []), CENTRE]) places.delete(place);
		// Which of other points a line ends at was not measured.
		if (places.size) return undefined;
		if (pinned) return { kind: 'pinned' };
	}

	const own = sheet.geometryLists();
	const source = own.length || !master ? sheet : master;
	const lists = source.geometryLists();
	const [list] = lists;
	const frame = source.shape.transform;
	if (!frame) return undefined;
	// Glue to a group goes to its box.
	if (!lists.length) return sheet.shape.kind === 'group' ? { kind: 'box' } : undefined;
	if (lists.length !== 1 || !list || sheet.shape.kind === 'group') return undefined;
	const { width, height } = frame;
	if (!width || !height) return undefined;
	const { bytes } = source.block;
	const rows = source.children(list);
	const flags = rows.find((row) => row.type === FLAGS);
	const { ids } = readVsdListIds(bytes, list);
	const drawn = ids.flatMap((id) => rows.filter((row) => row.id === id && row !== flags));
	if (!flags || drawn.length + 1 !== rows.length) return undefined;
	if (vsdChunkData(bytes, flags)[0]! & HIDDEN) return undefined;
	const value = (row: VsdChunk, cell: number): number => {
		const stored = dataView(vsdChunkData(bytes, row)).getFloat64(cell * 9 + 1, true);
		const address = { section: VSD_FIRST_GEOMETRY_SECTION, row: ids.indexOf(row.id), cell };
		// Rows of a master follow the size of an instance only through formulas.
		return source !== sheet && !scaled && stored && !source.formula(address) ? NaN : stored;
	};
	const share = (row: VsdChunk, cell: number): number => rounded(value(row, cell) / (cell % 2 ? height : width));
	const [first] = drawn;
	if (drawn.length === 1 && first!.type === ELLIPSE) {
		const at = [0, 1, 2, 3, 4, 5].map((cell) => share(first!, cell));
		const [x, y, ax, ay, bx, by] = at as [number, number, number, number, number, number];
		const half = (value: number): boolean => Math.abs(value) === 0.5;
		const level = half(ax - x) && ay === y && bx === x && half(by - y);
		return x === 0.5 && y === 0.5 && level ? { kind: 'ellipse' } : undefined;
	}
	if (first?.type !== MOVE_TO) return undefined;
	const corners: Corner[] = [[share(first, 0), share(first, 1)]];
	const arcs: (VsdArc | undefined)[] = [];
	const inShares = (arc: VsdArc | undefined): VsdArc | undefined => {
		const step = ({ x, y }: { x: number; y: number }) => ({ x: x / width, y: y / height });
		return arc && { ...arc, centre: step(arc.centre), u: step(arc.u), v: step(arc.v) };
	};
	for (const row of drawn.slice(1)) {
		const before = corners.at(-1)!;
		const from = { x: before[0] * width, y: before[1] * height };
		const to = { x: value(row, 0), y: value(row, 1) };
		let arc: VsdArc | undefined;
		if (row.type === ARC_TO) {
			// The depth of an arc keeps its length unless a formula says otherwise.
			arc = inShares(vsdBowArc(from, to, value(row, 2)));
			if (!scaled && source !== sheet) return undefined;
		} else if (row.type === ELLIPTICAL_ARC) {
			if (!scaled && source !== sheet) return undefined;
			const by = { x: value(row, 2), y: value(row, 3) };
			arc = inShares(vsdArcThrough(from, by, to, value(row, 4), value(row, 5)));
		} else if (row.type === POLYLINE) {
			const line = polyline(source, row);
			if (line?.kind !== 'polylineTo') return undefined;
			for (const { x, y } of line.points) {
				if (!scaled && !(line.relativeX && line.relativeY)) return undefined;
				corners.push([rounded(line.relativeX ? x : x / width), rounded(line.relativeY ? y : y / height)]);
				arcs.push(undefined);
				if (corners.length > MAX_CORNERS) return undefined;
			}
		} else if (row.type !== LINE_TO) return undefined;
		corners.push([share(row, 0), share(row, 1)]);
		arcs.push(arc);
		if (corners.length > MAX_CORNERS) return undefined;
	}
	if (corners.length < 4 && !arcs.some(Boolean)) return undefined;
	// Rows can name the same place twice.
	for (let i = corners.length - 1; i > 0; i--) {
		if (corners[i]![0] !== corners[i - 1]![0] || corners[i]![1] !== corners[i - 1]![1]) continue;
		corners.splice(i, 1);
		arcs.splice(i - 1, 1);
	}
	const last = corners.pop()!;
	if (corners[0]?.[0] !== last[0] || corners[0]?.[1] !== last[1]) return undefined;
	if (!corners.flat().every(Number.isFinite)) return undefined;
	const curved = arcs.some(Boolean);
	// Outlines were compared that fill the box and do not cross themselves.
	for (const axis of [0, 1] as const) {
		const values = corners.map((corner) => corner[axis]);
		if (curved ? values.some((at) => at < 0 || at > 1) : Math.min(...values) !== 0 || Math.max(...values) !== 1) {
			return undefined;
		}
	}
	if (!curved && crossesItself(corners)) return undefined;
	const isBox =
		!curved && corners.length === 4 && corners.every(([x, y]) => (x === 0 || x === 1) && (y === 0 || y === 1));
	return isBox ? { kind: 'box' } : { kind: 'polygon', corners, arcs };
}

/** A polyline row with its points. */
function polyline(source: VsdSheet, row: VsdChunk): VsdGeometryRow | undefined {
	const { bytes } = source.block;
	const lists = new Map(
		source.chunks.filter(({ type }) => type === SHAPE_DATA).map((chunk) => [chunk.id, vsdChunkData(bytes, chunk)]),
	);
	return readVsdCurveRow(row.type, row.id, vsdChunkData(bytes, row), lists);
}
