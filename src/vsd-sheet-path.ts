/** The path that a geometry section of a sheet draws, with every change made so far. */
import { vsdCellLayout } from './vsd-cells.js';
import { dataView, readVsdListIds, type VsdChunk } from './vsd-chunks.js';
import {
	VSD_FIRST_GEOMETRY_SECTION,
	VSD_OBJECT_SECTION,
	VSD_ROW_TRANSFORM,
	type VsdCellAddress,
} from './vsd-formula.js';
import { readVsdCurveRow } from './vsd-geometry.js';
import type { VsdBounds } from './vsd-formula-eval.js';
import { VsdPath } from './vsd-path.js';
import { VsdError, type VsdGeometryRow } from './vsd-reader.js';
import type { VsdSheet } from './vsd-sheet.js';

/** Cell of a section's first row that stands for the whole path. */
export const VSD_PATH_CELL = 4;
/** The event of a shape that is moved, turned or resized. */
export const VSD_MOVED = { section: VSD_OBJECT_SECTION, row: 5, cell: 3 } as const;
const SHAPE_DATA = 0xd1;
const FLAGS = 0x89;
const NO_FILL = 1;
const MOVE_TO = 0x8a;
const LINE_TO = 0x8b;
const ARC_TO = 0x8c;
const ELLIPSE = 0x8f;

function rowOf(chunk: VsdChunk, data: Uint8Array, lists: ReadonlyMap<number, Uint8Array>): VsdGeometryRow {
	const { id, type } = chunk;
	const view = dataView(data);
	const at = (cell: number): number => {
		if (data.length < cell * 9 + 9) throw new VsdError('geometry-record');
		return view.getFloat64(cell * 9 + 1, true);
	};
	switch (type) {
		case MOVE_TO:
			return { kind: 'moveTo', id, x: at(0), y: at(1) };
		case LINE_TO:
			return { kind: 'lineTo', id, x: at(0), y: at(1) };
		case ARC_TO:
			return { kind: 'arcTo', id, x: at(0), y: at(1), bow: at(2) };
		case ELLIPSE:
			return { kind: 'ellipse', id, centerX: at(0), centerY: at(1), leftX: at(2), leftY: at(3), topX: at(4), topY: at(5) };
		default: {
			const row = readVsdCurveRow(type, id, data, lists);
			if (!row) throw new VsdError('unsupported-geometry');
			return row;
		}
	}
}

/** Path of a section; `calculate` gives the result of a formula of the master for this sheet. */
export function vsdSheetPath(
	sheet: VsdSheet,
	section: number,
	calculate: (formula: Uint8Array) => number,
): VsdPath | undefined {
	const source = sheet.geometryLists().length || !sheet.master ? sheet : sheet.master;
	const list = source.geometryLists()[section - VSD_FIRST_GEOMETRY_SECTION];
	if (!list) throw new VsdError('missing-dependent-cell');
	const lists = new Map(
		source.chunks
			.filter(({ type }) => type === SHAPE_DATA)
			.map((chunk) => [chunk.id, source.block.bytes.subarray(chunk.start, chunk.start + chunk.length)]),
	);
	const chunks = new Map(source.children(list).map((chunk) => [chunk.id, chunk]));
	const rows = readVsdListIds(source.block.bytes, list).ids.flatMap((id, row): VsdGeometryRow[] => {
		const chunk = chunks.get(id);
		if (!row) return [];
		if (!chunk) throw new VsdError('geometry-record');
		const record = source.record(chunk);
		const data = new Uint8Array(source.data(record));
		if (source !== sheet) {
			// Points of the master follow the size of the instance.
			vsdCellLayout(chunk.type)?.cells.forEach((place, cell) => {
				if (place?.[1] !== 8) return;
				const formula = sheet.formula({ section, row, cell });
				if (formula) dataView(data).setFloat64(place[0], calculate(formula.bytes), true);
			});
		}
		return [rowOf(chunk, data, lists)];
	});
	const size = (cell: number): number => {
		const address: VsdCellAddress = { section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell };
		return sheet.read(address);
	};
	const flags = source.children(list).find(({ type }) => type === FLAGS);
	const filled = !!flags && !(source.data(source.record(flags))[0]! & NO_FILL);
	return VsdPath.from(rows, { width: size(2), height: size(3), filled });
}

type Calculate = (formula: Uint8Array) => number;
/** Reach of a sheet's outlines in a direction of its own coordinates. */
type Reach = (a: number, b: number) => readonly [number, number];

const MAX_DEPTH = 64;

/** Outlines of a sheet itself; undefined when one cannot be calculated. */
function ownReaches(sheet: VsdSheet, calculate: Calculate): Reach[] | undefined {
	const count = (sheet.geometryLists().length ? sheet : (sheet.master ?? sheet)).geometryLists().length;
	const paths = Array.from({ length: count }, (_, i) =>
		vsdSheetPath(sheet, VSD_FIRST_GEOMETRY_SECTION + i, calculate));
	if (paths.some((path) => !path || path.endless)) return undefined;
	return paths.map((path) => (a, b) => path!.range(a, b));
}

/** What the outlines need from around a sheet. */
export interface VsdBoundsSource {
	readonly calculate: (sheet: VsdSheet) => Calculate;
	readonly members: (sheet: VsdSheet) => readonly VsdSheet[];
}

/** Where a sheet lies in its owner. */
function placeOf(sheet: VsdSheet) {
	const at = (cell: number): number =>
		sheet.read({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell });
	const [pinX, pinY, width, height, localX, localY, angle] = [0, 1, 2, 3, 4, 5, 6].map(at) as [
		number, number, number, number, number, number, number,
	];
	const [flipX, flipY] = [at(7) ? -1 : 1, at(8) ? -1 : 1];
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	/** Reach in a direction of the owner, for one that is known in directions of the sheet. */
	const turn = (reach: Reach, x: number, y: number): readonly [number, number] => {
		const [a, b] = [(cos * x + sin * y) * flipX, (cos * y - sin * x) * flipY];
		const [low, high] = reach(a, b);
		const shift = pinX * x + pinY * y - localX * a - localY * b;
		return [low + shift, high + shift];
	};
	return { pinX, pinY, width, height, cos, sin, turn };
}

const boxReach = ({ width, height }: { readonly width: number; readonly height: number }): Reach => (a, b) => [
	Math.min(0, a * width) + Math.min(0, b * height),
	Math.max(0, a * width) + Math.max(0, b * height),
];

/** Outlines of a sheet and of everything in it. */
function reaches(sheet: VsdSheet, source: VsdBoundsSource, depth = 0): Reach[] | undefined {
	if (depth > MAX_DEPTH) return undefined;
	const own = ownReaches(sheet, source.calculate(sheet));
	if (!own) return undefined;
	const all = [...own];
	for (const member of source.members(sheet)) {
		const inside = reaches(member, source, depth + 1);
		if (!inside) return undefined;
		const { turn } = placeOf(member);
		all.push(...inside.map((reach): Reach => (x, y) => turn(reach, x, y)));
	}
	// A shape that draws nothing counts with its width and height.
	return all.length ? all : [boxReach(placeOf(sheet))];
}

/** Box that Visio puts around a sheet: its width and height while its sides are upright, and its outline
 * otherwise, with those of a group's members. */
export function vsdSheetBounds(sheet: VsdSheet, source: VsdBoundsSource): VsdBounds | undefined {
	const place = placeOf(sheet);
	const { pinX, pinY, cos, sin, turn } = place;
	const around = (reach: Reach): VsdBounds => {
		const [left, right] = turn(reach, 1, 0);
		const [bottom, top] = turn(reach, 0, 1);
		return { left, right, bottom, top, pinX, pinY };
	};
	if (Math.abs(sin) < 1e-12 || Math.abs(cos) < 1e-12) return around(boxReach(place));
	const all = reaches(sheet, source);
	if (!all?.length) return undefined;
	return around((a, b) => {
		const ranges = all.map((reach) => reach(a, b));
		return [Math.min(...ranges.map(([low]) => low)), Math.max(...ranges.map(([, high]) => high))];
	});
}
