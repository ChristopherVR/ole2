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
	return VsdPath.from(rows, { width: size(2), height: size(3) });
}

/** Box that Visio puts around a sheet: its width and height while it is not turned, and its outline
 * otherwise. Undefined for a turned group, whose members would count. */
export function vsdSheetBounds(sheet: VsdSheet, calculate: (formula: Uint8Array) => number): VsdBounds | undefined {
	const at = (cell: number): number =>
		sheet.read({ section: VSD_OBJECT_SECTION, row: VSD_ROW_TRANSFORM, cell });
	const [pinX, pinY, width, height, localX, localY, angle] = [0, 1, 2, 3, 4, 5, 6].map(at) as [
		number, number, number, number, number, number, number,
	];
	const [flipX, flipY] = [at(7) ? -1 : 1, at(8) ? -1 : 1];
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)];
	const around = (range: (a: number, b: number) => readonly [number, number]): VsdBounds => {
		const side = (a: number, b: number, pin: number): readonly [number, number] => {
			const [low, high] = range(a, b);
			const shift = pin - localX * a - localY * b;
			return [low + shift, high + shift];
		};
		const [left, right] = side(cos * flipX, -sin * flipY, pinX);
		const [bottom, top] = side(sin * flipX, cos * flipY, pinY);
		return { left, right, bottom, top, pinX, pinY };
	};
	const box = around((a, b) => [
		Math.min(0, a * width) + Math.min(0, b * height),
		Math.max(0, a * width) + Math.max(0, b * height),
	]);
	if (Math.abs(sin) < 1e-12 && cos > 0) return box;
	if (sheet.shape.kind === 'group') return undefined;
	const count = (sheet.geometryLists().length ? sheet : (sheet.master ?? sheet)).geometryLists().length;
	const paths = Array.from({ length: count }, (_, i) =>
		vsdSheetPath(sheet, VSD_FIRST_GEOMETRY_SECTION + i, calculate));
	if (!paths.length || paths.some((path) => !path || path.endless)) return undefined;
	const outline = around((a, b) => {
		const ranges = paths.map((path) => path!.range(a, b));
		return [Math.min(...ranges.map(([low]) => low)), Math.max(...ranges.map(([, high]) => high))];
	});
	// Quarter turns were not measured for outlines that do not fill the shape.
	const quarter = Math.abs(sin) < 1e-12 || Math.abs(cos) < 1e-12;
	const same = (['left', 'right', 'bottom', 'top'] as const).every((key) => Math.abs(box[key] - outline[key]) < 1e-6);
	return quarter && !same ? undefined : outline;
}
