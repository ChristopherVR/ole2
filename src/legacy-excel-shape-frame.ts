/**
 * Position, size, rotation and flips of drawing shapes on a worksheet or in
 * a chart, through the groups they are in. A shape at the top level is anchored to cells, a member
 * of a group to the coordinate space of that group; both convert to one frame in
 * points here. The anchor of a shape that is turned onto its side is stored with
 * width and height exchanged, as in every OfficeArt drawing.
 *
 * @module legacy-excel-shape-frame
 */
import type { XlsBounds, XlsPlacementInput } from './legacy-excel-anchor.js';
import type { ShapeGrid } from './legacy-excel-chart-grid.js';
import { art, type ArtNode, type DrawingShape } from './legacy-excel-drawing.js';
import { ByteWriter, refuse } from './legacy-excel-stream-model.js';
import { atom, childOf } from './ppt/edit/record-node.js';
import { getProp, PROP } from './ppt/edit/shape-props.js';
import {
	anchorForFrame,
	FSP,
	placementOf,
	setShapeFlags,
	shapeFlags,
	storeRotation,
	turnedExtent,
	writeAnchor as writeChildAnchor,
	readAnchor as readChildAnchor,
	type FoundShape,
	type Rect,
} from './ppt/edit/shape-tree.js';
import { OA } from './ppt/record-types.js';

/** Units per point of the frames handed to the OfficeArt geometry. */
const SCALE = 1000;
/** Shape type of a form control. */
const HOST_CONTROL = 201;

export interface ShapeFrame extends XlsBounds {
	/** Clockwise, in degrees. */
	rotation: number;
	flipH: boolean;
	flipV: boolean;
}

const scaled = ({ left, top, width, height }: XlsBounds): Rect => ({
	x: Math.round(left * SCALE),
	y: Math.round(top * SCALE),
	width: Math.round(width * SCALE),
	height: Math.round(height * SCALE),
});
export const pointsOf = ({ x, y, width, height }: Rect): XlsBounds => ({
	left: x / SCALE,
	top: y / SCALE,
	width: width / SCALE,
	height: height / SCALE,
});

/** The positions of a shape: those of form controls in a chart sheet have another origin. */
export const gridFor = (type: number, grid: ShapeGrid): ShapeGrid => (type === HOST_CONTROL ? (grid.controls ?? grid) : grid);
const gridOf = (node: ArtNode, grid: ShapeGrid): ShapeGrid => gridFor(childOf(node, OA.FSP)?.instance ?? 0, grid);

/** The shape with its cell anchor replaced by a rectangle on the sheet. */
export function onSheet(node: ArtNode, grid: ShapeGrid): ArtNode {
	grid = gridOf(node, grid);
	const anchor = childOf(node, OA.ClientAnchor);
	const cells = grid.read(anchor?.data);
	if (!anchor || !cells) return node;
	const { x, y, width, height } = scaled(grid.bounds(cells));
	const data = new ByteWriter().u32(x).u32(y).u32(x + width).u32(y + height).done();
	const rect = atom(OA.ClientAnchor, data);
	return { ...node, children: node.children!.map((child) => (child === anchor ? rect : child)) };
}
const located = (shape: DrawingShape, grid: ShapeGrid): FoundShape => ({
	shape: onSheet(shape.node, grid),
	unit: shape.owner,
	parent: shape.parent,
	groups: shape.groups.map((group) => onSheet(group.node, grid)),
});

/** Where a shape is on the sheet; undefined when its groups distort it. */
export function frameOf(shape: DrawingShape, grid: ShapeGrid): ShapeFrame | undefined {
	const place = art(() => placementOf(located(shape, grid)));
	if (!place) return undefined;
	const { frame, rotation, flipH, flipV } = place;
	return { ...pointsOf(frame), rotation, flipH, flipV };
}

export const isSideways = (node: ArtNode): boolean => {
	const angle = ((((((getProp(node, PROP.rotation) ?? 0) | 0) / 65536) % 360) + 360) % 360);
	return (angle >= 45 && angle < 135) || (angle >= 225 && angle < 315);
};

/** Put a shape at a frame, keeping its rotation and flips. */
export function setFrame(shape: DrawingShape, frame: XlsBounds, grid: ShapeGrid): void {
	const { node } = shape;
	if (shape.grouped) {
		art(() => writeChildAnchor(node, anchorForFrame(located(shape, grid), scaled(frame)), true));
		refit(shape.groups, grid);
		return;
	}
	grid = gridOf(node, grid);
	const anchor = childOf(node, OA.ClientAnchor);
	const current = grid.read(anchor?.data);
	if (!anchor || !current) refuse('drawing-layout-not-supported');
	anchor.data = grid.write(grid.locate(isSideways(node) ? turned(frame) : frame, current.placement));
}
const turned = ({ left, top, width, height }: XlsBounds): XlsBounds => ({
	left: left + (width - height) / 2,
	top: top + (height - width) / 2,
	width: height,
	height: width,
});

/** Move or resize a shape by the input of the public API. */
export function placeShape(shape: DrawingShape, input: XlsPlacementInput, grid: ShapeGrid): void {
	const { node } = shape;
	if (!Object.values(input).some((value) => value !== undefined)) return;
	grid = gridOf(node, grid);
	const anchor = childOf(node, OA.ClientAnchor);
	const current = grid.read(anchor?.data);
	if (!shape.grouped && !isSideways(node)) {
		if (!anchor || !current) refuse('drawing-layout-not-supported');
		anchor.data = grid.write(grid.place(input, current, { width: 0, height: 0 }));
		return;
	}
	if (shape.grouped && input.placement !== undefined) refuse('object-in-group');
	const frame = frameOf(shape, grid) ?? refuse('object-in-group');
	const from = grid.locate(frame, current?.placement ?? 'move');
	const next = grid.place(input, from, { width: 0, height: 0 });
	setFrame(shape, grid.bounds(next), grid);
	if (input.placement !== undefined && anchor)
		anchor.data = grid.write({ ...grid.read(anchor.data)!, placement: input.placement });
}

/** Turn or mirror a shape around its centre. */
export function turnShape(
	shape: DrawingShape,
	change: { rotation?: number; flipH?: boolean; flipV?: boolean },
	grid: ShapeGrid,
): void {
	const { node } = shape;
	const { rotation, flipH, flipV } = change;
	if (rotation === undefined && flipH === undefined && flipV === undefined) return;
	if (rotation !== undefined && !(Number.isFinite(rotation) && Math.abs(rotation) <= 32767))
		refuse('invalid-shape-format');
	for (const flip of [flipH, flipV])
		if (flip !== undefined && typeof flip !== 'boolean') refuse('invalid-shape-format');
	// The shape's own turn, without that of its groups.
	const own = art(() => placementOf({ ...located(shape, grid), groups: [] })) ?? refuse('drawing-layout-not-supported');
	let flags = shapeFlags(node) & ~(FSP.flipH | FSP.flipV);
	if (flipH ?? own.flipH) flags |= FSP.flipH;
	if (flipV ?? own.flipV) flags |= FSP.flipV;
	setShapeFlags(node, flags);
	art(() => storeRotation(node, rotation ?? own.rotation));
	if (shape.grouped) {
		const { frame } = own;
		const rect = isSideways(node) ? swapped(frame) : frame;
		art(() => writeChildAnchor(node, rounded(rect), true));
		refit(shape.groups, grid);
	} else setFrame(shape, pointsOf(own.frame), grid);
}
export const swapped = ({ x, y, width, height }: Rect): Rect => ({
	x: x + (width - height) / 2,
	y: y + (height - width) / 2,
	width: height,
	height: width,
});
export const rounded = ({ x, y, width, height }: Rect): Rect => ({
	x: Math.round(x),
	y: Math.round(y),
	width: Math.round(width),
	height: Math.round(height),
});

/** Members of a group container, each with the shape that states its position. */
export const membersOf = (group: ArtNode): { unit: ArtNode; shape: ArtNode }[] =>
	(group.children ?? []).slice(1).flatMap((unit) => {
		const shape = unit.type === OA.SpgrContainer ? unit.children?.[0] : unit;
		return shape?.type === OA.SpContainer && shape.children ? [{ unit, shape }] : [];
	});

/** Smallest rectangle around rectangles. */
export function around(rects: readonly Rect[]): Rect {
	const x = Math.floor(Math.min(...rects.map((rect) => rect.x)));
	const y = Math.floor(Math.min(...rects.map((rect) => rect.y)));
	return {
		x,
		y,
		width: Math.max(1, Math.ceil(Math.max(...rects.map((rect) => rect.x + rect.width))) - x),
		height: Math.max(1, Math.ceil(Math.max(...rects.map((rect) => rect.y + rect.height))) - y),
	};
}

export const groupSpaceData = ({ x, y, width, height }: Rect): Uint8Array =>
	new ByteWriter().u32(x).u32(y).u32(x + width).u32(y + height).done();

/** Let the enclosing groups reach exactly around their members, innermost first. */
export function refit(groups: DrawingShape['groups'], grid: ShapeGrid): void {
	groups.forEach(({ node: leader, owner: group }, index) => {
		const space = childOf(leader, OA.FSPGR);
		if (!space?.data || space.data.length !== 16) return;
		// A turned or mirrored group would move with its centre.
		if (getProp(leader, PROP.rotation) || shapeFlags(leader) & (FSP.flipH | FSP.flipV)) return;
		const rects = membersOf(group).flatMap(({ unit, shape }) => {
			const place = art(() => placementOf({ shape, unit, parent: group, groups: [] }));
			return place ? [turnedExtent(place)] : [];
		});
		if (!rects.length) return;
		const next = around(rects);
		const view = new DataView(space.data.buffer, space.data.byteOffset, 16);
		const [x, y, right, bottom] = [0, 4, 8, 12].map((at) => view.getInt32(at, true)) as [number, number, number, number];
		if (right <= x || bottom <= y) return;
		const nested = index + 1 < groups.length;
		const outer = art(() => readChildAnchor(nested ? leader : onSheet(leader, grid)));
		if (!outer) return;
		const [sx, sy] = [outer.width / (right - x), outer.height / (bottom - y)];
		const rect = {
			x: outer.x + (next.x - x) * sx,
			y: outer.y + (next.y - y) * sy,
			width: next.width * sx,
			height: next.height * sy,
		};
		space.data = groupSpaceData(next);
		if (nested) art(() => writeChildAnchor(leader, rounded(rect), true));
		else {
			const anchor = childOf(leader, OA.ClientAnchor)!;
			const { placement } = grid.read(anchor.data)!;
			anchor.data = grid.write(grid.locate(pointsOf(rect), placement));
		}
	});
}
