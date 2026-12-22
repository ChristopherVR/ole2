/**
 * Shapes of one sheet (slide, master or notes page): lookup by identifier,
 * anchors, group transforms, flips and rotation ([MS-ODRAW] 2.2.13-2.2.16,
 * 2.2.38-2.2.40; [MS-PPT] 2.7.1-2.7.2).
 *
 * @module ppt/edit/shape-tree
 */

import { PptParseError } from '../record-stream.js';
import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { atom, childOf, patched, viewOf, type PptNode } from './record-node.js';
import { getProp, PROP, setProps } from './shape-props.js';
import { refuse } from './text-body.js';

export const FSP = {
	group: 0x1,
	child: 0x2,
	patriarch: 0x4,
	deleted: 0x8,
	ole: 0x10,
	hasMaster: 0x20,
	flipH: 0x40,
	flipV: 0x80,
	connector: 0x100,
	hasAnchor: 0x200,
	background: 0x400,
	hasType: 0x800,
} as const;

export interface Rect {
	x: number;
	y: number;
	width: number;
	height: number;
}
export interface FoundShape {
	/** The OfficeArtSpContainer that holds the shape's own properties. */
	shape: PptNode;
	/** Record to move or delete: the group container for a group shape. */
	unit: PptNode;
	parent: PptNode;
	/** SpContainers of the enclosing groups, innermost first. */
	groups: PptNode[];
}

export const fspOf = (shape: PptNode): PptNode => {
	const fsp = childOf(shape, OA.FSP);
	if (!fsp?.data || fsp.data.length !== 8) throw new PptParseError('Missing or invalid OfficeArtFSP');
	return fsp;
};
export const shapeIdOf = (shape: PptNode): number => viewOf(fspOf(shape).data!).getUint32(0, true);
export const shapeFlags = (shape: PptNode): number => viewOf(fspOf(shape).data!).getUint32(4, true);
export const setShapeFlags = (shape: PptNode, flags: number): void =>
	patched(fspOf(shape), (view) => view.setUint32(4, flags, true));

export function drawingOf(sheet: PptNode): PptNode {
	const drawing = childOf(sheet, RT.Drawing);
	const container = drawing && childOf(drawing, OA.DgContainer);
	if (!container) throw new PptParseError('Sheet has no drawing');
	return container;
}
/** The top group, whose first child is the drawing patriarch. */
export function patriarchOf(sheet: PptNode): PptNode {
	const group = childOf(drawingOf(sheet), OA.SpgrContainer);
	if (!group?.children?.length) throw new PptParseError('Drawing has no shape tree');
	return group;
}

/** Every shape below the patriarch in z-order, with its group chain. */
export function* shapesOf(sheet: PptNode): Generator<FoundShape> {
	yield* below(patriarchOf(sheet), []);
}
function* below(container: PptNode, groups: PptNode[]): Generator<FoundShape> {
	const children = container.children!;
	for (let i = 1; i < children.length; i++) {
		const unit = children[i]!;
		if (unit.type === OA.SpContainer && unit.children)
			yield { shape: unit, unit, parent: container, groups };
		else if (unit.type === OA.SpgrContainer && unit.children?.[0]?.type === OA.SpContainer) {
			const shape = unit.children[0];
			yield { shape, unit, parent: container, groups };
			yield* below(unit, [shape, ...groups]);
		}
	}
}
export function findShape(sheet: PptNode, shapeId: number): FoundShape {
	const matches = [...shapesOf(sheet)].filter((found) => shapeIdOf(found.shape) === shapeId);
	if (matches.length !== 1) refuse('Shape identity is missing or ambiguous');
	return matches[0]!;
}

const OA_ANCHORS = [OA.ClientAnchor, OA.ChildAnchor] as number[];
export function anchorOf(shape: PptNode): PptNode | undefined {
	const anchors = shape.children!.filter((child) => OA_ANCHORS.includes(child.type));
	if (anchors.length > 1) refuse('Shape has more than one anchor');
	return anchors[0];
}
/** The stored anchor rectangle in the shape's own coordinate space. */
export function readAnchor(shape: PptNode): Rect | undefined {
	const anchor = anchorOf(shape);
	if (!anchor?.data) return undefined;
	const view = viewOf(anchor.data);
	let edges: number[];
	if (anchor.type === OA.ChildAnchor && anchor.data.length === 16)
		edges = [0, 4, 8, 12].map((at) => view.getInt32(at, true));
	else if (anchor.type === OA.ClientAnchor && anchor.data.length === 8)
		edges = [2, 0, 4, 6].map((at) => view.getInt16(at, true));
	// PowerPoint reads the large form as left, top, right, bottom (measured by
	// writer/anchor-writer.ts), unlike the small form.
	else if (anchor.type === OA.ClientAnchor && anchor.data.length === 16)
		edges = [0, 4, 8, 12].map((at) => view.getInt32(at, true));
	else return undefined;
	return { x: edges[0]!, y: edges[1]!, width: edges[2]! - edges[0]!, height: edges[3]! - edges[1]! };
}
export function checkRect(rect: Rect): Rect {
	const { x, y, width, height } = rect;
	const values = [x, y, width, height, x + width, y + height];
	if (!values.every((v) => Number.isSafeInteger(v) && v >= -0x80000000 && v <= 0x7fffffff))
		refuse('Geometry must use integer master units within the 32-bit range');
	if (width < 0 || height < 0) refuse('Geometry must use nonnegative extents');
	return { x, y, width, height };
}
/** Store an anchor, widening a small client anchor when the values need it. */
export function writeAnchor(shape: PptNode, value: Rect, child: boolean): void {
	const { x, y, width, height } = checkRect(value);
	const right = x + width;
	const bottom = y + height;
	const w = new ByteWriter();
	const small = [x, y, right, bottom].every((v) => v >= -32768 && v <= 32767);
	let anchor = anchorOf(shape);
	// Some writers store an anchor without announcing it.
	setShapeFlags(shape, shapeFlags(shape) | FSP.hasAnchor);
	const large = anchor?.type === OA.ClientAnchor && anchor.data!.length === 16;
	if (child) w.i32(x).i32(y).i32(right).i32(bottom);
	else if (small && !large) w.i16(y).i16(x).i16(right).i16(bottom);
	else w.i32(x).i32(y).i32(right).i32(bottom);
	if (anchor) {
		if ((anchor.type === OA.ChildAnchor) !== child) refuse('Shape anchor does not match its group');
		anchor.data = w.toBytes();
		return;
	}
	anchor = atom(child ? OA.ChildAnchor : OA.ClientAnchor, w.toBytes());
	const at = shape.children!.findIndex(
		(node) => node.type === OA.ClientData || node.type === OA.ClientTextbox,
	);
	shape.children!.splice(at < 0 ? shape.children!.length : at, 0, anchor);
}
export function groupSpace(shape: PptNode): Rect | undefined {
	const node = childOf(shape, OA.FSPGR);
	if (!node?.data || node.data.length !== 16) return undefined;
	const view = viewOf(node.data);
	const [x, y, r, b] = [0, 4, 8, 12].map((at) => view.getInt32(at, true)) as [
		number,
		number,
		number,
		number,
	];
	return { x, y, width: r - x, height: b - y };
}

const degrees = (value: number): number => ((value % 360) + 360) % 360;
/** Stored rotation in degrees, normalised to [0, 360). */
const storedRotation = (shape: PptNode): number =>
	degrees(((getProp(shape, PROP.rotation) ?? 0) | 0) / 65536);
const isMirrored = (shape: PptNode): boolean => {
	const flags = shapeFlags(shape);
	return ((flags & FSP.flipH) !== 0) !== ((flags & FSP.flipV) !== 0);
};
/**
 * Clockwise rotation as PowerPoint shows it. The stored angle applies before
 * the flip, so a shape flipped along one axis turns the other way.
 */
export const rotationOf = (shape: PptNode): number =>
	isMirrored(shape) ? degrees(-storedRotation(shape)) : storedRotation(shape);
/** Store a rotation given as PowerPoint shows it, for the current flips. */
export function storeRotation(shape: PptNode, angle: number): void {
	const value = Math.round(degrees(isMirrored(shape) ? -angle : angle) * 65536);
	if (value || getProp(shape, PROP.rotation) !== undefined) setProps(shape, new Map([[PROP.rotation, value]]));
}
/** The anchor of a shape turned onto its side is stored with swapped extents. */
const isSideways = (angle: number): boolean =>
	(angle >= 45 && angle < 135) || (angle >= 225 && angle < 315);
const swapped = (rect: Rect): Rect => ({
	x: rect.x + (rect.width - rect.height) / 2,
	y: rect.y + (rect.height - rect.width) / 2,
	width: rect.height,
	height: rect.width,
});

export function setRotation(shape: PptNode, angle: number, child: boolean): void {
	if (!Number.isFinite(angle) || Math.abs(angle) > 32767) refuse('Rotation must be a finite angle');
	const before = isSideways(storedRotation(shape));
	storeRotation(shape, angle);
	const rect = readAnchor(shape);
	if (rect && isSideways(storedRotation(shape)) !== before) {
		const turned = swapped(rect);
		writeAnchor(
			shape,
			{ ...turned, x: Math.round(turned.x), y: Math.round(turned.y) },
			child,
		);
	}
}

export interface Placement {
	/** Unrotated frame in slide master units, as PowerPoint reports it. */
	frame: Rect;
	rotation: number;
	flipH: boolean;
	flipV: boolean;
}
const tidy = (value: number): number => Math.round(value * 1000) / 1000;

/** Resolve a shape through its groups to slide coordinates. */
export function placementOf(found: FoundShape, inherited?: Rect): Placement | undefined {
	const own = readAnchor(found.shape) ?? inherited;
	if (!own) return undefined;
	let rect = own;
	let rotation = rotationOf(found.shape);
	const flags = shapeFlags(found.shape);
	let flipH = (flags & FSP.flipH) !== 0;
	let flipV = (flags & FSP.flipV) !== 0;
	let turned = false;
	for (const group of found.groups) {
		const space = groupSpace(group);
		const outer = readAnchor(group);
		if (!space || !outer || !space.width || !space.height) return undefined;
		const groupRotation = rotationOf(group);
		const target = isSideways(storedRotation(group)) ? swapped(outer) : outer;
		const sx = target.width / space.width;
		const sy = target.height / space.height;
		// Scaling a shape that an inner group already turned would shear it.
		if (turned && Math.abs(sx / sy - 1) > 0.01) return undefined;
		rect = {
			x: target.x + (rect.x - space.x) * sx,
			y: target.y + (rect.y - space.y) * sy,
			width: rect.width * sx,
			height: rect.height * sy,
		};
		const groupFlags = shapeFlags(group);
		const mirrorH = (groupFlags & FSP.flipH) !== 0;
		const mirrorV = (groupFlags & FSP.flipV) !== 0;
		if (!mirrorH && !mirrorV && !groupRotation) continue;
		const cx = target.x + target.width / 2;
		const cy = target.y + target.height / 2;
		let dx = rect.x + rect.width / 2 - cx;
		let dy = rect.y + rect.height / 2 - cy;
		if (mirrorH) dx = -dx;
		if (mirrorV) dy = -dy;
		if (mirrorH !== mirrorV) rotation = -rotation;
		flipH = flipH !== mirrorH;
		flipV = flipV !== mirrorV;
		const angle = (groupRotation * Math.PI) / 180;
		const px = dx * Math.cos(angle) - dy * Math.sin(angle);
		const py = dx * Math.sin(angle) + dy * Math.cos(angle);
		rect = { ...rect, x: cx + px - rect.width / 2, y: cy + py - rect.height / 2 };
		rotation += groupRotation;
		turned ||= groupRotation !== 0;
	}
	if (isSideways(storedRotation(found.shape))) rect = swapped(rect);
	return {
		frame: {
			x: tidy(rect.x),
			y: tidy(rect.y),
			width: tidy(rect.width),
			height: tidy(rect.height),
		},
		rotation: tidy(degrees(rotation)),
		flipH,
		flipV,
	};
}

/** Convert a slide-space frame back to the shape's stored anchor. */
export function anchorForFrame(found: FoundShape, frame: Rect): Rect {
	if (![frame.x, frame.y, frame.width, frame.height].every(Number.isFinite))
		refuse('Geometry must use finite numbers');
	if (!placementOf(found, { x: 0, y: 0, width: 1, height: 1 }))
		refuse('Shape has no exact position on the slide inside its groups; set bounds instead');
	let rect = isSideways(storedRotation(found.shape)) ? swapped(frame) : { ...frame };
	for (const group of [...found.groups].reverse()) {
		const space = groupSpace(group);
		const outer = readAnchor(group);
		if (!space || !outer || !outer.width || !outer.height)
			refuse('Shape group has no usable coordinate space');
		const rotation = rotationOf(group);
		const target = isSideways(storedRotation(group)) ? swapped(outer) : outer;
		const flags = shapeFlags(group);
		if (rotation || flags & (FSP.flipH | FSP.flipV)) {
			// Undo the group's turn first, then its mirroring, around its centre.
			const cx = target.x + target.width / 2;
			const cy = target.y + target.height / 2;
			const px = rect.x + rect.width / 2 - cx;
			const py = rect.y + rect.height / 2 - cy;
			const angle = (-rotation * Math.PI) / 180;
			let dx = px * Math.cos(angle) - py * Math.sin(angle);
			let dy = px * Math.sin(angle) + py * Math.cos(angle);
			if (flags & FSP.flipH) dx = -dx;
			if (flags & FSP.flipV) dy = -dy;
			rect = { ...rect, x: cx + dx - rect.width / 2, y: cy + dy - rect.height / 2 };
		}
		const sx = space.width / target.width;
		const sy = space.height / target.height;
		rect = {
			x: space.x + (rect.x - target.x) * sx,
			y: space.y + (rect.y - target.y) * sy,
			width: rect.width * sx,
			height: rect.height * sy,
		};
	}
	return {
		x: Math.round(rect.x),
		y: Math.round(rect.y),
		width: Math.round(rect.width),
		height: Math.round(rect.height),
	};
}

/** Upright rectangle around a frame that is turned about its centre. */
export function turnedExtent({ frame, rotation }: Placement): Rect {
	const angle = (rotation * Math.PI) / 180;
	const cos = Math.abs(Math.cos(angle));
	const sin = Math.abs(Math.sin(angle));
	const width = frame.width * cos + frame.height * sin;
	const height = frame.width * sin + frame.height * cos;
	return {
		x: frame.x + (frame.width - width) / 2,
		y: frame.y + (frame.height - height) / 2,
		width,
		height,
	};
}
/** Stored anchor that shows a shape in the given frame, for its current rotation. */
export function storedFrame(shape: PptNode, frame: Rect): Rect {
	const rect = isSideways(storedRotation(shape)) ? swapped(frame) : frame;
	const x = Math.round(rect.x);
	const y = Math.round(rect.y);
	return { x, y, width: Math.round(rect.x + rect.width) - x, height: Math.round(rect.y + rect.height) - y };
}
