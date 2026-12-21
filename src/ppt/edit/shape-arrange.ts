/**
 * Grouping, ungrouping and stacking order.
 *
 * @module ppt/edit/shape-arrange
 */

import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { forgetShapes, newShapeId } from './drawing-ids.js';
import { atom, childOf, container, viewOf, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { getProp, PROP, setTextProp } from './shape-props.js';
import { isAnimated } from './shape-structure.js';
import {
	anchorOf,
	findShape,
	FSP,
	placementOf,
	readAnchor,
	setShapeFlags,
	shapeFlags,
	storedFrame,
	storeRotation,
	turnedExtent,
	writeAnchor,
	type FoundShape,
	type Rect,
} from './shape-tree.js';
import { refuse } from './text-body.js';

/** Position among the shapes of the same slide or group, from back to front. */
export const stackIndex = (found: FoundShape): number => found.parent.children!.indexOf(found.unit) - 1;
export function restack(found: FoundShape, index: number): void {
	const units = found.parent.children!;
	const last = units.length - 2;
	const next = index === Infinity ? last : index;
	if (!Number.isInteger(next) || next < 0 || next > last) refuse('Stacking position is out of range');
	units.splice(units.indexOf(found.unit), 1);
	units.splice(next + 1, 0, found.unit);
}

/** Swap a shape's anchor for one of the other kind, for a move in or out of a group. */
function reanchor(shape: PptNode, rect: Rect, child: boolean): void {
	const old = anchorOf(shape);
	shape.children = shape.children!.filter((node) => node !== old);
	const flags = shapeFlags(shape);
	setShapeFlags(shape, child ? flags | FSP.child : flags & ~FSP.child);
	writeAnchor(shape, rect, child);
}

export function groupShapes(session: EditSession, sheetId: number, shapeIds: readonly number[], name: string | undefined): number {
	const sheet = session.edit(sheetId, 'Slide');
	if (shapeIds.length < 2 || new Set(shapeIds).size !== shapeIds.length) refuse('A group needs two or more different shapes');
	const members = shapeIds.map((id) => findShape(sheet, id));
	const parent = members[0]!.parent;
	if (members.some((found) => found.parent !== parent)) refuse('Only shapes of the same slide or group can be grouped');
	const inner = members[0]!.groups;
	if (inner.length) session.releaseMirrors({ ...members[0]!, shape: inner[0]! }, 'Shape group has an OOXML metroBlob mirror');
	const boxes = members.map((found) => {
		const client = childOf(found.shape, OA.ClientData);
		if (client && childOf(client, RT.OEPlaceholderAtom)) refuse('Placeholders cannot be grouped');
		if (getProp(found.shape, PROP.tableFlags)) refuse('Tables cannot be grouped');
		if (isAnimated(sheet, found.unit)) refuse('Animated shapes cannot be grouped; remove their effects first');
		// Local geometry: the enclosing groups stay as they are.
		return turnedExtent(placementOf({ ...found, groups: [] }) ?? refuse('Shape has no position'));
	});
	const x = Math.floor(Math.min(...boxes.map((box) => box.x)));
	const y = Math.floor(Math.min(...boxes.map((box) => box.y)));
	const bounds = {
		x,
		y,
		width: Math.max(1, Math.ceil(Math.max(...boxes.map((box) => box.x + box.width))) - x),
		height: Math.max(1, Math.ceil(Math.max(...boxes.map((box) => box.y + box.height))) - y),
	};
	const id = newShapeId(session.editDocument(), sheet);
	const space = new ByteWriter()
		.i32(bounds.x)
		.i32(bounds.y)
		.i32(bounds.x + bounds.width)
		.i32(bounds.y + bounds.height)
		.toBytes();
	const shape = container(OA.SpContainer, [
		atom(OA.FSPGR, space, 0, 1),
		atom(OA.FSP, new ByteWriter().u32(id).u32(FSP.group | FSP.hasAnchor | (inner.length ? FSP.child : 0)).toBytes(), 0, 2),
	]);
	setTextProp(shape, PROP.name, name ?? `Group ${id & 0x3ff}`);
	writeAnchor(shape, bounds, inner.length > 0);
	const units = members
		.map((found) => found.unit)
		.sort((a, b) => parent.children!.indexOf(a) - parent.children!.indexOf(b));
	const top = parent.children!.indexOf(units[units.length - 1]!) - (units.length - 1);
	for (const { shape: member } of members) reanchor(member, readAnchor(member)!, true);
	parent.children = parent.children!.filter((node) => !units.includes(node));
	parent.children.splice(top, 0, container(OA.SpgrContainer, [shape, ...units]));
	return id;
}

/** Replace a group by its members, which keep their place on the slide. */
export function ungroupShape(session: EditSession, sheetId: number, shapeId: number): number[] {
	const sheet = session.edit(sheetId, 'Slide');
	const found = findShape(sheet, shapeId);
	if (!(shapeFlags(found.shape) & FSP.group)) refuse('Shape is not a group');
	session.releaseMirrors(found, 'Shape group has an OOXML metroBlob mirror');
	if (getProp(found.shape, PROP.tableFlags)) refuse('A table cannot be ungrouped');
	if (childOf(found.shape, OA.ClientData)) refuse('Group has a link, placeholder or animation of its own; remove it first');
	const units = found.unit.children!.slice(1);
	const members = units.map((unit) => (unit.type === OA.SpgrContainer ? unit.children?.[0] : unit));
	const places = members.map((shape, i) => {
		if (shape?.type !== OA.SpContainer) refuse('Group has unknown members');
		return placementOf({ shape, unit: units[i]!, parent: found.unit, groups: [found.shape] }) ?? refuse('Group has no usable coordinate space');
	});
	members.forEach((shape, i) => {
		const { frame, rotation, flipH, flipV } = places[i]!;
		const flags = shapeFlags(shape!) & ~(FSP.flipH | FSP.flipV);
		setShapeFlags(shape!, flags | (flipH ? FSP.flipH : 0) | (flipV ? FSP.flipV : 0));
		storeRotation(shape!, rotation);
		reanchor(shape!, storedFrame(shape!, frame), found.groups.length > 0);
	});
	found.parent.children!.splice(found.parent.children!.indexOf(found.unit), 1, ...units);
	forgetShapes(session.editDocument(), sheet, 1);
	return members.map((shape) => viewOf(childOf(shape!, OA.FSP)!.data!).getUint32(0, true));
}
