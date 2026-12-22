/**
 * Deleting shapes together with everything that refers to them.
 *
 * @module ppt/edit/shape-structure
 */

import { OA } from '../record-types.js';
import { allShapes, forgetShapes } from './drawing-ids.js';
import { rehashed, releaseAnimations } from './animations.js';
import { releaseLinks } from './links.js';
import { releaseObjects } from './objects.js';
import { entryOf, LIST_SLIDES, outlineReference, removeOutlineText } from './outline.js';
import { releasePictures } from './pictures.js';
import { PPT10, readTag, writeTag } from './prog-tags.js';
import { childOf, childrenOf, patched, viewOf, walk, type PptNode } from './record-node.js';
import type { EditSession } from './session.js';
import { drawingOf, findShape, shapeIdOf } from './shape-tree.js';
import { keepTable } from './tables.js';
import { refuse } from './text-body.js';

const RT_ANIMATION_INFO = 0x1014;
const RT_VISUAL_SHAPE = 0x2afb;
const RT_BUILD = 0x2b03;
const RT_LINKED_SHAPE = 0x2ee6;
const CONNECTOR_RULE = 0xf012;

/** Shape identifier fields of a slide's animation and review records. */
export function* shapeReferences(records: readonly PptNode[]): Generator<{ node: PptNode; at: number }> {
	for (const root of records)
		for (const { node } of walk(root)) {
			const size = node.data?.length ?? 0;
			if (node.type === RT_VISUAL_SHAPE && size >= 12) {
				if (viewOf(node.data!).getUint32(4, true) === 1) yield { node, at: 8 };
			} else if (node.type === RT_BUILD && size >= 12) yield { node, at: 8 };
			else if (node.type === RT_LINKED_SHAPE && size >= 8) yield { node, at: 0 };
		}
}

export function connectorRules(sheet: PptNode): PptNode[] {
	const solver = childOf(drawingOf(sheet), OA.SolverContainer);
	return solver ? childrenOf(solver, CONNECTOR_RULE).filter((rule) => rule.data?.length === 24) : [];
}

/** Whether an effect or a build refers to a shape or one of its members. */
export function isAnimated(sheet: PptNode, unit: PptNode): boolean {
	const shapes = [...allShapes(unit)];
	const ids = new Set(shapes.map(shapeIdOf));
	return (
		shapes.some((shape) => {
			const client = childOf(shape, OA.ClientData);
			return client !== undefined && childOf(client, RT_ANIMATION_INFO) !== undefined;
		}) ||
		[...shapeReferences(readTag(sheet, PPT10) ?? [])].some(({ node, at }) =>
			ids.has(viewOf(node.data!).getUint32(at, true)),
		)
	);
}

export function deleteShape(session: EditSession, sheetId: number, shapeId: number): void {
	const sheet = session.edit(sheetId, 'Slide');
	const document = session.editDocument();
	const found = findShape(sheet, shapeId);
	keepTable(found, 'deleted');
	if (found.groups.length) {
		session.releaseMirrors({ ...found, shape: found.groups[0]!, groups: found.groups.slice(1) }, 'Shape group has an OOXML metroBlob mirror');
		if (found.parent.children!.length <= 2) refuse('A group must keep a shape; delete the group instead');
	}
	const shapes = [...allShapes(found.unit)];
	const removed = new Set(shapes.map(shapeIdOf));
	releaseAnimations(session, sheetId, removed);
	for (const { node, at } of shapeReferences(readTag(sheet, PPT10) ?? []))
		if (removed.has(viewOf(node.data!).getUint32(at, true))) refuse('Shape is used by a review');
	const outline = shapes.flatMap((shape) => {
		const reference = outlineReference(shape);
		return reference ? [viewOf(reference.data!).getUint32(0, true)] : [];
	});
	found.parent.children = found.parent.children!.filter((node) => node !== found.unit);
	// Later outline texts first, so earlier indexes stay valid.
	for (const index of outline.sort((a, b) => b - a))
		removeOutlineText(document, sheet, entryOf(document, LIST_SLIDES, sheetId), index);
	const animated = readTag(sheet, PPT10);
	if (animated) writeTag(sheet, PPT10, rehashed(sheet, animated));
	const drawing = drawingOf(sheet);
	const solver = childOf(drawing, OA.SolverContainer);
	if (solver) {
		solver.children = solver.children!.filter(
			(rule) => rule.type !== CONNECTOR_RULE || rule.data?.length !== 24 || !removed.has(viewOf(rule.data).getUint32(12, true)),
		);
		for (const rule of connectorRules(sheet))
			for (const [end, site] of [
				[4, 16],
				[8, 20],
			] as const)
				if (removed.has(viewOf(rule.data!).getUint32(end, true)))
					patched(rule, (view) => {
						view.setUint32(end, 0, true);
						view.setUint32(site, 0xffffffff, true);
					});
		solver.children = solver.children.filter(
			(rule) =>
				rule.type !== CONNECTOR_RULE ||
				rule.data?.length !== 24 ||
				viewOf(rule.data).getUint32(4, true) !== 0 ||
				viewOf(rule.data).getUint32(8, true) !== 0,
		);
		solver.instance = solver.children.length;
		if (!solver.children.length) drawing.children = drawing.children!.filter((node) => node !== solver);
	}
	releasePictures(document, shapes);
	forgetShapes(document, sheet, shapes.length);
	releaseObjects(session, shapes);
	releaseLinks(session, shapes);
}
