/**
 * Shape identifier clusters and shape counts of the drawing group
 * ([MS-ODRAW] 2.2.46-2.2.49).
 *
 * @module ppt/edit/drawing-ids
 */

import { PptParseError } from '../record-stream.js';
import { OA, RT } from '../record-types.js';
import { ByteWriter } from '../writer/byte-writer.js';
import { childOf, patched, viewOf, type PptNode } from './record-node.js';
import { drawingOf, shapeIdOf } from './shape-tree.js';
import { refuse } from './text-body.js';

const CLUSTER = 1024;
const MAX_SHAPE_ID = 0x03ffd7ff;

interface Dgg {
	node: PptNode;
	maxShapeId: number;
	shapes: number;
	drawings: number;
	clusters: Array<{ drawing: number; used: number }>;
}
function readDgg(document: PptNode): Dgg {
	const group = childOf(document, RT.DrawingGroup);
	const container = group && childOf(group, OA.DggContainer);
	const node = container && childOf(container, OA.Dgg);
	if (!node?.data || node.data.length < 16 || node.data.length % 8)
		throw new PptParseError('Presentation has no valid drawing group');
	const view = viewOf(node.data);
	const clusters: Dgg['clusters'] = [];
	for (let at = 16; at < node.data.length; at += 8)
		clusters.push({ drawing: view.getUint32(at, true), used: view.getUint32(at + 4, true) });
	return {
		node,
		maxShapeId: view.getUint32(0, true),
		shapes: view.getUint32(8, true),
		drawings: view.getUint32(12, true),
		clusters,
	};
}
function writeDgg(dgg: Dgg): void {
	const w = new ByteWriter()
		.u32(dgg.maxShapeId)
		.u32(dgg.clusters.length + 1)
		.u32(dgg.shapes)
		.u32(dgg.drawings);
	for (const cluster of dgg.clusters) w.u32(cluster.drawing).u32(cluster.used);
	dgg.node.data = w.toBytes();
}
function dgOf(sheet: PptNode): PptNode {
	const dg = childOf(drawingOf(sheet), OA.Dg);
	if (!dg?.data || dg.data.length !== 8) throw new PptParseError('Drawing has no valid header');
	return dg;
}
/** Shape records of a drawing, including the patriarch and the background. */
export function* allShapes(node: PptNode): Generator<PptNode> {
	if (node.type === OA.SpContainer && node.children) yield node;
	else for (const child of node.children ?? []) yield* allShapes(child);
}

/** Reserve the next shape identifier of a drawing. */
export function newShapeId(document: PptNode, sheet: PptNode): number {
	const dgg = readDgg(document);
	const dg = dgOf(sheet);
	const drawing = dg.instance;
	const used = new Set([...allShapes(drawingOf(sheet))].map(shapeIdOf));
	let id = 0;
	dgg.clusters.forEach((cluster, index) => {
		if (id || cluster.drawing !== drawing) return;
		const base = (index + 1) * CLUSTER;
		let next = cluster.used;
		for (const known of used) if (known >= base && known < base + CLUSTER) next = Math.max(next, known - base + 1);
		if (next >= CLUSTER) return;
		id = base + next;
		cluster.used = next + 1;
	});
	if (!id) {
		dgg.clusters.push({ drawing, used: 1 });
		id = dgg.clusters.length * CLUSTER;
	}
	if (id > MAX_SHAPE_ID) refuse('Presentation has no free shape identifiers');
	dgg.maxShapeId = Math.max(dgg.maxShapeId, id + 1);
	dgg.shapes++;
	writeDgg(dgg);
	patched(dg, (view) => {
		view.setUint32(0, view.getUint32(0, true) + 1, true);
		view.setUint32(4, id, true);
	});
	return id;
}
/** Account for shapes that were taken out of a drawing. */
export function forgetShapes(document: PptNode, sheet: PptNode, count: number): void {
	const dgg = readDgg(document);
	dgg.shapes = Math.max(0, dgg.shapes - count);
	writeDgg(dgg);
	patched(dgOf(sheet), (view) => view.setUint32(0, Math.max(0, view.getUint32(0, true) - count), true));
}
export function forgetDrawing(document: PptNode, sheet: PptNode): void {
	const dgg = readDgg(document);
	dgg.shapes = Math.max(0, dgg.shapes - viewOf(dgOf(sheet).data!).getUint32(0, true));
	dgg.drawings = Math.max(0, dgg.drawings - 1);
	writeDgg(dgg);
}

/** Give a copied sheet its own drawing; returns old to new shape identifiers. */
export function renumberDrawing(document: PptNode, sheet: PptNode): Map<number, number> {
	const dgg = readDgg(document);
	const dg = dgOf(sheet);
	const drawing = dgg.clusters.reduce((max, cluster) => Math.max(max, cluster.drawing), 0) + 1;
	if (drawing > 0xffe) refuse('Presentation has too many drawings');
	const ids = new Map<number, number>();
	let count = 0;
	let last = 0;
	for (const shape of allShapes(drawingOf(sheet))) {
		if (count % CLUSTER === 0) dgg.clusters.push({ drawing, used: 0 });
		last = dgg.clusters.length * CLUSTER + (count % CLUSTER);
		dgg.clusters[dgg.clusters.length - 1]!.used++;
		count++;
		const old = shapeIdOf(shape);
		if (ids.has(old)) refuse('Drawing has duplicate shape identifiers');
		ids.set(old, last);
		patched(childOf(shape, OA.FSP)!, (view) => view.setUint32(0, last, true));
	}
	if (last > MAX_SHAPE_ID) refuse('Presentation has no free shape identifiers');
	dgg.maxShapeId = Math.max(dgg.maxShapeId, last + 1);
	dgg.shapes += viewOf(dg.data!).getUint32(0, true);
	dgg.drawings++;
	writeDgg(dgg);
	dg.instance = drawing;
	patched(dg, (view) => view.setUint32(4, last, true));
	return ids;
}
