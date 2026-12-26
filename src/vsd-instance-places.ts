/** The record by which Visio finds the shapes of a master in an instance.
 *
 * It belongs to the outer shape of the instance and holds, at the number of each shape of the master, the
 * shape of the page made from it. With a wrong place there Visio shows the instance, but does not calculate
 * the cells that it inherits when one of them changes. */
import {
	dataView,
	readVsdChunks,
	replaceVsdChunkData,
	spliceVsdBytes,
	type VsdChunk,
	type VsdSplice,
} from './vsd-chunks.js';
import { joinBytes, u32 } from './vsd-records.js';

const SHAPES = new Set([0x47, 0x48, 0x4d, 0x4e]);
const INSTANCE_BOUNDS = 0x28;
/** The bounds between the first id of the record and the places. */
const BOUNDS_SIZE = 32;
const LEAST_PLACES = 6;
/** Damaged files can name any number. */
const MAX_PLACES = 20_000;
/** Places in the header of a shape. */
const ROOT = 14;
const MASTER_SHAPE = 26;
const HEADER = 54;
const NONE = 0xffffffff;

/** The record of an instance: its outer shape, the bounds of the master's shape, and the shape of the
 * instance for each number of a shape in the master. */
export function vsdInstanceRecord(
	root: number,
	bounds: Uint8Array,
	shapes: ReadonlyMap<number, number>,
): Uint8Array {
	const known = [...shapes].filter(([number]) => number < MAX_PLACES);
	const places = new Array<number>(known.reduce((most, [number]) => Math.max(most, number + 1), LEAST_PLACES)).fill(NONE);
	for (const [number, id] of known) places[number] = id;
	return joinBytes([u32(root), bounds.subarray(0, BOUNDS_SIZE), u32(...places)]);
}

/** Put every shape at the number of the master's shape that it is made from, in the records of instances
 * that do not have their outer shape there. Earlier versions of this package wrote such records. */
export function placeVsdInstances(input: Uint8Array): Uint8Array {
	const view = dataView(input);
	const chunks = readVsdChunks(input);
	const headers = chunks.filter(({ type, length }) => SHAPES.has(type) && length >= HEADER);
	const roots = new Map<number, Map<number, number>>();
	for (const { id, start } of headers) {
		const root = view.getUint32(start + ROOT, true);
		if (root === NONE) continue;
		const places = roots.get(root) ?? new Map<number, number>();
		if (!places.size) roots.set(root, places);
		places.set(view.getUint32(start + MASTER_SHAPE, true), id);
	}
	const splices: VsdSplice[] = [];
	let sheet: VsdChunk | undefined;
	for (const chunk of chunks) {
		if (SHAPES.has(chunk.type)) sheet = chunk;
		if (chunk.type !== INSTANCE_BOUNDS || chunk.length < 4 + BOUNDS_SIZE || !sheet) continue;
		const shapes = roots.get(sheet.id);
		if (!shapes) continue;
		const own = view.getUint32(sheet.start + MASTER_SHAPE, true);
		const place = chunk.start + 4 + BOUNDS_SIZE + own * 4;
		if (place + 4 <= chunk.start + chunk.length && view.getUint32(place, true) === sheet.id) continue;
		const bounds = input.subarray(chunk.start + 4, chunk.start + 4 + BOUNDS_SIZE);
		splices.push(replaceVsdChunkData(input, chunk, vsdInstanceRecord(sheet.id, bounds, shapes)));
	}
	return splices.length ? spliceVsdBytes(input, splices) : input;
}
