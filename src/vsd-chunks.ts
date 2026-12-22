/** Chunk records of a decoded binary Visio v11 block, and splices over them.
 *
 * Layout facts were read from libvisio's VSDParser and then checked against drawings saved by
 * Visio 16. A list chunk stores a sub-header length, the byte length of its child-id array, the
 * sub-header (whose last three words are the child count, the next free id and zero), the ids and
 * another zero word. Its declared length leaves out twelve of those bytes. */
import { VsdError } from './vsd-reader.js';

export const VSD_CHUNK_HEADER = 19;
const MAX_CHUNKS = 100_000;

export interface VsdChunk {
	readonly type: number;
	readonly id: number;
	/** Next free child id of a list chunk; zero for a plain record. */
	readonly list: number;
	readonly level: number;
	readonly marker: number;
	/** Offset of the chunk header in the decoded block. */
	readonly offset: number;
	/** Offset of the chunk data. */
	readonly start: number;
	/** Declared data length. */
	readonly length: number;
	/** First byte after the data and its trailer. */
	readonly end: number;
}

export interface VsdSplice {
	readonly offset: number;
	readonly remove: number;
	readonly insert: Uint8Array;
}

const LISTS_WITH_TRAILER = new Set([0x71, 0x70, 0x6b, 0x6a, 0x69, 0x66, 0x65, 0x2c]);
const CHUNKS_WITH_SEPARATOR = new Set([
	0x64, 0x65, 0x66, 0x69, 0x6a, 0x6b, 0x6f, 0x71, 0x92, 0xa9, 0xb4, 0xb6, 0xb9, 0xc7,
]);
const CONTROL_ROW = 0xaa;
const CHUNKS_WITHOUT_TRAILER = new Set([0x1f, 0xc9, 0x2d, 0xd1]);

export function vsdTrailerLength(type: number, list: number, level: number, marker: number): number {
	if (CHUNKS_WITHOUT_TRAILER.has(type)) return 0;
	let trailer = list || LISTS_WITH_TRAILER.has(type) ? 8 : 0;
	if (
		list ||
		(level === 2 && marker === 0x55) ||
		(level === 2 && marker === 0x54 && type === 0xaa) ||
		(level === 3 && marker !== 0x50 && marker !== 0x54)
	) {
		trailer += 4;
	}
	if (CHUNKS_WITH_SEPARATOR.has(type) && trailer !== 12 && trailer !== 4) trailer += 4;
	return trailer;
}

export function dataView(bytes: Uint8Array): DataView {
	return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

export function readVsdChunks(bytes: Uint8Array): VsdChunk[] {
	const view = dataView(bytes);
	const chunks: VsdChunk[] = [];
	let cursor = 0;
	for (;;) {
		while (cursor < bytes.length && bytes[cursor] === 0) cursor++;
		if (cursor === bytes.length) return chunks;
		if (bytes.length - cursor < VSD_CHUNK_HEADER) throw new VsdError('record-bounds');
		if (chunks.length >= MAX_CHUNKS) throw new VsdError('record-count');
		const type = view.getUint32(cursor, true);
		const list = view.getUint32(cursor + 8, true);
		const length = view.getUint32(cursor + 12, true);
		const level = view.getUint16(cursor + 16, true);
		const marker = bytes[cursor + 18]!;
		const start = cursor + VSD_CHUNK_HEADER;
		let trailer = vsdTrailerLength(type, list, level, marker);
		// Records of a master's top level and control rows end with a zero word too. No chunk
		// starts with one, so it belongs to this chunk and has to be copied along with it.
		const tail = start + length;
		if (!trailer && (marker === 0x51 || type === CONTROL_ROW) && tail + 4 <= bytes.length) {
			if (view.getUint32(tail, true) === 0) trailer = 4;
		}
		if (length + trailer > bytes.length - start) throw new VsdError('chunk-bounds');
		const end = start + length + trailer;
		const id = view.getUint32(cursor + 4, true);
		chunks.push({ type, id, list, level, marker, offset: cursor, start, length, end });
		cursor = end;
	}
}

/** Chunks below `chunks[index]`: everything that follows at a deeper level. */
export function vsdDescendants(chunks: readonly VsdChunk[], index: number): VsdChunk[] {
	const owner = chunks[index]!;
	let end = index + 1;
	while (end < chunks.length && chunks[end]!.level > owner.level) end++;
	return chunks.slice(index + 1, end);
}

export interface VsdListIds {
	readonly ids: number[];
	readonly subHeaderLength: number;
}

/** Child ids of a list chunk, in list order. */
export function readVsdListIds(bytes: Uint8Array, chunk: VsdChunk): VsdListIds {
	const view = dataView(bytes);
	const size = chunk.end - chunk.start;
	if (size < 12) throw new VsdError('list-bounds');
	const subHeaderLength = view.getUint32(chunk.start, true);
	const childBytes = view.getUint32(chunk.start + 4, true);
	if (
		subHeaderLength < 12 ||
		childBytes % 4 ||
		subHeaderLength > size - 12 ||
		childBytes !== size - 12 - subHeaderLength
	) {
		throw new VsdError('list-bounds');
	}
	const first = chunk.start + 8 + subHeaderLength;
	const ids = Array.from({ length: childBytes / 4 }, (_, i) => view.getUint32(first + i * 4, true));
	if (view.getUint32(first - 12, true) !== ids.length) throw new VsdError('list-count');
	return { ids, subHeaderLength };
}

/** Rewrite the header and id array of a list chunk for a new set of ordered children. */
export function replaceVsdListIds(
	bytes: Uint8Array,
	chunk: VsdChunk,
	ids: readonly number[],
	nextId = chunk.list,
): VsdSplice {
	const { subHeaderLength } = readVsdListIds(bytes, chunk);
	const idsStart = VSD_CHUNK_HEADER + 8 + subHeaderLength;
	const insert = new Uint8Array(idsStart + ids.length * 4 + 4);
	insert.set(bytes.subarray(chunk.offset, chunk.offset + idsStart));
	insert.set(bytes.subarray(chunk.end - 4, chunk.end), insert.length - 4);
	const view = dataView(insert);
	view.setUint32(8, nextId, true);
	view.setUint32(12, insert.length - VSD_CHUNK_HEADER - 12, true);
	view.setUint32(VSD_CHUNK_HEADER + 4, ids.length * 4, true);
	view.setUint32(idsStart - 12, ids.length, true);
	view.setUint32(idsStart - 8, nextId, true);
	ids.forEach((id, i) => view.setUint32(idsStart + i * 4, id, true));
	return { offset: chunk.offset, remove: chunk.end - chunk.offset, insert };
}

/** Replace a chunk's data and declared length; its trailer stays as it was. */
export function replaceVsdChunkData(
	bytes: Uint8Array,
	chunk: VsdChunk,
	data: Uint8Array,
): VsdSplice {
	const insert = new Uint8Array(VSD_CHUNK_HEADER + data.length);
	insert.set(bytes.subarray(chunk.offset, chunk.start));
	insert.set(data, VSD_CHUNK_HEADER);
	dataView(insert).setUint32(12, data.length, true);
	return { offset: chunk.offset, remove: VSD_CHUNK_HEADER + chunk.length, insert };
}

export function removeVsdChunk(chunk: VsdChunk): VsdSplice {
	return { offset: chunk.offset, remove: chunk.end - chunk.offset, insert: new Uint8Array(0) };
}

/** Apply non-overlapping splices to a decoded block. Inserts at one offset keep their order. */
export function spliceVsdBytes(bytes: Uint8Array, splices: readonly VsdSplice[]): Uint8Array {
	const ordered = splices
		.map((splice, index) => ({ splice, index }))
		.sort(
			(a, b) =>
				a.splice.offset - b.splice.offset ||
				// An insertion goes in front of what is replaced at the same place.
				Number(a.splice.remove > 0) - Number(b.splice.remove > 0) ||
				a.index - b.index,
		)
		.map(({ splice }) => splice);
	let length = bytes.length;
	for (const { remove, insert } of ordered) length += insert.length - remove;
	const output = new Uint8Array(length);
	let source = 0;
	let target = 0;
	for (const { offset, remove, insert } of ordered) {
		if (offset < source || remove > bytes.length - offset) throw new VsdError('splice-overlap');
		output.set(bytes.subarray(source, offset), target);
		target += offset - source;
		output.set(insert, target);
		target += insert.length;
		source = offset + remove;
	}
	output.set(bytes.subarray(source), target);
	return output;
}
