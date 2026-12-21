/** Variable-size block writer for binary Visio v11 streams.
 *
 * Blocks keep their physical order and every byte between them. A changed block may grow or
 * shrink; later blocks move and each pointer to a moved or resized block is rewritten, which can
 * in turn resize the (compressed) pointer table that holds it.
 *
 * An uncompressed pointer table occupies four more bytes than its pointer records: the stored
 * length leaves out the size slot that a compressed table keeps as its decoded prefix. Visio
 * rejects a drawing whose table lost those bytes, so they always travel with the table. */
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { spliceVsdBytes, type VsdSplice } from './vsd-chunks.js';
import { VSD_COMPRESSION_FIT_MAX_BYTES } from './vsd-compression-fit.js';
import { compressVsdBlock } from './vsd-compression.js';
import {
	readVsdDrawing,
	VsdError,
	VSD_MAX_BYTES,
	type VsdBlock,
	type VsdDrawingData,
} from './vsd-reader.js';

/** Trailer pointer in the stream header: type, unused, offset, length, format. */
const TRAILER_POINTER = 36;
const TABLE_SIZE_SLOT = 4;
const MAX_LAYOUT_PASSES = 8;

export function isVsdPointerTable(block: VsdBlock): boolean {
	return block.format >>> 4 === 5 || block.type === 0x14;
}

function viewOf(bytes: Uint8Array): DataView {
	return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
}

/** A pointer to a zero-length block: it names a position in the stream but owns no bytes. */
interface EmptyPointer {
	pointerOffset: number;
	target: number;
}

/** Collect empty pointers per table. Every other stored pointer must lead to a decoded block;
 * anything else would dangle after a move. */
function readEmptyPointers(drawing: VsdDrawingData): Map<VsdBlock, EmptyPointer[]> {
	const offsets = new Set(drawing.blocks.map((block) => block.offset));
	const result = new Map<VsdBlock, EmptyPointer[]>();
	for (const block of drawing.blocks) {
		if (!isVsdPointerTable(block)) continue;
		const shift = block.format & 2 ? 4 : 0;
		const view = viewOf(block.bytes);
		const table = view.getUint32(shift, true) + shift - 4;
		const count = view.getInt32(table + 4, true);
		const empty: EmptyPointer[] = [];
		for (let i = 0; i < count; i++) {
			const pointerOffset = table + 12 + i * 18;
			const target = view.getUint32(pointerOffset + 8, true);
			const length = view.getUint32(pointerOffset + 12, true);
			if (length && !offsets.has(target)) throw new VsdError('unresolved-pointer');
			if (!length && target) empty.push({ pointerOffset, target });
		}
		if (empty.length) result.set(block, empty);
	}
	return result;
}

/** Splice decoded blocks, move everything behind them and return the re-read document bytes. */
export function rewriteVsdBlocks(
	input: Uint8Array,
	drawing: VsdDrawingData,
	edits: ReadonlyMap<VsdBlock, readonly VsdSplice[]>,
): Uint8Array {
	const replacements = new Map<VsdBlock, Uint8Array>();
	for (const [block, splices] of edits) {
		if (Math.max(block.bytes.length, block.length) > VSD_COMPRESSION_FIT_MAX_BYTES) {
			throw new VsdError('compression-input-budget');
		}
		replacements.set(block, spliceVsdBytes(block.bytes, splices));
	}
	const stream = rebuildVsdStream(drawing, replacements);
	const result = resizeCompoundFileStream(input, drawing.streamPath, stream);
	if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
	const next = readVsdDrawing(result.bytes);
	const same = (block: VsdBlock, index: number): boolean =>
		block.type === drawing.blocks[index]!.type && block.format === drawing.blocks[index]!.format;
	if (next.blocks.length !== drawing.blocks.length || !next.blocks.every(same)) {
		throw new VsdError('rebuild-verification');
	}
	return result.bytes;
}

interface Placement {
	offset: number;
	stored: Uint8Array;
}

/** Return the VisioDocument stream with the decoded bytes of the given blocks replaced. */
export function rebuildVsdStream(
	drawing: VsdDrawingData,
	replacements: ReadonlyMap<VsdBlock, Uint8Array>,
): Uint8Array {
	if (!drawing.writable) throw new VsdError('shared-or-overlapping-allocation');
	const emptyPointers = readEmptyPointers(drawing);
	const stream = drawing.stream;
	const size = viewOf(stream).getUint32(28, true);
	const blocks = [...drawing.blocks].sort((a, b) => a.offset - b.offset);
	const children = new Map<VsdBlock, VsdBlock[]>();
	for (const block of blocks) {
		if (block.parent) children.set(block.parent, [...(children.get(block.parent) ?? []), block]);
	}
	for (let i = 0; i < blocks.length; i++) {
		const block = blocks[i]!;
		if (!isVsdPointerTable(block) || block.format & 2) continue;
		const end = block.offset + block.length;
		// The trailer may be the last block; elsewhere the slot must lie before the next block.
		if ((blocks[i + 1]?.offset ?? stream.length) < end + TABLE_SIZE_SLOT) {
			throw new VsdError('pointer-table-size-slot');
		}
	}

	const placed = new Map<VsdBlock, Placement>();
	for (const block of blocks) {
		const next = replacements.get(block);
		const stored = next
			? block.format & 2
				? compressVsdBlock(next)
				: next
			: stream.subarray(block.offset, block.offset + block.length);
		placed.set(block, { offset: block.offset, stored });
	}

	/** New position of an original stream position that lies outside every block's interior. */
	const locate = (position: number): number => {
		let low = 0;
		let high = blocks.length;
		while (low < high) {
			const middle = (low + high) >>> 1;
			if (blocks[middle]!.offset < position) low = middle + 1;
			else high = middle;
		}
		const previous = blocks[low - 1];
		if (!previous) return position;
		const distance = position - previous.offset - previous.length;
		if (distance < 0) throw new VsdError('pointer-into-block');
		const place = placed.get(previous)!;
		return place.offset + place.stored.length + distance;
	};

	// Tables normally follow the blocks they point to, so the first pass settles and the second
	// confirms it. Other orders may need more passes because a table's own size can change.
	let total = 0;
	let stable = false;
	for (let pass = 0; pass < MAX_LAYOUT_PASSES && !stable; pass++) {
		stable = true;
		let cursor = 0;
		let source = 0;
		for (const block of blocks) {
			cursor += block.offset - source;
			source = block.offset + block.length;
			const place = placed.get(block)!;
			if (place.offset !== cursor) {
				place.offset = cursor;
				stable = false;
			}
			if (isVsdPointerTable(block)) {
				const stored = encodeTable(
					block,
					replacements.get(block),
					children.get(block),
					placed,
					(emptyPointers.get(block) ?? []).map((empty) => ({
						...empty,
						target: locate(empty.target),
						moved: locate(empty.target) !== empty.target,
					})),
				);
				if (stored && !sameBytes(stored, place.stored)) {
					place.stored = stored;
					stable = false;
				}
			}
			cursor += place.stored.length;
		}
		total = cursor + stream.length - source;
		if (total > VSD_MAX_BYTES) throw new VsdError('output-budget');
	}
	if (!stable) throw new VsdError('unstable-block-layout');

	const output = new Uint8Array(total);
	let cursor = 0;
	let source = 0;
	for (const block of blocks) {
		output.set(stream.subarray(source, block.offset), cursor);
		cursor += block.offset - source;
		const { stored } = placed.get(block)!;
		output.set(stored, cursor);
		cursor += stored.length;
		source = block.offset + block.length;
	}
	output.set(stream.subarray(source), cursor);

	const header = viewOf(output);
	const trailer = placed.get(blocks.find((block) => !block.parent)!)!;
	header.setUint32(28, size + total - stream.length, true);
	header.setUint32(TRAILER_POINTER + 8, trailer.offset, true);
	header.setUint32(TRAILER_POINTER + 12, trailer.stored.length, true);
	return output;
}

function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	return a.length === b.length && a.every((value, index) => value === b[index]);
}

/** Stored bytes of a pointer table for the current layout; undefined keeps the original bytes. */
function encodeTable(
	block: VsdBlock,
	replacement: Uint8Array | undefined,
	children: readonly VsdBlock[] | undefined,
	placed: ReadonlyMap<VsdBlock, Placement>,
	empty: readonly (EmptyPointer & { moved: boolean })[],
): Uint8Array | undefined {
	const moved =
		empty.some((pointer) => pointer.moved) ||
		children?.some((child) => {
			const place = placed.get(child)!;
			return place.offset !== child.offset || place.stored.length !== child.length;
		});
	if (!moved) return undefined;
	const bytes = (replacement ?? block.bytes).slice();
	const view = viewOf(bytes);
	for (const child of children ?? []) {
		const place = placed.get(child)!;
		view.setUint32(child.pointerOffset + 8, place.offset, true);
		view.setUint32(child.pointerOffset + 12, place.stored.length, true);
	}
	for (const { pointerOffset, target } of empty) view.setUint32(pointerOffset + 8, target, true);
	return block.format & 2 ? compressVsdBlock(bytes) : bytes;
}
