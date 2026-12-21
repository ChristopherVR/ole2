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

/** Blocks to add or remove. An added block has a parent (a stored or another added block) and the
 * position of its pointer in the parent's new bytes; its offset is set by the layout. The parent
 * table's new bytes must already hold the pointer, or lack a removed one. */
export interface VsdStructureChange {
	readonly add: readonly VsdBlock[];
	readonly remove: ReadonlySet<VsdBlock>;
}

/** A decoded block that is not stored yet. */
export function newVsdBlock(
	parent: VsdBlock,
	index: number,
	pointerOffset: number,
	type: number,
	format: number,
	bytes: Uint8Array,
): VsdBlock {
	return { parent, index, pointerOffset, type, format, bytes, offset: -1, length: 0 };
}

/** A block together with every block that is reached through it. */
export function vsdBlockTree(drawing: VsdDrawingData, root: VsdBlock): Set<VsdBlock> {
	const found = new Set([root]);
	// A block always follows its parent in reading order.
	for (const block of drawing.blocks) if (block.parent && found.has(block.parent)) found.add(block);
	return found;
}

/** Splice decoded blocks, move everything behind them and return the re-read document bytes. */
export function rewriteVsdBlocks(
	input: Uint8Array,
	drawing: VsdDrawingData,
	edits: ReadonlyMap<VsdBlock, readonly VsdSplice[]>,
	replaced: ReadonlyMap<VsdBlock, Uint8Array> = new Map(),
	structure?: VsdStructureChange,
): Uint8Array {
	const replacements = new Map<VsdBlock, Uint8Array>();
	for (const [block, splices] of edits) {
		if (Math.max(block.bytes.length, block.length) > VSD_COMPRESSION_FIT_MAX_BYTES) {
			throw new VsdError('compression-input-budget');
		}
		if (splices.length) replacements.set(block, spliceVsdBytes(block.bytes, splices));
	}
	for (const [block, bytes] of replaced) {
		if (replacements.has(block)) throw new VsdError('conflicting-block-edits');
		if (Math.max(bytes.length, block.length) > VSD_COMPRESSION_FIT_MAX_BYTES) {
			throw new VsdError('compression-input-budget');
		}
		replacements.set(block, bytes);
	}
	const stream = rebuildVsdStream(drawing, replacements, structure);
	const result = resizeCompoundFileStream(input, drawing.streamPath, stream);
	if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
	const next = readVsdDrawing(result.bytes);
	const kinds = (blocks: readonly VsdBlock[]): string =>
		blocks
			.map(({ type, format }) => type * 0x10000 + format)
			.sort((a, b) => a - b)
			.join();
	const kept = drawing.blocks.filter((block) => !structure?.remove.has(block));
	if (kinds(next.blocks) !== kinds([...kept, ...(structure?.add ?? [])])) {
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
	structure: VsdStructureChange = { add: [], remove: new Set() },
): Uint8Array {
	if (!drawing.writable) throw new VsdError('shared-or-overlapping-allocation');
	const emptyPointers = readEmptyPointers(drawing);
	const stream = drawing.stream;
	const size = viewOf(stream).getUint32(28, true);
	const stored = [...drawing.blocks].sort((a, b) => a.offset - b.offset);
	const anchors = placeNewBlocks(stored, structure.add);
	const blocks = [...anchors.keys()];
	const { remove } = structure;
	const children = new Map<VsdBlock, VsdBlock[]>();
	for (const block of blocks) {
		if (block.parent && !remove.has(block)) children.set(block.parent, [...(children.get(block.parent) ?? []), block]);
	}
	for (let i = 0; i < stored.length; i++) {
		const block = stored[i]!;
		if (!isVsdPointerTable(block) || block.format & 2) continue;
		const end = block.offset + block.length;
		// The trailer may be the last block; elsewhere the slot must lie before the next block.
		if ((stored[i + 1]?.offset ?? stream.length) < end + TABLE_SIZE_SLOT) {
			throw new VsdError('pointer-table-size-slot');
		}
	}

	const placed = new Map<VsdBlock, Placement>();
	for (const block of blocks) {
		const next = replacements.get(block);
		const bytes = next ?? (block.offset < 0 ? block.bytes : undefined);
		const encoded = remove.has(block)
			? new Uint8Array(0)
			: bytes
				? block.format & 2
					? compressVsdBlock(bytes)
					: bytes
				: stream.subarray(block.offset, block.offset + block.length);
		placed.set(block, { offset: block.offset, stored: encoded });
	}

	/** New position of an original stream position that lies outside every block's interior. */
	const locate = (position: number): number => {
		let low = 0;
		let high = stored.length;
		while (low < high) {
			const middle = (low + high) >>> 1;
			if (stored[middle]!.offset < position) low = middle + 1;
			else high = middle;
		}
		const previous = stored[low - 1];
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
			const anchor = anchors.get(block)!;
			cursor += anchor - source;
			source = anchor + block.length;
			const place = placed.get(block)!;
			if (place.offset !== cursor) {
				place.offset = cursor;
				stable = false;
			}
			if (isVsdPointerTable(block) && !remove.has(block)) {
				const next = encodeTable(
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
				if (next && !sameBytes(next, place.stored)) {
					place.stored = next;
					stable = false;
				}
			}
			cursor += place.stored.length + newTableSlot(block);
		}
		total = cursor + stream.length - source;
		if (total > VSD_MAX_BYTES) throw new VsdError('output-budget');
	}
	if (!stable) throw new VsdError('unstable-block-layout');

	const output = new Uint8Array(total);
	let cursor = 0;
	let source = 0;
	for (const block of blocks) {
		const anchor = anchors.get(block)!;
		output.set(stream.subarray(source, anchor), cursor);
		cursor += anchor - source;
		source = anchor + block.length;
		const place = placed.get(block)!;
		output.set(place.stored, cursor);
		cursor += place.stored.length + newTableSlot(block);
	}
	output.set(stream.subarray(source), cursor);

	const header = viewOf(output);
	const trailer = placed.get(blocks.find((block) => !block.parent)!)!;
	header.setUint32(28, size + total - stream.length, true);
	header.setUint32(TRAILER_POINTER + 8, trailer.offset, true);
	header.setUint32(TRAILER_POINTER + 12, trailer.stored.length, true);
	return output;
}

/** Every block in its new order with the stored position it takes. New blocks have no length and
 * go directly in front of their parent, which is where Visio writes them. */
function placeNewBlocks(
	stored: readonly VsdBlock[],
	add: readonly VsdBlock[],
): Map<VsdBlock, number> {
	const fresh = new Map<VsdBlock, VsdBlock[]>();
	for (const block of add) fresh.set(block.parent!, [...(fresh.get(block.parent!) ?? []), block]);
	const anchors = new Map<VsdBlock, number>();
	const place = (block: VsdBlock, anchor: number): void => {
		for (const child of fresh.get(block) ?? []) place(child, anchor);
		anchors.set(block, anchor);
	};
	for (const block of stored) place(block, block.offset);
	if (anchors.size !== stored.length + add.length) throw new VsdError('unresolved-new-block');
	return anchors;
}

/** Bytes behind a new uncompressed table; a stored one brings its own along. */
function newTableSlot(block: VsdBlock): number {
	return block.offset < 0 && isVsdPointerTable(block) && !(block.format & 2) ? TABLE_SIZE_SLOT : 0;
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
	if (!moved && !replacement && block.offset >= 0) return undefined;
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
