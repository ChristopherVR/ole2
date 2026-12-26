/** Gives every pointer of a version 11 drawing a block of its own.
 *
 * Visio follows each pointer by itself, so two pointers may lead to one place, to places that overlap,
 * or to one table that they read in two ways. No program is known to write that, and a drawing of
 * that kind cannot be changed in one place alone. The first pointer to a place keeps it, and what
 * another one needs there is copied behind the last block. */
import { compressVsdBlock } from './vsd-compression.js';
import { dataView } from './vsd-chunks.js';
import { decompressVsdBlock, isVsdTable, VSD_MAX_BYTES, VsdError } from './vsd-reader.js';

const POINTER = 18;
/** Trailer pointer in the stream header. */
const TRAILER = 36;
const SIZE = 28;
/** Bytes behind an uncompressed table, which its length leaves out. */
const TABLE_SLOT = 4;
const MAX_POINTERS = 100_000;
const MAX_DEPTH = 64;

interface Place {
	readonly offset: number;
	readonly length: number;
}

/** Offset and number of the pointers of a table. */
function pointersOf(bytes: Uint8Array, shift: number): readonly [first: number, count: number] {
	const view = dataView(bytes);
	const table = bytes.length < shift + 8 ? NaN : view.getUint32(shift, true) + shift - 4;
	if (!(table >= shift + 8 && table <= bytes.length - 12)) throw new VsdError('pointer-table');
	const count = view.getUint32(table + 4, true);
	if (count > (bytes.length - table - 12) / POINTER) throw new VsdError('pointer-count');
	return [table + 12, count];
}

/** The stream with every shared block copied; the same one if nothing is shared. */
export function unshareVsdStream(stream: Uint8Array): Uint8Array {
	const size = dataView(stream).getUint32(SIZE, true);
	const taken: Place[] = [];
	const added: Uint8Array[] = [];
	const active = new Set<string>();
	let end = size;
	let pointers = 0;
	let budget = VSD_MAX_BYTES;

	const isFree = ({ offset, length }: Place): boolean =>
		!taken.some((other) => offset < other.offset + other.length && other.offset < offset + length);
	const append = (bytes: Uint8Array, room: number): Place => {
		const place = { offset: end, length: bytes.length };
		const slot = new Uint8Array(bytes.length + room);
		slot.set(bytes);
		added.push(slot);
		end += slot.length;
		if (end > VSD_MAX_BYTES) throw new VsdError('output-budget');
		return place;
	};
	/** Copy or keep the block of the pointer at `at`, and lead the pointer to it. */
	const settle = (owner: Uint8Array, at: number, depth: number): boolean => {
		const view = dataView(owner);
		const type = view.getUint32(at, true);
		const old = { offset: view.getUint32(at + 8, true), length: view.getUint32(at + 12, true) };
		const format = view.getUint16(at + 16, true);
		if (!type || !old.length) return false;
		if (depth > MAX_DEPTH || ++pointers > MAX_POINTERS) throw new VsdError('traversal-limit');
		if (old.offset + old.length > size) throw new VsdError('pointer-bounds');
		const key = `${old.offset} ${old.length} ${type} ${format}`;
		if (active.has(key)) throw new VsdError('pointer-cycle');
		const kept = isFree(old);
		if (kept) taken.push(old);
		const stored = stream.subarray(old.offset, old.offset + old.length);
		let next: Uint8Array | undefined;
		const table = isVsdTable(type, format);
		if (table) {
			const shift = format & 2 ? 4 : 0;
			const bytes = shift ? decompressVsdBlock(stored, budget) : stored.slice();
			budget -= bytes.length;
			if (budget < 0) throw new VsdError('decoded-budget');
			active.add(key);
			const [first, count] = pointersOf(bytes, shift);
			let changed = false;
			for (let i = 0; i < count; i++) changed = settle(bytes, first + i * POINTER, depth + 1) || changed;
			active.delete(key);
			if (changed) next = shift ? compressVsdBlock(bytes) : bytes;
		}
		if (kept && !next) return false;
		const place = append(next ?? stored, table && !(format & 2) ? TABLE_SLOT : 0);
		view.setUint32(at + 8, place.offset, true);
		view.setUint32(at + 12, place.length, true);
		return true;
	};

	const header = stream.slice(0, TRAILER + POINTER);
	if (!settle(header, TRAILER, 0)) return stream;
	dataView(header).setUint32(SIZE, end, true);
	const output = new Uint8Array(end + stream.length - size);
	output.set(stream.subarray(0, size));
	output.set(header);
	let at = size;
	for (const bytes of added) {
		output.set(bytes, at);
		at += bytes.length;
	}
	output.set(stream.subarray(size), at);
	return output;
}
