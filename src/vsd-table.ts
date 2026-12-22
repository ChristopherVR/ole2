/** Pointer tables of binary Visio v11 streams.
 *
 * A table is a header, a pointer count, 18-byte pointers and an optional list that puts some of
 * the pointers in order. Children are known by their pointer index, so an index never changes:
 * removed pointers are cleared and new ones are appended. */
import { dataView } from './vsd-chunks.js';
import { VsdError, type VsdBlock } from './vsd-reader.js';

const POINTER = 18;
const COUNTS = 12;
/** Visio's size estimate in the table header: 27 bytes per pointer and 4 per ordered index. */
const POINTER_COST = 27;
const MAX_POINTERS = 100_000;

export class VsdPointerTable {
	readonly #shift: number;
	readonly #head: Uint8Array;
	readonly #last: Uint8Array;
	readonly #pointers: Uint8Array[] = [];
	/** Indexes in reading order. Most tables leave this empty and use index order. */
	order: number[] = [];

	constructor(readonly block: VsdBlock) {
		const { bytes, format } = block;
		this.#shift = format & 2 ? 4 : 0;
		const view = dataView(bytes);
		if (bytes.length < this.#shift + 8) throw new VsdError('pointer-table');
		const table = view.getUint32(this.#shift, true) + this.#shift - 4;
		if (table < this.#shift + 8 || table > bytes.length - COUNTS) throw new VsdError('pointer-table');
		const ordered = view.getUint32(table, true);
		const count = view.getUint32(table + 4, true);
		const first = table + COUNTS;
		if (count > MAX_POINTERS || ordered > count || first + count * POINTER + ordered * 4 > bytes.length) {
			throw new VsdError('pointer-count');
		}
		this.#head = bytes.slice(0, table);
		this.#last = bytes.slice(table + 8, first);
		for (let i = 0; i < count; i++) {
			this.#pointers.push(bytes.slice(first + i * POINTER, first + (i + 1) * POINTER));
		}
		for (let i = 0; i < ordered; i++) {
			this.order.push(view.getUint32(first + count * POINTER + i * 4, true));
		}
	}

	get length(): number {
		return this.#pointers.length;
	}

	/** Position of a pointer in the encoded table. */
	pointerOffset(index: number): number {
		return this.#head.length + COUNTS + index * POINTER;
	}

	isFree(index: number): boolean {
		return !!this.#pointers[index]?.every((value) => value === 0);
	}

	/** Set the kind of the block an index leads to; its position is filled in by the rebuild. */
	set(index: number, type: number, format: number): void {
		if (index >= MAX_POINTERS) throw new VsdError('pointer-count');
		while (this.#pointers.length <= index) this.#pointers.push(new Uint8Array(POINTER));
		const pointer = this.#pointers[index]!;
		pointer.fill(0);
		const view = dataView(pointer);
		view.setUint32(0, type, true);
		view.setUint16(16, format, true);
	}

	clear(index: number): void {
		this.#pointers[index]?.fill(0);
		this.order = this.order.filter((item) => item !== index);
	}

	/** Index of the first pointer of a type. */
	find(type: number): number | undefined {
		const index = this.#pointers.findIndex((pointer) => dataView(pointer).getUint32(0, true) === type);
		return index < 0 ? undefined : index;
	}

	/** Drop free pointers at the end, down to a length. */
	trim(length: number): void {
		while (this.#pointers.length > length && this.isFree(this.#pointers.length - 1)) this.#pointers.pop();
	}

	/** Change bytes of the header, which starts at the table's own size word. */
	get header(): DataView {
		return new DataView(this.#head.buffer, this.#shift, this.#head.length - this.#shift);
	}

	encode(): Uint8Array {
		const count = this.#pointers.length;
		const size = this.pointerOffset(count) + this.order.length * 4;
		const bytes = new Uint8Array(size + this.#shift);
		bytes.set(this.#head);
		const view = dataView(bytes);
		// The size word of a compressed table counts pointers at their cost in memory.
		if (this.#shift) view.setUint32(0, bytes.length + count * (POINTER_COST - POINTER), true);
		view.setUint32(this.#shift + 4, count * POINTER_COST + this.order.length * 4, true);
		view.setUint32(this.#head.length, this.order.length, true);
		view.setUint32(this.#head.length + 4, count, true);
		bytes.set(this.#last, this.#head.length + 8);
		this.#pointers.forEach((pointer, i) => bytes.set(pointer, this.pointerOffset(i)));
		this.order.forEach((index, i) => view.setUint32(size - (this.order.length - i) * 4, index, true));
		return bytes;
	}
}
