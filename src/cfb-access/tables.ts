/**
 * Allocation tables of a large compound file: read in pages, with chains kept
 * as runs of neighbouring sectors.
 *
 * @module cfb-access/tables
 */
import { ENDOFCHAIN, FREESECT, MAXREGSECT, Ole2ParseError } from '../ole2-parser-types.js';
import { readAt, type CompoundFileSource, type Step } from './io.js';

/** Table pages kept in memory, in bytes. Changed pages stay until they are written. */
const CACHE = 0x400000;

/** Sectors of a chain in order, as runs. */
export class Runs {
	/** First sector of each run. */
	readonly starts: number[] = [];
	/** Position in the chain at which each run begins. */
	readonly begins: number[] = [];
	length = 0;
	add(start: number, count = 1): this {
		if (!count) return this;
		const last = this.starts.length - 1;
		if (last < 0 || this.starts[last]! + this.length - this.begins[last]! !== start) {
			this.starts.push(start);
			this.begins.push(this.length);
		}
		this.length += count;
		return this;
	}
	*[Symbol.iterator](): Generator<readonly [start: number, count: number]> {
		for (let i = 0; i < this.starts.length; i++) yield [this.starts[i]!, (this.begins[i + 1] ?? this.length) - this.begins[i]!];
	}
	/** Sector at a position of the chain, and how many follow it without a gap, itself included. */
	at(index: number): readonly [sector: number, count: number] {
		if (index < 0 || index >= this.length) throw new Ole2ParseError('Position outside of an allocation chain');
		let low = 0, high = this.starts.length - 1;
		while (low < high) {
			const middle = (low + high + 1) >> 1;
			if (this.begins[middle]! <= index) low = middle; else high = middle - 1;
		}
		const inside = index - this.begins[low]!;
		return [this.starts[low]! + inside, (this.begins[low + 1] ?? this.length) - index];
	}
	/** Everything from a position on. */
	from(index: number): Runs {
		const rest = new Runs();
		for (let at = index; at < this.length;) { const [start, count] = this.at(at); rest.add(start, count); at += count; }
		return rest;
	}
	/** The first `count` sectors. */
	first(count: number): Runs {
		const part = new Runs();
		for (let at = 0; at < count;) { const [start, size] = this.at(at), take = Math.min(size, count - at); part.add(start, take); at += take; }
		return part;
	}
	append(other: Runs): this { for (const [start, count] of other) this.add(start, count); return this; }
}

/** A set of sector numbers that takes memory only for the parts in use. */
export class SectorSet {
	readonly #blocks = new Map<number, Uint32Array>();
	/** False when the number was there already. */
	add(sector: number): boolean {
		const key = Math.floor(sector / 0x8000), slot = sector % 0x8000;
		let block = this.#blocks.get(key);
		if (!block) this.#blocks.set(key, (block = new Uint32Array(0x400)));
		const bit = 1 << (slot & 31), word = slot >> 5;
		if (block[word]! & bit) return false;
		block[word]! |= bit;
		return true;
	}
	has(sector: number): boolean {
		const block = this.#blocks.get(Math.floor(sector / 0x8000)), slot = sector % 0x8000;
		return block !== undefined && (block[slot >> 5]! & (1 << (slot & 31))) !== 0;
	}
}

/** A table of 32-bit entries that is itself stored in sectors: the FAT or the mini FAT. */
export class SectorTable {
	readonly #pages = new Map<number, DataView>();
	/** Changed pages by their number. */
	readonly changed = new Map<number, DataView>();
	readonly #limit: number;
	constructor(
		private readonly source: CompoundFileSource,
		private readonly sectorSize: number,
		/** Where a page of the table is stored; undefined for one that has no sector yet. */
		readonly sectorOf: (page: number) => number | undefined,
		/** Number of entries that stand for something. */
		public size: number,
		private readonly label: string,
	) { this.#limit = Math.max(4, Math.floor(CACHE / sectorSize)); }
	get perPage(): number { return this.sectorSize / 4; }
	/** A page that is not in memory. Sectors never overlap the end of the file. */
	*#load(page: number): Step<DataView> {
		const sector = this.sectorOf(page);
		if (sector === undefined) throw new Ole2ParseError(`Missing ${this.label} chain entry`);
		const offset = (sector + 1) * this.sectorSize;
		if (offset + this.sectorSize > this.source.size) throw new Ole2ParseError(`Sector ${sector} at offset ${offset} exceeds file size ${this.source.size}`);
		const bytes = new Uint8Array(yield* readAt(this.source, offset, this.sectorSize)), view = new DataView(bytes.buffer);
		if (this.#pages.size >= this.#limit) this.#pages.delete(this.#pages.keys().next().value!);
		this.#pages.set(page, view);
		return view;
	}
	*#page(page: number): Step<DataView> {
		return this.changed.get(page) ?? this.#pages.get(page) ?? (yield* this.#load(page));
	}
	*get(index: number): Step<number> {
		if (index >= this.size) throw new Ole2ParseError(`Missing ${this.label} chain entry`);
		return (yield* this.#page(Math.floor(index / this.perPage))).getUint32((index % this.perPage) * 4, true);
	}
	/** Begin an empty page, before it gets a sector. */
	fresh(page: number): DataView {
		let view = this.changed.get(page);
		if (!view) this.changed.set(page, (view = new DataView(new Uint8Array(this.sectorSize).fill(0xff).buffer)));
		return view;
	}
	/** Change an entry. A page without a sector begins empty. */
	*set(index: number, value: number): Step<void> {
		const page = Math.floor(index / this.perPage);
		let view = this.changed.get(page);
		if (!view) {
			view = this.sectorOf(page) === undefined ? this.fresh(page) : yield* this.#page(page);
			this.#pages.delete(page);
			this.changed.set(page, view);
		}
		view.setUint32((index % this.perPage) * 4, value, true);
		this.size = Math.max(this.size, index + 1);
	}
	/** Forget changes that were written; the pages stay in memory as read ones. */
	written(): void {
		for (const [page, view] of this.changed) if (this.#pages.size < this.#limit) this.#pages.set(page, view);
		this.changed.clear();
	}
	/** Forget changes that were not written. */
	discard(): void { this.changed.clear(); this.#pages.clear(); }
	/**
	 * Follow a chain. With `needed`, it stops there, and `ended` tells whether the chain does too: a
	 * malformed end after that is the caller's to judge. Entries must be below `limit`.
	 */
	*follow(start: number, limit: number, needed?: number): Step<{ readonly runs: Runs; readonly end: number }> {
		const runs = new Runs(), seen = new SectorSet(), per = this.perPage;
		let current = start, page = -1, view: DataView | undefined;
		while (current <= MAXREGSECT) {
			if (needed !== undefined && runs.length >= needed) return { runs, end: current };
			if (!seen.add(current)) throw new Ole2ParseError(`Circular reference in ${this.label} chain at sector ${current}`);
			if (current >= limit || current >= this.size) throw new Ole2ParseError(`Missing ${this.label} chain entry`);
			runs.add(current);
			const next = Math.floor(current / per);
			if (next !== page) { page = next; view = yield* this.#page(page); }
			current = view!.getUint32((current % per) * 4, true);
		}
		if (current !== ENDOFCHAIN && (needed === undefined || runs.length < needed)) throw new Ole2ParseError(`Invalid ${this.label} chain terminator`);
		return { runs, end: current };
	}
	/** Every number below `limit` whose entry is free. */
	*free(limit: number): Step<Runs> {
		const runs = new Runs();
		for (let index = 0, end = Math.min(limit, this.size); index < end;) {
			const view = yield* this.#page(Math.floor(index / this.perPage)), stop = Math.min(end, (Math.floor(index / this.perPage) + 1) * this.perPage);
			for (; index < stop; index++) if (view.getUint32((index % this.perPage) * 4, true) === FREESECT) runs.add(index);
		}
		return runs;
	}
}
