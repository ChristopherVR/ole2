/**
 * One edit of a compound file through random access. New content goes to new
 * sectors at the end of the file, then the changed parts of the tables, the
 * directory and the header are written. Nothing else moves.
 *
 * @module cfb-access/transaction
 */
import { UnsupportedOle2EditError } from '../ole2-document-error.js';
import { DIFSECT, DIR_ENTRY_SIZE, ENDOFCHAIN, FATSECT, FREESECT, MAXREGSECT, NOSTREAM } from '../ole2-parser-types.js';
import { counter, iterate, type CompoundFileStreamData } from '../ole2-tree-parts.js';
import { loadEntries, MINI_SECTOR, offsetOf, placesOf, type Container } from './container.js';
import { CompoundFileIoError, readAt, writeAt, type Step } from './io.js';
import { Runs, type SectorTable } from './tables.js';

/** [MS-CFB] 2.9: v3 files stay below 2 GiB. The same offset starts the v4 range lock sector (2.8). */
const RANGE_LOCK_OFFSET = 0x7fffff00;
const HEADER_FAT_SLOTS = 109;
/** Bytes that are gathered before they are written, and written at a time. */
const PART = 0x100000;
const ZEROS = new Uint8Array(0x10000);

export class Transaction {
	/** Number the next new sector gets. */
	#next: number;
	readonly #oldSize: number;
	readonly #lock: number;
	#headerChanged = false;
	readonly #directoryChanged = new Set<number>();
	#directoryCopied = false;
	readonly #released = new Runs();
	/** Ranges that hold nothing any more, besides the released sectors. */
	readonly #loose: (readonly [offset: number, length: number])[] = [];
	readonly #restore: () => void;
	#writing = false;
	/** The tables are written: the edit is in the file, whatever happens after. */
	#stored = false;

	constructor(readonly file: Container) {
		this.#next = file.sectorCount;
		this.#oldSize = file.source.size;
		this.#lock = file.majorVersion === 4 ? Math.floor(RANGE_LOCK_OFFSET / file.sectorSize) - 1 : -1;
		const { header, directory, directoryRuns, rootRuns, miniFatRuns } = file, sizes = [file.fatIds.length, file.difatIds.length, file.fat.size, file.miniFat.size] as const, rootSize = file.root.size, rootStart = file.root.startSector;
		this.#restore = () => {
			Object.assign(file, { header, directory, directoryRuns, rootRuns, miniFatRuns });
			[file.fatIds.length, file.difatIds.length, file.fat.size, file.miniFat.size] = sizes;
			file.root.size = rootSize;
			file.root.startSector = rootStart;
			file.fat.discard();
			file.miniFat.discard();
			file.chains.clear();
		};
	}

	// --- sectors ------------------------------------------------------------

	/** New sectors at the end of the file, not yet linked. */
	*take(count: number): Step<Runs> {
		const runs = new Runs(), { sectorSize } = this.file;
		for (let left = count; left > 0;) {
			if (this.#next === this.#lock) yield* this.file.fat.set(this.#next++, ENDOFCHAIN);
			const part = this.#next < this.#lock ? Math.min(left, this.#lock - this.#next) : left;
			runs.add(this.#next, part);
			this.#next += part;
			left -= part;
		}
		if (this.file.majorVersion === 3 && (this.#next + 1) * sectorSize > RANGE_LOCK_OFFSET) throw new UnsupportedOle2EditError('allocation-limit: a version 3 file stays below 2 GiB');
		if (this.#next > MAXREGSECT) throw new UnsupportedOle2EditError('allocation-limit: a compound file stays below 16 TiB');
		return runs;
	}
	/** Chain sectors one after the other. */
	*link(table: SectorTable, runs: Runs, before?: number): Step<void> {
		let previous = before;
		for (const [start, count] of runs) {
			if (previous !== undefined) yield* table.set(previous, start);
			for (let i = 0; i + 1 < count; i++) yield* table.set(start + i, start + i + 1);
			previous = start + count - 1;
		}
		if (previous !== undefined) yield* table.set(previous, ENDOFCHAIN);
	}
	*release(runs: Runs): Step<void> {
		for (const [start, count] of runs) for (let i = 0; i < count; i++) yield* this.file.fat.set(start + i, FREESECT);
		this.#released.append(runs);
	}
	*releaseMini(runs: Runs): Step<void> {
		for (const [start, count] of runs) for (let i = 0; i < count; i++) yield* this.file.miniFat.set(start + i, FREESECT);
		this.#loose.push(...placesOf(this.file, runs, 0, runs.length * MINI_SECTOR, true));
	}
	/** Bytes behind the end of a stream, in its last sector. */
	loosen(runs: Runs, size: number, mini: boolean): void {
		const unit = mini ? MINI_SECTOR : this.file.sectorSize;
		if (size % unit) this.#loose.push(...placesOf(this.file, runs, size, unit - (size % unit), mini));
	}
	/** New mini sectors at the end of the mini stream, which grows with them. */
	*takeMini(count: number): Step<Runs> {
		const { file } = this, { sectorSize, root } = file, per = sectorSize / 4;
		const first = Math.ceil(root.size / MINI_SECTOR), size = (first + count) * MINI_SECTOR;
		const more = Math.ceil(size / sectorSize) - file.rootRuns.length;
		if (more > 0) {
			const added = yield* this.take(more), last = file.rootRuns.length ? file.rootRuns.at(file.rootRuns.length - 1)[0] : undefined;
			yield* this.link(file.fat, added, last);
			yield* this.zero(added, 0, more * sectorSize, false);
			file.rootRuns = new Runs().append(file.rootRuns).append(added);
		}
		const pages = Math.ceil((first + count) / per) - file.miniFatRuns.length;
		if (pages > 0) {
			for (let i = 0; i < pages; i++) file.miniFat.fresh(file.miniFatRuns.length + i);
			const added = yield* this.take(pages), last = file.miniFatRuns.length ? file.miniFatRuns.at(file.miniFatRuns.length - 1)[0] : undefined;
			yield* this.link(file.fat, added, last);
			file.miniFatRuns = new Runs().append(file.miniFatRuns).append(added);
			this.setHeader(0x3c, file.miniFatRuns.at(0)[0]);
			this.setHeader(0x40, file.miniFatRuns.length);
		}
		root.size = size;
		root.startSector = file.rootRuns.at(0)[0];
		this.place(root.id, root.startSector, size);
		return new Runs().add(first, count);
	}

	// --- content ------------------------------------------------------------

	*zero(runs: Runs, offset: number, length: number, mini: boolean): Step<void> {
		for (const place of placesOf(this.file, runs, offset, length, mini)) yield* this.#zeroPlace(place);
	}
	*#zeroPlace([offset, length]: readonly [number, number]): Step<void> {
		for (let at = 0; at < length; at += ZEROS.length) yield* writeAt(this.file.source, offset + at, ZEROS.subarray(0, Math.min(ZEROS.length, length - at)));
	}
	/** Store bytes at a position of a chain. */
	*put(runs: Runs, offset: number, bytes: Uint8Array, mini: boolean): Step<void> {
		let at = 0;
		for (const [place, size] of placesOf(this.file, runs, offset, bytes.length, mini)) {
			yield* writeAt(this.file.source, place, bytes.subarray(at, at + size));
			at += size;
		}
	}
	/** Store a whole stream as it arrives, and fill its last sector with zeros. */
	*fill(runs: Runs, data: CompoundFileStreamData, mini: boolean): Step<void> {
		const size = data instanceof Uint8Array ? data.length : data.size;
		if (data instanceof Uint8Array) yield* this.put(runs, 0, data, mini);
		else {
			const count = counter(size), parts = iterate(data.parts());
			const iterator = Symbol.asyncIterator in parts ? parts[Symbol.asyncIterator]() : parts[Symbol.iterator]();
			const pending = new Uint8Array(PART);
			let used = 0, at = 0, done = false;
			try {
				for (;;) {
					this.file.feeding = true;
					let next: IteratorResult<Uint8Array>;
					try { next = (yield () => iterator.next()) as IteratorResult<Uint8Array>; } finally { this.file.feeding = false; }
					if (next.done) { done = true; break; }
					const part = count.add(next.value);
					if (used && used + part.length > PART) {
						yield* this.put(runs, at, pending.subarray(0, used), mini);
						at += used;
						used = 0;
					}
					if (part.length >= PART) { yield* this.put(runs, at, part, mini); at += part.length; }
					else { pending.set(part, used); used += part.length; }
				}
			} finally { if (!done) yield () => iterator.return?.(); }
			count.end();
			yield* this.put(runs, at, pending.subarray(0, used), mini);
		}
		const room = runs.length * (mini ? MINI_SECTOR : this.file.sectorSize);
		yield* this.zero(runs, size, room - size, mini);
	}

	// --- directory and header -----------------------------------------------

	setHeader(offset: number, value: number): void {
		if (!this.#headerChanged) { this.file.header = new Uint8Array(this.file.header); this.#headerChanged = true; }
		new DataView(this.file.header.buffer).setUint32(offset, value, true);
	}
	/** View of a directory slot that is going to change. */
	slot(id: number): DataView {
		if (!this.#directoryCopied) { this.file.directory = new Uint8Array(this.file.directory); this.#directoryCopied = true; }
		this.#directoryChanged.add(Math.floor((id * DIR_ENTRY_SIZE) / this.file.sectorSize));
		return new DataView(this.file.directory.buffer, id * DIR_ENTRY_SIZE, DIR_ENTRY_SIZE);
	}
	/** Where a stream begins and how long it is. */
	place(id: number, start: number, size: number): void {
		const view = this.slot(id);
		view.setUint32(116, start, true);
		view.setUint32(120, size % 0x100000000, true);
		view.setUint32(124, Math.floor(size / 0x100000000), true);
	}
	/** Number of an empty directory slot; the directory grows when there is none. */
	*newSlot(): Step<number> {
		const { file } = this;
		for (let id = 1; id * DIR_ENTRY_SIZE < file.directory.length; id++) if (!file.directory[id * DIR_ENTRY_SIZE + 66]) return id;
		const id = file.directory.length / DIR_ENTRY_SIZE, added = yield* this.take(1);
		yield* this.link(file.fat, added, file.directoryRuns.at(file.directoryRuns.length - 1)[0]);
		file.directoryRuns = new Runs().append(file.directoryRuns).append(added);
		if (file.majorVersion === 4) this.setHeader(0x28, file.directoryRuns.length);
		const grown = new Uint8Array(file.directory.length + file.sectorSize);
		grown.set(file.directory);
		file.directory = grown;
		this.#directoryCopied = true;
		for (let slot = id; slot * DIR_ENTRY_SIZE < grown.length; slot++) this.emptySlot(slot);
		return id;
	}
	emptySlot(id: number): void {
		const view = this.slot(id);
		new Uint8Array(view.buffer, view.byteOffset, DIR_ENTRY_SIZE).fill(0);
		for (const field of [68, 72, 76]) view.setUint32(field, NOSTREAM, true);
	}

	// --- end ----------------------------------------------------------------

	/** Give the tables room for the new sectors, and list them. Returns the changed DIFAT sectors. */
	*#grow(): Step<Map<number, Uint8Array>> {
		const { file } = this, { fatIds, difatIds, sectorSize, fat } = file, per = sectorSize / 4, listed = fatIds.length, chained = difatIds.length;
		for (let id = file.unused?.[0] ?? 0; id < (file.unused?.[1] ?? 0); id++) yield* fat.set(id, FREESECT);
		const one = function* (this: Transaction): Step<number> { return (yield* this.take(1)).at(0)[0]; }.bind(this);
		for (;;) {
			if (this.#next > fatIds.length * per) {
				fat.fresh(fatIds.length);
				const id = yield* one();
				fatIds.push(id);
				yield* fat.set(id, FATSECT);
			} else if (fatIds.length > HEADER_FAT_SLOTS + difatIds.length * (per - 1)) {
				const id = yield* one();
				difatIds.push(id);
				yield* fat.set(id, DIFSECT);
			} else break;
		}
		const pages = new Map<number, Uint8Array>();
		const page = function* (index: number): Step<DataView> {
			let bytes = pages.get(index);
			if (!bytes) {
				if (index < chained) bytes = new Uint8Array(yield* readAt(file.source, offsetOf(file, difatIds[index]!), sectorSize));
				else { bytes = new Uint8Array(sectorSize).fill(0xff); new DataView(bytes.buffer).setUint32(sectorSize - 4, ENDOFCHAIN, true); }
				pages.set(index, bytes);
			}
			return new DataView(bytes.buffer);
		};
		for (let i = chained; i < difatIds.length; i++) {
			yield* page(i);
			if (i) (yield* page(i - 1)).setUint32(sectorSize - 4, difatIds[i]!, true);
			else this.setHeader(0x44, difatIds[0]!);
		}
		for (let i = listed; i < fatIds.length; i++) {
			if (i < HEADER_FAT_SLOTS) this.setHeader(0x4c + i * 4, fatIds[i]!);
			else (yield* page(Math.floor((i - HEADER_FAT_SLOTS) / (per - 1)))).setUint32(((i - HEADER_FAT_SLOTS) % (per - 1)) * 4, fatIds[i]!, true);
		}
		if (fatIds.length > listed) this.setHeader(0x2c, fatIds.length);
		if (difatIds.length > chained) this.setHeader(0x48, difatIds.length);
		return new Map([...pages].map(([index, bytes]) => [difatIds[index]!, bytes]));
	}
	/** Write what changed. With `clear`, what the edit released is overwritten with zeros. */
	*commit(clear: boolean): Step<void> {
		const { file } = this, { source, sectorSize } = file;
		if (file.settle) yield () => file.settle!();
		const sectors = yield* this.#grow();
		for (const table of [file.fat, file.miniFat]) for (const [page, view] of table.changed) sectors.set(table.sectorOf(page)!, new Uint8Array(view.buffer));
		for (const position of this.#directoryChanged) sectors.set(file.directoryRuns.at(position)[0], file.directory.subarray(position * sectorSize, (position + 1) * sectorSize));
		// What lies behind the old end comes first, because nothing refers to it yet.
		const old = Math.floor(this.#oldSize / sectorSize) - 1;
		this.#writing = true;
		const order = [...sectors].sort(([a], [b]) => (a >= old ? 0 : 1) - (b >= old ? 0 : 1) || a - b);
		for (const [sector, bytes] of order) yield* writeAt(source, offsetOf(file, sector), bytes);
		if (this.#headerChanged) yield* writeAt(source, 0, file.header);
		if (source.flush) yield () => source.flush!();
		file.fat.written();
		file.miniFat.written();
		file.sectorCount = this.#next;
		file.fat.size = Math.min(file.sectorCount, file.fatIds.length * (sectorSize / 4));
		file.miniFat.size = Math.min(file.miniFatRuns.length * (sectorSize / 4), Math.floor(file.root.size / MINI_SECTOR));
		file.unused = undefined;
		yield* loadEntries(file);
		this.#writing = false;
		this.#stored = true;
		if (!clear) return;
		try {
			yield* this.zero(this.#released, 0, this.#released.length * sectorSize, false);
			for (const place of this.#loose) yield* this.#zeroPlace(place);
			if (source.flush) yield () => source.flush!();
		} catch (error) {
			throw new CompoundFileIoError(`The edit is stored, but what it released could not all be cleared: ${error instanceof Error ? error.message : String(error)}`, { cause: error });
		}
	}
	/** Forget the edit. Nothing in the old part of the file refers to what was added, so that can go. */
	*rollback(): Step<void> {
		const { file } = this, { source, sectorSize } = file;
		if (this.#stored) return;
		if (this.#writing) { file.interrupted = true; return; }
		this.#restore();
		if (source.size === this.#oldSize) return;
		if (source.truncate) {
			yield () => source.truncate!(this.#oldSize);
			source.size = this.#oldSize;
			return;
		}
		// The next edit lists these sectors as free.
		if (source.size % sectorSize) yield* writeAt(source, source.size, new Uint8Array(sectorSize - (source.size % sectorSize)));
		const from = file.unused?.[0] ?? file.sectorCount;
		file.sectorCount = source.size / sectorSize - 1;
		file.unused = [from, file.sectorCount];
	}
}
