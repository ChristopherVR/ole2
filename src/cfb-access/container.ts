/**
 * Opens a compound file through random access. Only the directory, the list of
 * table sectors and a few pages of the tables are held in memory. What is
 * accepted and refused is the same as in `parseOle2`.
 *
 * @module cfb-access/container
 */
import { readDirectory } from '../ole2-directory.js';
import { ENTRY_TYPE_ROOT, MAXREGSECT, OLE_MAGIC, Ole2ParseError, type Ole2DirectoryEntry, type Ole2ParseWarning } from '../ole2-parser-types.js';
import { readAt, type Backing, type Step } from './io.js';
import { Runs, SectorTable } from './tables.js';

export const MINI_SECTOR = 64;
const HEADER_FAT_SLOTS = 109;
/** A directory of half a million entries. Files with more are refused, because it is held in memory. */
const MAX_DIRECTORY = 0x4000000;

/** What is known about an open file. Edits change it only when they are complete. */
export interface Container {
	readonly source: Backing;
	readonly majorVersion: 3 | 4;
	readonly sectorSize: number;
	readonly cutoff: number;
	header: Uint8Array;
	/** Sectors after the header. */
	sectorCount: number;
	fatIds: number[];
	difatIds: number[];
	fat: SectorTable;
	directoryRuns: Runs;
	directory: Uint8Array;
	entries: Ole2DirectoryEntry[];
	root: Ole2DirectoryEntry;
	/** Sectors of the mini stream and of its table. */
	rootRuns: Runs;
	miniFatRuns: Runs;
	miniFat: SectorTable;
	warnings: Ole2ParseWarning[];
	/** Set once the allocation of every stream was checked. */
	audited: boolean;
	/** Sectors that a failed edit has left behind the end, from one up to another. */
	unused?: readonly [from: number, to: number] | undefined;
	/** Set when writing the tables failed half way, after which the file cannot be trusted. */
	interrupted?: boolean;
	/** Set while an edit waits for content from the caller, who may read from this file to produce it. */
	feeding?: boolean;
	/** Ends when the reads that began meanwhile have ended. */
	settle?: () => Promise<unknown>;
	/** Chains of streams that were read, by directory slot. */
	readonly chains: Map<number, Runs>;
}

const u32 = (bytes: Uint8Array, offset: number): number => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(offset, true);
export const offsetOf = (file: Pick<Container, 'sectorSize'>, sector: number): number => (sector + 1) * file.sectorSize;

function* sectorAt(source: Backing, sector: number, sectorSize: number): Step<Uint8Array> {
	const offset = (sector + 1) * sectorSize;
	if (sector > MAXREGSECT || offset + sectorSize > source.size) throw new Ole2ParseError(`Sector ${sector} at offset ${offset} exceeds file size ${source.size}`);
	return yield* readAt(source, offset, sectorSize);
}

/** Read whole sectors, neighbouring ones together. */
export function* readRuns(file: Pick<Container, 'source' | 'sectorSize'>, runs: Runs): Step<Uint8Array> {
	const out = new Uint8Array(runs.length * file.sectorSize);
	let at = 0;
	for (const [start, count] of runs) {
		const offset = offsetOf(file, start), length = count * file.sectorSize;
		if (offset + length > file.source.size) throw new Ole2ParseError(`Sector ${start + count - 1} exceeds file size ${file.source.size}`);
		out.set(yield* readAt(file.source, offset, length), at);
		at += length;
	}
	return out;
}

export function* openContainer(source: Backing): Step<Container> {
	if (!Number.isSafeInteger(source.size) || source.size < 512) throw new Ole2ParseError('Truncated OLE2 compound file header');
	const start = yield* readAt(source, 0, 512), warnings: Ole2ParseWarning[] = [];
	if (OLE_MAGIC.some((byte, i) => start[i] !== byte)) throw new Ole2ParseError('Not a valid OLE2 compound file');
	const half = (offset: number): number => start[offset]! | (start[offset + 1]! << 8);
	const majorVersion = half(0x1a);
	if (half(0x1c) !== 0xfffe) warnings.push({ code: 'byte-order', message: `Ignored byte order mark 0x${half(0x1c).toString(16)}` });
	if ((majorVersion !== 3 && majorVersion !== 4) || half(0x1e) !== (majorVersion === 3 ? 9 : 12) || half(0x20) !== 6) throw new Ole2ParseError('Unsupported OLE2 version or sector size');
	const sectorSize = majorVersion === 3 ? 512 : 4096;
	if (source.size < sectorSize) throw new Ole2ParseError('Truncated OLE2 sector');
	if (source.size % sectorSize) warnings.push({ code: 'unaligned-length', message: `File length ${source.size} is not a multiple of ${sectorSize}` });
	const header = new Uint8Array(sectorSize), sectorCount = Math.ceil(source.size / sectorSize) - 1;
	header.set(yield* readAt(source, 0, sectorSize));
	const fatCount = u32(header, 0x2c), miniFatCount = u32(header, 0x40), difatCount = u32(header, 0x48);
	if (fatCount > sectorCount || miniFatCount > sectorCount || difatCount > sectorCount) throw new Ole2ParseError('Allocation table count exceeds file size');

	const fatIds: number[] = [], difatIds: number[] = [];
	const list = (bytes: Uint8Array, from: number, slots: number): void => {
		for (let i = 0; i < slots && fatIds.length < fatCount; i++) { const id = u32(bytes, from + i * 4); if (id <= MAXREGSECT) fatIds.push(id); }
	};
	list(header, 0x4c, HEADER_FAT_SLOTS);
	const seen = new Set<number>();
	for (let id = u32(header, 0x44); difatIds.length < difatCount && id <= MAXREGSECT;) {
		if (seen.has(id)) throw new Ole2ParseError('Circular DIFAT chain');
		seen.add(id);
		difatIds.push(id);
		const bytes = yield* sectorAt(source, id, sectorSize);
		list(bytes, 0, sectorSize / 4 - 1);
		id = u32(bytes, sectorSize - 4);
	}
	if (difatIds.length !== difatCount || fatIds.length !== fatCount || new Set(fatIds).size !== fatCount || fatIds.some((id) => seen.has(id)))
		throw new Ole2ParseError('Invalid DIFAT allocation table');
	for (const id of fatIds) if (offsetOf({ sectorSize }, id) + sectorSize > source.size) throw new Ole2ParseError(`Sector ${id} exceeds file size ${source.size}`);

	const file = { source, majorVersion, sectorSize, cutoff: u32(header, 0x38), header, sectorCount, fatIds, difatIds, warnings, audited: false, chains: new Map() } as unknown as Container;
	file.fat = new SectorTable(source, sectorSize, (page) => file.fatIds[page], Math.min(sectorCount, fatCount * (sectorSize / 4)), 'FAT');
	const directoryStart = u32(header, 0x30);
	if (directoryStart > MAXREGSECT) throw new Ole2ParseError('Missing directory chain');
	file.directoryRuns = (yield* file.fat.follow(directoryStart, sectorCount, Math.floor(MAX_DIRECTORY / sectorSize) + 1)).runs;
	if (file.directoryRuns.length * sectorSize > MAX_DIRECTORY) throw new Ole2ParseError('The directory is too large');
	file.directory = yield* readRuns(file, file.directoryRuns);
	yield* loadEntries(file);

	file.rootRuns = new Runs();
	if (file.root.startSector <= MAXREGSECT) file.rootRuns = yield* streamRuns(file, file.root);
	file.miniFatRuns = new Runs();
	const miniStart = u32(header, 0x3c);
	if (miniStart <= MAXREGSECT) file.miniFatRuns = (yield* file.fat.follow(miniStart, sectorCount)).runs;
	if (file.miniFatRuns.length !== miniFatCount)
		warnings.push({ code: 'mini-fat-count', message: miniStart > MAXREGSECT ? `Header lists ${miniFatCount} mini FAT sectors but no chain` : `Header lists ${miniFatCount} mini FAT sectors; chain has ${file.miniFatRuns.length}` });
	file.miniFat = new SectorTable(source, sectorSize, (page) => page < file.miniFatRuns.length ? file.miniFatRuns.at(page)[0] : undefined, Math.min(file.miniFatRuns.length * (sectorSize / 4), Math.floor((file.rootRuns.length ? file.root.size : 0) / MINI_SECTOR)), 'mini FAT');
	return file;
}

/** Decode the directory again, after opening the file or changing it. */
export function* loadEntries(file: Container): Step<void> {
	const warnings: Ole2ParseWarning[] = [];
	const entries = readDirectory(file.directory, file.majorVersion, false, warnings);
	const bound = file.sectorCount * file.sectorSize;
	if (file.majorVersion === 4) for (const { size } of entries) if (!Number.isSafeInteger(size) || size > bound) throw new Ole2ParseError('Stream size exceeds supported file bounds');
	file.warnings = [...file.warnings.filter(({ code }) => !['size-high-bits', 'directory-link', 'unreachable-entry', 'invalid-unreachable-entry'].includes(code)), ...warnings];
	file.entries = entries;
	file.root = entries.find((entry) => entry.type === ENTRY_TYPE_ROOT)!;
	file.chains.clear();
}

export const isMini = (file: Container, entry: Ole2DirectoryEntry, size = entry.size): boolean => entry.type !== ENTRY_TYPE_ROOT && size < file.cutoff;

/** Sectors, or mini sectors, that hold a stream. */
export function* streamRuns(file: Container, entry: Ole2DirectoryEntry): Step<Runs> {
	if (!entry.size) return new Runs();
	const known = file.chains.get(entry.id);
	if (known) return known;
	const mini = isMini(file, entry), unit = mini ? MINI_SECTOR : file.sectorSize, needed = Math.ceil(entry.size / unit);
	if (mini && !file.rootRuns.length) throw new Ole2ParseError('Mini stream container not found');
	if (!mini && entry.size > file.sectorCount * file.sectorSize) throw new Ole2ParseError('Stream size exceeds file size');
	const { runs } = yield* (mini ? file.miniFat.follow(entry.startSector, file.miniFat.size, needed) : file.fat.follow(entry.startSector, file.sectorCount, needed));
	if (runs.length < needed) throw new Ole2ParseError(mini ? 'Truncated mini stream sector chain' : 'Truncated stream sector chain');
	if (file.chains.size >= 64) file.chains.delete(file.chains.keys().next().value!);
	file.chains.set(entry.id, runs);
	return runs;
}

/** Places of a stream's bytes in the file, in order, joined where they touch. */
export function* placesOf(file: Pick<Container, 'sectorSize' | 'rootRuns'>, runs: Runs, offset: number, length: number, mini: boolean): Generator<readonly [offset: number, length: number]> {
	const { sectorSize } = file;
	for (let at = offset, end = offset + length; at < end;) {
		if (!mini) {
			const [sector, count] = runs.at(Math.floor(at / sectorSize)), inside = at % sectorSize, size = Math.min(end - at, count * sectorSize - inside);
			yield [offsetOf(file, sector) + inside, size];
			at += size;
			continue;
		}
		const [sector, count] = runs.at(Math.floor(at / MINI_SECTOR)), inside = at % MINI_SECTOR, place = sector * MINI_SECTOR + inside;
		const [host, hosts] = file.rootRuns.at(Math.floor(place / sectorSize));
		const size = Math.min(end - at, count * MINI_SECTOR - inside, hosts * sectorSize - (place % sectorSize));
		yield [offsetOf(file, host) + (place % sectorSize), size];
		at += size;
	}
}

/** Part of a stream. */
export function* readStreamPart(file: Container, entry: Ole2DirectoryEntry, offset: number, length: number): Step<Uint8Array> {
	if (!length) return new Uint8Array(0);
	const runs = yield* streamRuns(file, entry), mini = isMini(file, entry);
	const out = new Uint8Array(length);
	let at = 0;
	for (const [place, size] of placesOf(file, runs, offset, length, mini)) {
		if (place + size > file.source.size) throw new Ole2ParseError(`The stream reaches past the end of the file (${file.source.size} bytes)`);
		out.set(yield* readAt(file.source, place, size), at);
		at += size;
	}
	return out;
}
