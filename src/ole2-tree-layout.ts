/**
 * Sector layout of a new compound file: which sectors each stream and table
 * gets, worked out from the sizes alone, and the content in file order. The
 * file can therefore be written in parts, without a buffer of its size.
 *
 * Reference: [MS-CFB] 2.2 to 2.9
 *
 * @module ole2-tree-layout
 */
import {
	DIFSECT,
	DIR_ENTRY_SIZE,
	ENDOFCHAIN,
	ENTRY_TYPE_ROOT,
	ENTRY_TYPE_STORAGE,
	ENTRY_TYPE_STREAM,
	FATSECT,
	FREESECT,
	MAXREGSECT,
	NOSTREAM,
} from './ole2-parser-types.js';
import { writeFileTime } from './ole2-filetime.js';
import { compareDirEntryNames, encodeName } from './ole2-parser-write-helpers.js';
import { difatSectorsFor, HEADER_DIFAT_ENTRIES, writeHeader } from './ole2-parser-write-serialize.js';
import type { CompoundFileBuildOptions } from './ole2-tree-write.js';
import type { CompoundFilePartsNode, CompoundFileStreamData, CompoundFileStreamSource } from './ole2-tree-parts.js';

const MINI_SECTOR = 64;
/** [MS-CFB] 2.9: v3 files stay below 2 GiB. The same offset starts the v4 range lock sector (2.8). */
const RANGE_LOCK_OFFSET = 0x7fffff00;
/** Table sectors produced at a time. */
const TABLE_BATCH = 16;

interface Node {
	name: string;
	type: number;
	data?: CompoundFileStreamData;
	clsid?: Uint8Array;
	stateBits: number;
	created?: Date;
	modified?: Date;
	createdFileTime?: bigint;
	modifiedFileTime?: bigint;
	children: Node[];
	id: number;
	left: number;
	right: number;
	child: number;
	color: number;
	start: number;
}

function validateName(name: string): void {
	if (name.toUpperCase().length !== name.length) {
		throw new Error('CFB names with expanding uppercase mappings are unsupported');
	}
	if (!name.length || name.length > 31 || /[\x00\\/:!]/.test(name)) {
		throw new Error(`CFB name "${name}" must be 1-31 UTF-16 code units without NUL, \\, /, :, or !`);
	}
}

/** Balanced red-black sibling tree over name-sorted nodes (same shape as `buildDirectoryTree`). */
function linkSiblings(nodes: Node[]): number {
	if (!nodes.length) return NOSTREAM;
	let redLevel = 0;
	for (let remaining = nodes.length - 1; remaining >= 0; remaining = Math.floor(remaining / 2) - 1) redLevel++;
	const build = (low: number, high: number, level: number): number => {
		if (low > high) return NOSTREAM;
		const middle = Math.floor((low + high) / 2);
		const node = nodes[middle]!;
		node.left = build(low, middle - 1, level + 1);
		node.right = build(middle + 1, high, level + 1);
		node.color = level === redLevel ? 0 : 1;
		return node.id;
	};
	return build(0, nodes.length - 1, 0);
}

function buildTree(input: readonly CompoundFilePartsNode[], options: CompoundFileBuildOptions): Node[] {
	if (options.rootClsid && options.rootClsid.length !== 16) throw new Error('Root CLSID must contain 16 bytes');
	const root: Node = {
		name: 'Root Entry', type: ENTRY_TYPE_ROOT, clsid: options.rootClsid, stateBits: options.rootStateBits ?? 0,
		modified: options.rootModified, modifiedFileTime: options.rootModifiedFileTime, children: [], id: 0, left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, color: 1, start: ENDOFCHAIN,
	};
	const byKey = new Map<string, Node>([['', root]]);
	const keyOf = (path: readonly string[]) => path.map((name) => name.toUpperCase()).join('/');
	const ensure = (path: readonly string[]): Node => {
		const key = keyOf(path);
		const found = byKey.get(key);
		if (found) return found;
		const parent = ensure(path.slice(0, -1));
		if (parent.type === ENTRY_TYPE_STREAM) throw new Error(`"${path.slice(0, -1).join('/')}" is a stream, not a storage`);
		const name = path.at(-1)!;
		validateName(name);
		const node: Node = {
			name, type: ENTRY_TYPE_STORAGE, stateBits: 0, children: [], id: -1, left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, color: 1, start: 0,
		};
		parent.children.push(node);
		byKey.set(key, node);
		return node;
	};
	const declared = new Set<string>();
	for (const item of input) {
		if (!item.path.length) throw new Error('CFB node paths must name at least one entry');
		const key = keyOf(item.path);
		if (declared.has(key)) throw new Error(`Duplicate CFB path "${item.path.join('/')}"`);
		declared.add(key);
		if (item.clsid && item.clsid.length !== 16) throw new Error('CLSID must contain 16 bytes');
		const node = ensure(item.path);
		if (item.data) {
			if (node.children.length) throw new Error(`"${item.path.join('/')}" is a storage, not a stream`);
			node.type = ENTRY_TYPE_STREAM;
			node.data = item.data;
		}
		node.clsid = item.clsid;
		node.stateBits = item.stateBits ?? 0;
		node.created = item.created;
		node.modified = item.modified;
		node.createdFileTime = item.createdFileTime;
		node.modifiedFileTime = item.modifiedFileTime;
	}
	// Directory IDs in depth-first order; each storage's children sorted per [MS-CFB] 2.6.4.
	const ordered: Node[] = [];
	const visit = (node: Node) => {
		node.id = ordered.length;
		ordered.push(node);
		node.children.sort((a, b) => compareDirEntryNames(a.name, b.name));
		for (const child of node.children) visit(child);
	};
	visit(root);
	for (const node of ordered) node.child = linkSiblings(node.children);
	return ordered;
}

const sizeOf = (data: CompoundFileStreamData): number => data instanceof Uint8Array ? data.length : data.size;

/** A run of sectors by number in file order, in which the range lock sector is not counted. */
interface Run { readonly start: number; readonly count: number }

/** Content in file order: bytes, a source that produces them, or a number of zero bytes. */
export type CompoundFilePiece = Uint8Array | CompoundFileStreamSource | number;

export interface CompoundFilePlan {
	readonly size: number;
	/** Offset of the sector that the pieces skip, when the file reaches it. */
	readonly rangeLock: number | undefined;
	pieces(): Generator<CompoundFilePiece>;
}

export function planCompoundFile(nodes: readonly CompoundFilePartsNode[], options: CompoundFileBuildOptions): CompoundFilePlan {
	const majorVersion = options.majorVersion ?? 3;
	if (majorVersion !== 3 && majorVersion !== 4) throw new Error('Unsupported CFB major version');
	const sectorSize = majorVersion === 4 ? 4096 : 512, entriesPerSector = sectorSize / 4;
	const cutoff = options.miniStreamCutoff ?? 0x1000;
	const ordered = buildTree(nodes, options);
	const streams = ordered.filter((node) => node.type === ENTRY_TYPE_STREAM);
	for (const { data, name } of streams)
		if (!Number.isSafeInteger(sizeOf(data!)) || sizeOf(data!) < 0) throw new Error(`CFB stream "${name}" needs a size in whole bytes`);
	const mini = streams.filter((node) => sizeOf(node.data!) < cutoff), regular = streams.filter((node) => sizeOf(node.data!) >= cutoff);

	let next = 0;
	const allocate = (bytes: number): Run => { const start = next, count = Math.ceil(bytes / sectorSize); next += count; return { start, count }; };
	const runs = new Map<Node, Run>();
	for (const node of regular) runs.set(node, allocate(sizeOf(node.data!)));
	let miniSectors = 0;
	const miniRuns = new Map<Node, Run>();
	for (const node of mini) {
		const count = Math.ceil(sizeOf(node.data!) / MINI_SECTOR);
		miniRuns.set(node, { start: miniSectors, count });
		miniSectors += count;
	}
	const miniSize = miniSectors * MINI_SECTOR;
	const root = allocate(miniSize), directory = allocate(ordered.length * DIR_ENTRY_SIZE), miniFat = allocate(miniSectors * 4);

	// The range lock sector belongs to no run, so sectors from there on have a number one higher.
	const lockId = majorVersion === 4 ? Math.floor(RANGE_LOCK_OFFSET / sectorSize) - 1 : Infinity;
	const physical = (sector: number) => sector < lockId ? sector : sector + 1;
	const sectorsFor = (count: number) => count > lockId ? count + 1 : count;
	let fatCount = 1, difatCount = 0;
	for (;;) {
		difatCount = difatSectorsFor(fatCount, sectorSize);
		const needed = Math.ceil(sectorsFor(next + fatCount + difatCount) / entriesPerSector);
		if (needed <= fatCount) break;
		fatCount = needed;
	}
	const fat: Run = { start: next, count: fatCount }, difat: Run = { start: next + fatCount, count: difatCount };
	const total = sectorsFor(next + fatCount + difatCount), size = (total + 1) * sectorSize;
	if (majorVersion === 3 && size > RANGE_LOCK_OFFSET) throw new Error('CFB output above 2 GiB is unsupported in version 3; use majorVersion 4');
	if (total > MAXREGSECT) throw new Error('CFB output above 16 TiB is unsupported');

	const chains = [...runs.values(), root, directory, miniFat].filter((run) => run.count);
	const first = (run: Run) => run.count ? physical(run.start) : ENDOFCHAIN;

	/** Tables of 32-bit words, a batch of sectors at a time. */
	function* words(count: number, value: (index: number) => number): Generator<Uint8Array> {
		for (let sector = 0; sector < count; sector += TABLE_BATCH) {
			const bytes = new Uint8Array(Math.min(TABLE_BATCH, count - sector) * sectorSize), view = new DataView(bytes.buffer);
			for (let i = 0; i < bytes.length / 4; i++) view.setUint32(i * 4, value(sector * entriesPerSector + i), true);
			yield bytes;
		}
	}
	/** Entries are asked for in rising order. */
	function chainTable(list: readonly Run[], number: (sector: number) => number): (sector: number) => number | undefined {
		let index = 0;
		return (sector) => {
			while (index < list.length && sector >= list[index]!.start + list[index]!.count) index++;
			const run = list[index];
			if (!run || sector < run.start) return undefined;
			return sector + 1 < run.start + run.count ? number(sector + 1) : ENDOFCHAIN;
		};
	}
	function header(): Uint8Array {
		const bytes = new Uint8Array(sectorSize), view = new DataView(bytes.buffer);
		writeHeader(view, bytes, {
			numFATSectors: fatCount, firstDirSector: first(directory), miniStreamCutoff: cutoff,
			firstMiniFATSector: first(miniFat), numMiniFATSectors: miniFat.count,
			firstFATSector: first(fat), firstDIFATSector: first(difat), numDIFATSectors: difatCount,
		});
		for (let i = 0; i < Math.min(fatCount, HEADER_DIFAT_ENTRIES); i++) view.setUint32(0x4c + i * 4, physical(fat.start + i), true);
		if (majorVersion === 4) {
			view.setUint16(0x1a, 4, true);
			view.setUint16(0x1e, 12, true);
			view.setUint32(0x28, directory.count, true);
		}
		return bytes;
	}
	function directoryBytes(): Uint8Array {
		const out = new Uint8Array(directory.count * sectorSize), view = new DataView(out.buffer);
		// Unused directory slots stay zero (empty, name length 0) except their links.
		for (let slot = ordered.length; slot < out.length / DIR_ENTRY_SIZE; slot++) {
			for (const field of [68, 72, 76]) view.setUint32(slot * DIR_ENTRY_SIZE + field, NOSTREAM, true);
		}
		for (const node of ordered) {
			const at = node.id * DIR_ENTRY_SIZE;
			out.set(encodeName(node.name), at);
			view.setUint16(at + 64, (node.name.length + 1) * 2, true);
			out[at + 66] = node.type;
			out[at + 67] = node.id === 0 ? 1 : node.color;
			view.setUint32(at + 68, node.id === 0 ? NOSTREAM : node.left, true);
			view.setUint32(at + 72, node.id === 0 ? NOSTREAM : node.right, true);
			view.setUint32(at + 76, node.type === ENTRY_TYPE_STREAM ? NOSTREAM : node.child, true);
			if (node.clsid) out.set(node.clsid, at + 80);
			view.setUint32(at + 96, node.stateBits >>> 0, true);
			// [MS-CFB] 2.6.3: the root entry's creation time must be zero.
			if (node.id !== 0) writeFileTime(view, at + 100, node.created, node.createdFileTime);
			writeFileTime(view, at + 108, node.modified, node.modifiedFileTime);
			let start = 0, length = 0;
			if (node.type === ENTRY_TYPE_ROOT) { start = first(root); length = miniSize; }
			else if (node.type === ENTRY_TYPE_STREAM) {
				const run = runs.get(node), miniRun = miniRuns.get(node);
				length = sizeOf(node.data!);
				start = run ? first(run) : miniRun!.count ? miniRun!.start : ENDOFCHAIN;
			}
			view.setUint32(at + 116, start, true);
			view.setUint32(at + 120, length % 0x100000000, true);
			view.setUint32(at + 124, Math.floor(length / 0x100000000), true);
		}
		return out;
	}
	function* pieces(): Generator<CompoundFilePiece> {
		yield header();
		for (const node of regular) {
			yield node.data!;
			yield runs.get(node)!.count * sectorSize - sizeOf(node.data!);
		}
		for (const node of mini) {
			yield node.data!;
			yield miniRuns.get(node)!.count * MINI_SECTOR - sizeOf(node.data!);
		}
		yield root.count * sectorSize - miniSize;
		yield directoryBytes();
		const miniChain = chainTable([...miniRuns.values()].filter((run) => run.count), (sector) => sector);
		yield* words(miniFat.count, (index) => miniChain(index) ?? FREESECT);
		const chain = chainTable(chains, physical);
		yield* words(fatCount, (id) => {
			if (id >= total) return FREESECT;
			if (id === lockId) return ENDOFCHAIN;
			const sector = id < lockId ? id : id - 1;
			return sector >= difat.start ? DIFSECT : sector >= fat.start ? FATSECT : chain(sector)!;
		});
		const perSector = entriesPerSector - 1;
		yield* words(difatCount, (index) => {
			const sector = Math.floor(index / entriesPerSector), slot = index % entriesPerSector;
			if (slot === perSector) return sector + 1 < difatCount ? physical(difat.start + sector + 1) : ENDOFCHAIN;
			const listed = HEADER_DIFAT_ENTRIES + sector * perSector + slot;
			return listed < fatCount ? physical(fat.start + listed) : FREESECT;
		});
	}
	return { size, rangeLock: total > lockId ? (lockId + 1) * sectorSize : undefined, pieces };
}
