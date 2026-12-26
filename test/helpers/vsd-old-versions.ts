/** Gives a drawing of version 5 the form of versions 2 to 4.
 *
 * No drawing of these versions has a licence that lets it stand here. What the forms look like was
 * read from six drawings that Visio 2 to 4 saved; one of them exists in all three versions. */
import { decodeVsdBlock } from '../../src/vsd-compression.js';
import { join, viewOf, visioStream, withVisioStream } from './vsd-legacy.js';

const HEADER = 52;
const TRAILER = 36;
const ROOT = 0x14;
const COLORS = 0x16;
const [PAGE, STYLES, FONTS] = [0x15, 0x1a, 0x18];
const NAMES = 0xc9;
const OLD_NAMES = 0x34;
/** Where the pointers of a table start. */
const STARTS: Readonly<Record<number, number>> = { [ROOT]: 0x84, 0x1d: 0x20, 0x1e: 0x38, 0x0d: 0x14, [PAGE]: 0x44, [STYLES]: 0x14, [FONTS]: 0x30 };
const start = (type: number): number => STARTS[type] ?? (type >= 0x46 && type <= 0x4e ? 0x20 : 12);
/** Blocks that hold pages, masters or styles, and so their names. */
const NAMED = new Set([0x1d, 0x27, STYLES]);
const ONE_BLOCK = new Set([COLORS, 0x32, 0x29, 0x2e]);

interface Chunk {
	readonly type: number;
	readonly id: number;
	readonly level: number;
	readonly data: Uint8Array;
	readonly children: Chunk[];
}

/** Chunks with those of the next level inside them. */
function readChunks(bytes: Uint8Array): Chunk[] {
	const view = viewOf(bytes);
	const all: Chunk[] = [];
	for (let at = 0; at + 12 <= bytes.length && view.getUint16(at, true); ) {
		const length = view.getUint32(at + 8, true);
		const chunk: Chunk = {
			type: view.getUint16(at, true),
			id: view.getUint16(at + 2, true),
			level: bytes[at + 4]!,
			data: bytes.slice(at + 12, at + 12 + length),
			children: [],
		};
		all.findLast(({ level }) => level < chunk.level)?.children.push(chunk);
		all.push(chunk);
		at += 12 + length;
	}
	return all;
}

/** Lists that hold their records, with a directory of them behind. */
const PACKED = new Set([0x64, 0x65, 0x66, 0x68, 0x69, 0x6a, 0x6b, 0x6c, 0x6e, 0x6f, 0x70, 0x71]);
/** Old bytes in front of the directory, as Visio leaves them in a list that became shorter. */
function withGap(list: Uint8Array): Uint8Array {
	const directory = list.length - 4 - viewOf(list).getUint16(list.length - 4, true) * 4;
	return join(list.subarray(0, directory), new Uint8Array(12).fill(0xfe), list.subarray(directory));
}

/**
 * `gaps` leaves old bytes in lists; `plainMasters` gives masters a format that does not say they are
 * tables, as 29 of 156 public drawings of versions 3 and 4 have it.
 */
export function asOldVersion(file: Uint8Array, version: 2 | 3 | 4, gaps = false, plainMasters = false): Uint8Array {
	const old = visioStream(file);
	if (viewOf(old).getUint16(26, true) !== 5) throw new Error('needs a drawing of version 5');
	const parts: Uint8Array[] = [];
	let size = HEADER;
	const store = (type: number, format: number, bytes: Uint8Array): Uint8Array => {
		const pointer = new Uint8Array(16);
		const view = viewOf(pointer);
		view.setUint16(0, type, true);
		// The upper byte holds something else, here as in the drawings of Visio.
		view.setUint16(2, 0xc00 | (format & ~2), true);
		view.setUint32(8, size, true);
		view.setUint32(12, bytes.length, true);
		parts.push(bytes);
		size += bytes.length;
		return pointer;
	};
	const table = (head: Uint8Array, type: number, pointers: readonly Uint8Array[], order: Uint8Array): Uint8Array => {
		const first = head.slice(0, start(type));
		viewOf(first).setUint16(first.length - 2, pointers.length, true);
		return join(first, ...pointers, order);
	};
	const hasOldNames = (type: number, parent: number): boolean => version < 4 && type === NAMES && NAMED.has(parent);
	/** A chunk as a block, with a block for everything in it. */
	const single = ({ type, data, children }: Chunk, parent: number): Uint8Array => {
		if (hasOldNames(type, parent)) return store(OLD_NAMES, 0x40, data.slice(2));
		if (gaps && PACKED.has(type)) return store(type, 0x40, withGap(data));
		if (!children.length && !(type in STARTS) && start(type) === 12) return store(type, 0x40, data);
		return store(type, 0x50, tree({ type, data, children }));
	};
	const tree = ({ type, data, children }: Omit<Chunk, 'id' | 'level'>): Uint8Array => {
		const pointers = Array.from({ length: Math.max(0, ...children.map(({ id }) => id + 1)) }, () => new Uint8Array(16));
		for (const child of children) pointers[child.id] = single(child, type);
		return table(data, type, pointers, data.slice(start(type)));
	};
	const visit = (pointer: Uint8Array, parent: number): Uint8Array => {
		const view = viewOf(pointer);
		const [type, format] = [view.getUint16(0, true), view.getUint16(2, true)];
		const [offset, length] = [view.getUint32(8, true), view.getUint32(12, true)];
		if (!type || !length) return new Uint8Array(16);
		const stored = old.subarray(offset, offset + length);
		const mode = (format >>> 4) & 15;
		const stream = [8, 12, 13].includes(mode);
		let data = format & 2 ? decodeVsdBlock(stored, 1 << 26) : new Uint8Array(stored);
		if (format & 2 && !stream) data = data.slice(4);
		if (stream) {
			if (version > 2 && !(version === 3 && type === STYLES)) return store(type, format, data);
			const [top] = readChunks(data);
			if (version === 2) return store(type, (format & 15) | 0x50, tree(top!));
			return store(type, format, renamed(data));
		}
		if (mode !== 5 && type !== ROOT) return hasOldNames(type, parent) ? store(OLD_NAMES, format, data.slice(2)) : store(type, format, data);
		if (ONE_BLOCK.has(type)) return store(type, format, data);
		const first = start(type);
		const count = viewOf(data).getUint16(first - 2, true);
		const pointers = Array.from({ length: count }, (_, i) => visit(data.slice(first + i * 16, first + i * 16 + 16), type));
		const own = plainMasters && type === 0x1e ? (format & 15) | 0x40 : format;
		return store(type, own, table(data, type, pointers, data.slice(first + count * 16)));
	};
	/** A stream of styles with their names as version 3 has them. */
	const renamed = (bytes: Uint8Array): Uint8Array => join(...readChunks(bytes).map(({ type, id, level, data }) => {
		const own = type === NAMES ? data.slice(2) : data;
		const head = new Uint8Array(12);
		viewOf(head).setUint16(0, type === NAMES ? OLD_NAMES : type, true);
		viewOf(head).setUint16(2, id, true);
		head[4] = level;
		viewOf(head).setUint32(8, own.length, true);
		return join(head, own);
	}));
	const root = visit(old.slice(TRAILER, TRAILER + 16), 0);
	const head = old.slice(0, HEADER);
	viewOf(head).setUint16(26, version, true);
	viewOf(head).setUint32(28, size, true);
	head.set(root, TRAILER);
	const stream = join(head, ...parts);
	return version === 2 ? stream : withVisioStream(file, stream);
}
