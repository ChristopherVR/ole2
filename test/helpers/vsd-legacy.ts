/** Makes drawings of versions 5 and 6 for tests: changes blocks of a sample, and gives records that
 * Visio 16 wrote the form that version 6 has. */
import { readVsdRecordCells, vsdCellLayout } from '../../src/vsd-cells.js';
import { readVsdChunks } from '../../src/vsd-chunks.js';
import { decodeVsdBlock } from '../../src/vsd-compression.js';
import { buildCompoundFile, listCompoundFile } from '../../src/ole2-tree-write.js';

const ROOT = 0x14;
const TRAILER = 36;
const STARTS: Readonly<Record<number, number>> = { [ROOT]: 0x84, 0x1d: 0x20, 0x1e: 0x38, 0x0d: 0x14 };
/** Where the pointers of a table of version 5 start. */
const start5 = (type: number): number => STARTS[type] ?? (type >= 0x46 && type <= 0x4e ? 0x20 : 12);
/** Colours and, in version 5, strings, windows and events are one block, whatever their format says. */
const isTable = (type: number, format: number, version: number): boolean =>
	type === ROOT || (format >>> 4 === 5 && type !== 0x16 && (version !== 5 || ![0x32, 0x29, 0x2e].includes(type)));
const WITHOUT_TRAILER = new Set([0x1f, 0xc9, 0x2d, 0xd1]);
const LISTS = new Set([0x71, 0x70, 0x6b, 0x6a, 0x69, 0x66, 0x65, 0x2c]);
const SHAPES = [0x47, 0x48, 0x4d, 0x4e];

export const viewOf = (bytes: Uint8Array): DataView => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
export const join = (...parts: readonly Uint8Array[]): Uint8Array => new Uint8Array(Buffer.concat(parts));
export const words = (...values: readonly number[]): Uint8Array => new Uint8Array(new Uint32Array(values).buffer);

export interface LegacyBlock {
	/** Types and places from the top, such as `14/27#13/15#0`. */
	readonly path: string;
	readonly type: number;
	readonly data: Uint8Array;
}

const holdsChunks = (format: number): boolean => [8, 12, 13].includes(format >>> 4);

/** The bytes of the stream `VisioDocument`. */
export function visioStream(file: Uint8Array): Uint8Array {
	return new Uint8Array(listCompoundFile(file).nodes.find(({ path }) => path.at(-1) === 'VisioDocument')!.data!);
}

export function withVisioStream(file: Uint8Array, stream: Uint8Array): Uint8Array {
	const { nodes, options } = listCompoundFile(file);
	return buildCompoundFile(nodes.map((node) => (node.path.at(-1) === 'VisioDocument' ? { ...node, data: stream } : node)), options);
}

/** Give every block to `edit`. A changed block goes to the end of the stream, uncompressed, and so do
 * the tables above it; the old ones stay as garbage. */
export function editLegacyBlocks(file: Uint8Array, edit: (block: LegacyBlock) => Uint8Array | undefined): Uint8Array {
	const old = visioStream(file);
	const version = viewOf(old).getUint16(26, true);
	const added: Uint8Array[] = [];
	let size = viewOf(old).getUint32(28, true);
	const pointerSize = version === 5 ? 16 : 18;
	const visit = (pointer: Uint8Array, path: string): Uint8Array => {
		const view = viewOf(pointer);
		const formatAt = version === 5 ? 2 : 16;
		const type = version === 5 ? view.getUint16(0, true) : view.getUint32(0, true);
		const format = view.getUint16(formatAt, true);
		const [offset, length] = [view.getUint32(8, true), view.getUint32(12, true)];
		if (!type || !length) return pointer;
		const stored = old.subarray(offset, offset + length);
		let data = format & 2 ? decodeVsdBlock(stored, 1 << 26) : new Uint8Array(stored);
		if (format & 2 && !holdsChunks(format)) data = data.slice(4);
		let changed = false;
		if (isTable(type, format, version)) {
			const table = version === 5 ? start5(type) : viewOf(data).getUint32(0, true) + 8;
			const count = version === 5 ? viewOf(data).getUint16(table - 2, true) : viewOf(data).getUint32(table - 8, true);
			for (let i = 0; i < count; i++) {
				const at = table + i * pointerSize;
				const child = data.slice(at, at + pointerSize);
				const kind = version === 5 ? viewOf(child).getUint16(0, true) : viewOf(child).getUint32(0, true);
				const next = visit(child, `${path}/${kind.toString(16)}#${i}`);
				if (next !== child) {
					data.set(next, at);
					changed = true;
				}
			}
		}
		const own = edit({ path, type, data });
		if (!own && !changed) return pointer;
		const result = pointer.slice();
		const bytes = own ?? data;
		viewOf(result).setUint32(8, size, true);
		viewOf(result).setUint32(12, bytes.length, true);
		viewOf(result).setUint16(formatAt, format & ~2, true);
		// Uncompressed tables of version 11 have the size of a compressed one behind them.
		added.push(bytes, new Uint8Array(4));
		size += bytes.length + 4;
		return result;
	};
	const root = visit(old.slice(TRAILER, TRAILER + pointerSize), '14');
	const head = old.slice(0, viewOf(old).getUint32(28, true));
	head.set(root, TRAILER);
	viewOf(head).setUint32(28, size, true);
	return withVisioStream(file, join(head, ...added));
}

/** Texts of one byte for each character, where version 11 has two. Only knows formulas that are one text. */
function narrowRecord(type: number, data: Uint8Array): Uint8Array {
	if (!vsdCellLayout(type)) return data;
	const parts: Uint8Array[] = [];
	let at = 0;
	for (const { kind, offset, length } of readVsdRecordCells(type, data).blocks) {
		if (kind !== 2 || data[offset + 6] !== 0x60) continue;
		const count = data[offset + 7]!;
		if (length !== 6 + 2 + count * 2 + 3) throw new Error('formula with more than a text');
		const text = Uint8Array.from({ length: count }, (_, i) => data[offset + 8 + i * 2]!);
		parts.push(data.subarray(at, offset), words(10 + count), Uint8Array.of(2, data[offset + 5]!, 0x60, count), text, Uint8Array.of(0, 0xfe));
		at = offset + length;
	}
	return join(...parts, data.subarray(at));
}

export interface LegacyChunk {
	readonly type: number;
	readonly id: number;
	readonly list: number;
	readonly level: number;
	readonly marker: number;
	readonly data: Uint8Array;
	readonly trailer: Uint8Array;
}

/** Lists and records that version 6 has in another size or not at all. */
const OTHER = new Set([0x75, 0xc6, 0x86, 0x87, 0x94, 0x95, 0xa1, 0xa4, 0xa9, 0xc8]);

/** The chunks of a stream of version 11 with the layout of version 6. */
export function narrowChunks(stream: Uint8Array): LegacyChunk[] {
	const view = viewOf(stream);
	return readVsdChunks(stream).flatMap(({ type, id, list, level, marker, start, length }): LegacyChunk[] => {
		if (OTHER.has(type)) return [];
		let data = stream.slice(start, start + length);
		if (type === 0x15) {
			data = data.slice(0, 80);
			data[0] = 80;
		} else if (type === 0x92) data = join(data.subarray(0, 124), data.subarray(125));
		else if (type >= 0x10 && type <= 0x12) data = join(data.subarray(0, 2), data.subarray(2).filter((_, i) => i % 2 === 0));
		else if (type === 0x2d) data = data.filter((_, i) => i % 2 === 0);
		else data = narrowRecord(type, data);
		const listed = !WITHOUT_TRAILER.has(type) && (list || LISTS.has(type));
		const trailer = listed ? words(view.getUint32(start + length, true), view.getUint32(start + length + 4, true)) : new Uint8Array(0);
		return [{ type, id, list, level, marker, data, trailer }];
	});
}

export function chunkBytes(chunks: readonly LegacyChunk[]): Uint8Array {
	return join(
		...chunks.flatMap(({ type, id, list, level, marker, data, trailer }) => [
			words(type, id, list, data.length),
			Uint8Array.of(level & 0xff, level >>> 8, marker),
			data,
			trailer,
		]),
	);
}

export interface LegacyTree {
	readonly chunk: LegacyChunk;
	readonly children: LegacyTree[];
}

export function chunkTree(chunks: readonly LegacyChunk[]): LegacyTree[] {
	const top: LegacyTree[] = [];
	const open: LegacyTree[] = [];
	for (const chunk of chunks) {
		while (open.length && open.at(-1)!.chunk.level >= chunk.level) open.pop();
		const item = { chunk, children: [] };
		(open.at(-1)?.children ?? top).push(item);
		open.push(item);
	}
	return top;
}

/** The first shape of each kind in a stream with its records. */
export const shapesOf = (stream: readonly LegacyChunk[]): LegacyTree[] =>
	chunkTree(stream)
		.flatMap((item) => (item.chunk.type === 0x15 ? item.children : [item]))
		.filter(({ chunk }) => SHAPES.includes(chunk.type));

/** Stores a shape of version 6 as a table of blocks, as pictures of masters are. Blocks go behind
 * `start`; the last one is the table itself. */
export function shapeTable(item: LegacyTree, start: number): { bytes: Uint8Array; offset: number; length: number } {
	const parts: Uint8Array[] = [];
	let size = start;
	const store = (bytes: Uint8Array): readonly [offset: number, length: number] => {
		const place = [size, bytes.length] as const;
		parts.push(bytes);
		size += bytes.length;
		return place;
	};
	const write = ({ chunk: { data, trailer }, children }: LegacyTree): readonly [number, number] => {
		if (!children.length) return store(join(data, trailer));
		const whole = join(data, trailer);
		const table = viewOf(whole).getUint32(0, true) - 4;
		const ordered = viewOf(whole).getUint32(4, true) / 4;
		const pointers: Uint8Array[] = Array.from({ length: Math.max(...children.map(({ chunk }) => chunk.id)) + 1 }, () => new Uint8Array(18));
		for (const child of children) {
			const [offset, length] = write(child);
			pointers[child.chunk.id] = join(words(child.chunk.type, 0, offset, length), Uint8Array.of(child.children.length ? 0x50 : 0x40, 0));
		}
		return store(join(whole.subarray(0, table), words(ordered, pointers.length, 0), ...pointers, whole.subarray(table + 12, table + 12 + ordered * 4)));
	};
	const [offset, length] = write(item);
	return { bytes: join(...parts), offset, length };
}

/** Put bytes behind the stream; returns the file and where they are. */
export function appendBytes(file: Uint8Array, bytes: Uint8Array): { file: Uint8Array; offset: number } {
	const stream = visioStream(file);
	const offset = viewOf(stream).getUint32(28, true);
	const next = join(stream.subarray(0, offset), bytes);
	viewOf(next).setUint32(28, next.length, true);
	return { file: withVisioStream(file, next), offset };
}

/** Pointer to an uncompressed block of version 6 or 11. */
export const pointerTo = (type: number, offset: number, length: number, format: number): Uint8Array =>
	join(words(type, 0, offset, length), Uint8Array.of(format, 0));

/** Set a pointer of a table of version 6 or 11, which `parent` names by its path. */
export function setPointer(file: Uint8Array, parent: string, place: number, pointer: Uint8Array): Uint8Array {
	return editLegacyBlocks(file, ({ path, data }) => {
		if (path !== parent) return undefined;
		const table = viewOf(data).getUint32(0, true) + 8;
		if (place >= viewOf(data).getUint32(table - 8, true)) throw new Error('no such place');
		const next = data.slice();
		next.set(pointer, table + place * 18);
		return next;
	});
}

/** Changes the chunks of a page so that they fit into another drawing: names of shapes go, and the
 * names of rows become strings from `first` on. */
export function adoptChunks(chunks: readonly LegacyChunk[], first: number): LegacyChunk[] {
	let next = first;
	return chunks.flatMap((chunk): LegacyChunk[] => {
		if (chunk.type === 0xc0 || (chunk.type === 0xc9 && chunk.level === 2)) return [];
		if (chunk.type !== 0xc9) return [chunk];
		const data = chunk.data.slice();
		for (let at = 4; at + 13 <= data.length; at += 13) {
			viewOf(data).setUint32(at, next, true);
			viewOf(data).setUint32(at + 4, next, true);
			next++;
		}
		return [{ ...chunk, data }];
	});
}

const shorts = (...values: readonly number[]): Uint8Array => new Uint8Array(new Uint16Array(values).buffer);
const pad = (bytes: Uint8Array): Uint8Array => join(bytes, new Uint8Array((4 - (bytes.length % 4)) % 4));

export interface Record5 {
	readonly type: number;
	readonly data: Uint8Array;
}

/** A list of version 5: its records, then a directory of them from the last to the first. */
export function pack5(records: readonly Record5[]): Uint8Array {
	const parts: Uint8Array[] = [new Uint8Array(4)];
	const directory: Uint8Array[] = [];
	let end = 4;
	for (const { type, data } of records) {
		const gap = (4 - (end % 4)) % 4;
		directory.unshift(shorts(type, end));
		parts.push(new Uint8Array(gap), data);
		end += gap + data.length;
	}
	return join(pad(join(...parts)), ...directory, shorts(records.length, end));
}

/** Head of a shape of version 5 that follows no master and has the first style. */
export const head5 = (): Uint8Array => join(shorts(1, 0xffff, 0xffff, 0xffff, 0xffff, 0, 0, 0, 0), new Uint8Array(12));

export const chunk5 = (type: number, id: number, level: number, data: Uint8Array): Uint8Array =>
	join(shorts(type, id), Uint8Array.of(level, 0x50, 0, 0), words(data.length), data);

/** A table of version 5 whose pointers stand behind `head`, which leaves two bytes for their count. */
export function table5(head: Uint8Array, start: number, children: readonly (Record5 & { readonly format?: number })[]): { bytes: Uint8Array; table: number } {
	const parts: Uint8Array[] = [];
	const pointers: Uint8Array[] = [];
	let size = start;
	for (const { type, data, format = 0x40 } of children) {
		pointers.push(join(shorts(type, format), words(0, size, data.length)));
		parts.push(data);
		size += data.length;
	}
	return { bytes: join(...parts, head, shorts(children.length), ...pointers), table: size };
}

/** Set a pointer of a table of version 5. */
export function setPointer5(file: Uint8Array, parent: string, place: number, block: { type: number; offset: number; length: number; format: number }): Uint8Array {
	return editLegacyBlocks(file, ({ path, type, data }) => {
		if (path !== parent) return undefined;
		const next = data.slice();
		next.set(join(shorts(block.type, block.format), words(0, block.offset, block.length)), start5(type) + place * 16);
		return next;
	});
}

/** Puts chunks in place of a shape at the top of the first page of a drawing of version 5. */
export function replaceShape5(file: Uint8Array, shape: number, added: Uint8Array): Uint8Array {
	return editLegacyBlocks(file, ({ path, data }) => {
		if (!/\/27#\d+\/15#0$/.test(path)) return undefined;
		const view = viewOf(data);
		let [start, end] = [-1, 0];
		while (end + 12 <= data.length && view.getUint16(end, true)) {
			if (start >= 0 && data[end + 4]! <= 1) break;
			if (SHAPES.includes(view.getUint16(end, true)) && view.getUint16(end + 2, true) === shape) start = end;
			end += 12 + view.getUint32(end + 8, true);
		}
		if (start < 0) throw new Error('no such shape');
		return join(data.subarray(0, start), added, data.subarray(end));
	});
}
