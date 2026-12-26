/**
 * Drops the bytes that a drawing no longer refers to. Edits move the blocks
 * behind a changed one, so replaced and deleted blocks leave the stream at once.
 * What can remain are the names of deleted pages, styles, masters, shapes and rows
 * in the string table, bytes between the blocks, which other programs may have
 * left, and released sectors of the container.
 *
 * @module vsd-compact
 */
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { resizeCompoundFileStream } from './ole2-stream-resize.js';
import { compactCompoundFile, Ole2CompactError } from './ole2-compact.js';
import { readVsdRecordCells, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdChunks } from './vsd-chunks.js';
import { decodeVsdBlock } from './vsd-compression.js';
import {
	encodeVsdUsedList,
	readVsdNameEntries,
	readVsdUsedList,
	USED_LIST,
	vsdBlockData,
	VsdEdit,
} from './vsd-edit.js';
import { readVsdFormula } from './vsd-formula.js';
import { convertVsdLegacyStream, type VsdLegacyNote } from './vsd-legacy.js';
import { placeVsdInstances } from './vsd-instance-places.js';
import { isVsdBareStream, isVsdTable, readVsdDrawing, VsdError, type VsdDrawingData, type VsdVersion } from './vsd-reader.js';
import { VsdPointerTable } from './vsd-table.js';
import { unshareVsdStream } from './vsd-unshare.js';

/** The stream header and the bytes that Visio reserves behind it. */
const HEADER = 128;
/** The first block of versions 5 and 6 can start right behind the stream header. */
const OLD_HEADER = 52;
/** More pointers of unknown blocks than this are no pointers. */
const MAX_UNKNOWN = 1000;
const SHARED = 'shared-or-overlapping-allocation';
const NAMES = 0xc9;
const STRING = 0x33;
const STRING_TABLE = 0x32;
const USED_TABLE = 0x40;
/** Sections whose rows are addressed by the string that names them. */
const NAMED_SECTIONS = new Set([7, 9, 0xf0, 0xf2, 0xf3, 0xf4]);

/** Strings that a record refers to as the names of rows. */
function namedRows(type: number, data: Uint8Array): number[] {
	if (!vsdCellLayout(type)) return [];
	const view = dataView(data);
	const rows: number[] = [];
	const row = (at: number): void => {
		if (NAMED_SECTIONS.has(data[at + 4]!)) rows.push(view.getUint32(at, true));
	};
	for (const { kind, offset, length } of readVsdRecordCells(type, data).blocks) {
		const start = offset + 6;
		if (kind === 3) for (let at = start; at + 9 <= offset + length; at += 10) row(at + 4);
		if (kind !== 2) continue;
		for (const { rowAt } of readVsdFormula(data.subarray(start, offset + length)) ?? []) {
			if (rowAt !== undefined) row(start + rowAt);
		}
	}
	return rows;
}

/** Strings in the string table that name nothing any more. */
function unusedStrings({ blocks }: VsdDrawingData): Set<number> {
	const used = new Set<number>();
	const names = (data: Uint8Array): void => {
		for (const { name, universal } of readVsdNameEntries(data)) used.add(name).add(universal);
	};
	for (const block of blocks) {
		if (block.type === NAMES) names(vsdBlockData(block));
		if (!isStream(block)) continue;
		for (const chunk of readVsdChunks(block.bytes)) {
			const data = vsdChunkData(block.bytes, chunk);
			if (chunk.type === NAMES) names(data);
			else for (const index of namedRows(chunk.type, data)) used.add(index);
		}
	}
	return new Set(
		blocks
			.filter(({ type, parent }) => type === STRING && parent?.type === STRING_TABLE)
			.filter((block) => !used.has(block.index) && vsdBlockData(block).some((byte) => byte !== 0))
			.map(({ index }) => index),
	);
}

/** Empty the strings that name nothing any more. Visio keeps empty strings in the table too, so
 * the numbers of the others stay. */
function dropUnusedStrings(input: Uint8Array, unused: ReadonlySet<number>): Uint8Array {
	const edit = new VsdEdit(input);
	for (const block of edit.drawing.blocks) {
		if (block.type === STRING && block.parent?.type === STRING_TABLE && unused.has(block.index)) {
			edit.setData(block, new Uint8Array(4));
		} else if (block.type === USED_LIST && block.index === 0 && block.parent?.type === USED_TABLE) {
			const values = readVsdUsedList(vsdBlockData(block));
			const kept = values.filter((index) => !unused.has(index));
			if (kept.length !== values.length) edit.setData(block, encodeVsdUsedList(kept));
		}
	}
	return edit.apply();
}

/** Place and length of something in the stream. */
type Range = readonly [offset: number, length: number];

const isStream = ({ format }: { readonly format: number }): boolean => [8, 12, 13].includes(format >>> 4);

/** Places that a drawing uses whose blocks may share space; undefined where two pointers see a different
 * table at one place. The reader follows only the first of them. */
function usedRanges({ blocks }: VsdDrawingData): Range[] | undefined {
	const ranges: Range[] = blocks.map(({ offset, length }) => [offset, length]);
	const known = new Map(blocks.map((block) => [block.offset, block]));
	for (const block of blocks) {
		if (!isVsdTable(block.type, block.format)) continue;
		const table = new VsdPointerTable(block);
		const view = dataView(block.bytes);
		for (let i = 0; i < table.length; i++) {
			const at = table.pointerOffset(i);
			const [type, offset, length] = [view.getUint32(at, true), view.getUint32(at + 8, true), view.getUint32(at + 12, true)];
			const format = view.getUint16(at + 16, true);
			const block = known.get(offset);
			if (!type || !length || !block) continue;
			const same = block.length === length && block.format === format;
			if (!same && (isVsdTable(type, format) || isVsdTable(block.type, block.format))) return undefined;
			ranges.push([offset, length]);
		}
	}
	return ranges;
}

/** Where a block seems to point into the places, which then belong to a kind of block that is not known.
 * `narrow` pointers are those of version 5. */
function pointersInto(data: Uint8Array, places: readonly Range[], narrow: boolean): Range[] {
	const view = dataView(data);
	const found: Range[] = [];
	for (let at = 0; at + (narrow ? 16 : 18) <= data.length; at++) {
		const type = narrow ? view.getUint16(at, true) : view.getUint32(at, true);
		if (!type || type > 0xff || view.getUint16(narrow ? at + 2 : at + 16, true) > 0xff) continue;
		const [offset, length] = [view.getUint32(at + 8, true), view.getUint32(at + 12, true)];
		if (length && places.some(([start, size]) => offset >= start && offset + length <= start + size)) {
			found.push([offset, length]);
		}
	}
	return found;
}

/** Everything between the ranges that is not zero already. */
function unusedPlaces(stream: Uint8Array, header: number, ranges: readonly Range[]): Range[] {
	const old: Range[] = [];
	let end = header;
	for (const [offset, length] of [...ranges, [dataView(stream).getUint32(28, true), 0] as const].sort(([a], [b]) => a - b)) {
		if (offset > end && stream.subarray(end, offset).some((byte) => byte !== 0)) old.push([end, offset - end]);
		end = Math.max(end, offset + length);
	}
	return old;
}

/** A stream with zeros wherever no block is. Every block keeps its place. `contents` are those of all
 * blocks that could hold pointers. */
function clearUnused(
	stream: Uint8Array,
	header: number,
	ranges: readonly Range[],
	contents: readonly Uint8Array[],
	keepUnknown: boolean,
	narrow = false,
): Uint8Array {
	const clean = stream.slice(0, dataView(stream).getUint32(28, true));
	const old = unusedPlaces(stream, header, ranges);
	const unknown = new Map<string, Range>();
	let from = contents;
	// What is kept may point to more, and may be packed.
	while (old.length && from.length) {
		const found = new Map(from.flatMap((data) => pointersInto(data, old, narrow))
			.map((range) => [range.join(), range] as const)
			.filter(([key]) => !unknown.has(key)));
		if (found.size && (!keepUnknown || unknown.size + found.size > MAX_UNKNOWN)) throw new VsdError('unresolved-pointer');
		for (const [key, range] of found) unknown.set(key, range);
		from = [...found.values()].flatMap(([offset, length]) => {
			const data = stream.subarray(offset, offset + length);
			try {
				return [data, decodeVsdBlock(data)];
			} catch {
				return [data];
			}
		});
	}
	for (const [offset, length] of unknown.size ? unusedPlaces(stream, header, [...ranges, ...unknown.values()]) : old) {
		clean.fill(0, offset, offset + length);
	}
	return clean;
}

/** The stream of versions 2 to 6 without unused bytes. There are no unused names: each keeps a count of
 * its uses, and Visio itself empties those that reach zero. */
function compactLegacy(input: Uint8Array, version: Exclude<VsdVersion, 11>, streamPath: string, keepUnknown: boolean): Map<string, Uint8Array> {
	const stream = isVsdBareStream(input) ? input : readCompoundFileStream(input, [streamPath])!;
	const convert = (bytes: Uint8Array, note?: VsdLegacyNote): Uint8Array => convertVsdLegacyStream(bytes, version, undefined, note);
	const ranges: Range[] = [];
	const contents: Uint8Array[] = [];
	const before = convert(stream, (block) => {
		ranges.push([block.offset, block.length]);
		if (!isStream(block)) contents.push(block.data);
	});
	const clean = new Uint8Array(stream.length);
	clean.set(clearUnused(stream, version === 6 ? HEADER : OLD_HEADER, ranges, contents, keepUnknown, version !== 6));
	const after = convert(clean);
	if (before.length !== after.length || before.some((byte, i) => byte !== after[i])) throw new VsdError('compact-verification');
	return new Map([[streamPath, clean]]);
}

/** What `compact()` does with a drawing that holds something this library does not know. */
export interface VsdCompactOptions {
	/** Keep the unused bytes that a block of an unknown kind seems to point to, instead of refusing the
	 * drawing. Text that was deleted can then stay in the file. */
	readonly keepUnknown?: boolean;
}

/** A drawing whose blocks share no space, so that each can change by itself. */
function unshare(input: Uint8Array, drawing: VsdDrawingData, reason: string): Uint8Array {
	const result = resizeCompoundFileStream(input, drawing.streamPath, unshareVsdStream(drawing.stream));
	if (!result.ok) throw new VsdError(`compound-resize-${result.reason}`);
	if (!readVsdDrawing(result.bytes).writable) throw new VsdError(reason);
	return result.bytes;
}

/** Write the wrong records of instances again that earlier versions of this package made. */
function placeInstances(input: Uint8Array): Uint8Array {
	const edit = new VsdEdit(input);
	for (const block of new Set(edit.drawing.pages.map((page) => page.sheetRecord?.block))) {
		if (!block) continue;
		const placed = placeVsdInstances(block.bytes);
		if (placed !== block.bytes) edit.splice(block, { offset: 0, remove: block.bytes.length, insert: placed });
	}
	return edit.splices.size ? edit.apply() : input;
}

export function compactVsdDrawing(source: Uint8Array, { keepUnknown = false }: VsdCompactOptions = {}): Uint8Array {
	let input = source;
	let drawing = readVsdDrawing(input, true);
	const { version } = drawing;
	let replaced: Map<string, Uint8Array>;
	if (version === 11) {
		if (drawing.writable) {
			const placed = placeInstances(input);
			if (placed !== input) drawing = readVsdDrawing((input = placed));
		}
		// A table that two pointers read in two ways hides blocks, and the names that they use.
		if (!usedRanges(drawing)) {
			input = unshare(input, drawing, SHARED);
			drawing = readVsdDrawing(input);
		}
		let unused = unusedStrings(drawing);
		if (unused.size) {
			// Emptying a string moves the blocks behind it, which could tear shared ones apart.
			if (!drawing.writable) {
				input = unshare(input, drawing, 'unused-names-in-shared-blocks');
				drawing = readVsdDrawing(input);
				unused = unusedStrings(drawing);
			}
			input = dropUnusedStrings(input, unused);
			drawing = readVsdDrawing(input);
		}
		// Visio leaves nothing but zeros between blocks, so clearing them keeps every position.
		const contents = drawing.blocks.filter((block) => !isStream(block)).map(vsdBlockData);
		const ranges = usedRanges(drawing);
		if (!ranges) throw new VsdError(SHARED);
		replaced = new Map([[drawing.streamPath[0]!, clearUnused(drawing.stream, HEADER, ranges, contents, keepUnknown)]]);
	} else replaced = compactLegacy(input, version, drawing.streamPath[0]!, keepUnknown);
	if (isVsdBareStream(input)) return replaced.get(drawing.streamPath[0]!)!;
	try {
		return compactCompoundFile(input, replaced);
	} catch (error) {
		if (error instanceof Ole2CompactError) throw new VsdError(error.message);
		throw error;
	}
}
