/**
 * Drops the bytes that a drawing no longer refers to. Edits move the blocks
 * behind a changed one, so replaced and deleted blocks leave the stream at once.
 * What can remain are the names of deleted pages, styles, masters, shapes and rows
 * in the string table, bytes between the blocks, which other programs may have
 * left, and released sectors of the container.
 *
 * @module vsd-compact
 */
import { compactCompoundFile, Ole2CompactError } from './ole2-compact.js';
import { readVsdRecordCells, vsdCellLayout, vsdChunkData } from './vsd-cells.js';
import { dataView, readVsdChunks } from './vsd-chunks.js';
import {
	encodeVsdUsedList,
	readVsdNameEntries,
	readVsdUsedList,
	USED_LIST,
	vsdBlockData,
	VsdEdit,
} from './vsd-edit.js';
import { readVsdFormula } from './vsd-formula.js';
import { readVsdDrawing, VsdError } from './vsd-reader.js';

/** The stream header and the bytes that Visio reserves behind it. */
const HEADER = 128;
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

/** Empty the strings that name nothing any more. Visio keeps empty strings in the table too, so
 * the numbers of the others stay. */
function dropUnusedStrings(input: Uint8Array): Uint8Array {
	const edit = new VsdEdit(input);
	const { blocks } = edit.drawing;
	const used = new Set<number>();
	const names = (data: Uint8Array): void => {
		for (const { name, universal } of readVsdNameEntries(data)) used.add(name).add(universal);
	};
	for (const block of blocks) {
		if (block.type === NAMES) names(vsdBlockData(block));
		if (![8, 12, 13].includes(block.format >>> 4)) continue;
		for (const chunk of readVsdChunks(block.bytes)) {
			const data = vsdChunkData(block.bytes, chunk);
			if (chunk.type === NAMES) names(data);
			else for (const index of namedRows(chunk.type, data)) used.add(index);
		}
	}
	const unused = new Set(
		blocks
			.filter(({ type, parent }) => type === STRING && parent?.type === STRING_TABLE)
			.filter((block) => !used.has(block.index) && vsdBlockData(block).some((byte) => byte !== 0))
			.map(({ index }) => index),
	);
	if (!unused.size) return input;
	for (const block of blocks) {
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

export function compactVsdDrawing(source: Uint8Array): Uint8Array {
	const input = dropUnusedStrings(source);
	const drawing = readVsdDrawing(input);
	// Bytes of a block that shares its place with another cannot be told from unused ones.
	if (!drawing.writable) throw new VsdError('shared-or-overlapping-allocation');
	const { stream, streamPath } = drawing;
	const size = new DataView(stream.buffer, stream.byteOffset, stream.byteLength).getUint32(28, true);
	// Visio leaves nothing but zeros between blocks, so clearing them keeps every position.
	const clean = new Uint8Array(size);
	clean.set(stream.subarray(0, Math.min(HEADER, size)));
	for (const { offset, length } of drawing.blocks) clean.set(stream.subarray(offset, offset + length), offset);
	try {
		return compactCompoundFile(input, new Map([[streamPath[0]!, clean]]));
	} catch (error) {
		if (error instanceof Ole2CompactError) throw new VsdError(error.message);
		throw error;
	}
}
