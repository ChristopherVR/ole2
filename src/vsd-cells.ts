/** ShapeSheet cells inside binary Visio v11 records.
 *
 * A record stores the current value of each cell at a fixed offset, then a flag byte, a bit mask
 * of the cells that hold a local constant, and a list of length-prefixed blocks. A block of kind 2
 * holds the formula of one cell; kind 3 lists cells elsewhere that depend on one cell, kind 1 is an
 * error in place of a value and kind 4 a value that is too large for its place. A cell with
 * neither a mask bit nor a formula inherits from its master or style, and the stored value is the
 * inherited result. These rules were derived from drawings saved by Visio 16. */
import { dataView, type VsdChunk } from './vsd-chunks.js';
import { VsdError } from './vsd-reader.js';

/** Size of a stored value: a double, a single byte, a 16-bit number, or an index and RGBA colour. */
export type VsdCellSize = 1 | 2 | 5 | 8;
type Cell = readonly [offset: number, size: VsdCellSize] | undefined;

export interface VsdCellLayout {
	/** Position of each cell's value in the record, by ShapeSheet cell index. */
	readonly cells: readonly Cell[];
	readonly flag: number;
	readonly maskBytes: number;
}

/** Cells stored as a unit byte followed by a double. */
const tagged = (count: number, first = 0): Cell[] =>
	Array.from({ length: count }, (_, i) => [first + i * 9 + 1, 8]);
const doubles = (count: number, first: number): Cell[] =>
	Array.from({ length: count }, (_, i) => [first + i * 8, 8]);

const LAYOUTS: Readonly<Record<number, VsdCellLayout>> = {
	0x84: { cells: [], flag: 12, maskBytes: 4 },
	// Switches of a geometry section: no fill, no line, hidden, no snapping.
	0x89: { cells: [], flag: 1, maskBytes: 1 },
	0x88: { cells: [], flag: 5, maskBytes: 1 },
	0x93: { cells: [], flag: 4, maskBytes: 2 },
	0xa0: { cells: [], flag: 20, maskBytes: 3 },
	0xa3: { cells: [], flag: 28, maskBytes: 1 },
	0xa4: { cells: [], flag: 40, maskBytes: 4 },
	0xa7: { cells: [], flag: 4, maskBytes: 1 },
	0xa9: { cells: [], flag: 52, maskBytes: 4 },
	0xb7: { cells: [], flag: 76, maskBytes: 2 },
	0xbd: { cells: [], flag: 40, maskBytes: 4 },
	0xbe: { cells: [], flag: 20, maskBytes: 4 },
	0xbf: { cells: [], flag: 31, maskBytes: 6 },
	0xc0: { cells: [], flag: 137, maskBytes: 6 },
	0xc4: { cells: [], flag: 42, maskBytes: 3 },
	0xc5: { cells: [], flag: 34, maskBytes: 3 },
	0xc6: { cells: [], flag: 57, maskBytes: 3 },
	0xc8: { cells: [], flag: 68, maskBytes: 3 },
	// Line: weight, colour, pattern, rounding, end arrow size, begin arrow, end arrow, cap, begin
	// arrow size and transparency, which is the last byte of the colour.
	0x85: {
		cells: [[1, 8], [9, 5], [14, 1], [16, 8], [24, 1], [25, 1], [26, 1], [27, 1], [28, 1], [13, 1]],
		flag: 30,
		maskBytes: 4,
	},
	// Fill: foreground, background, pattern, shadow colours and pattern, then the transparencies,
	// which share the last byte of their colour.
	0x86: {
		cells: [[0, 5], [5, 5], [10, 1], [11, 5], [16, 5], [21, 1], [4, 1], [9, 1], [15, 1], [20, 1]],
		flag: 58,
		maskBytes: 2,
	},
	// Text block: margins, vertical alignment, background, default tab stop, direction.
	0x87: { cells: [...tagged(4), [36, 1], [37, 5], [43, 8], undefined, undefined, undefined, [63, 1]], flag: 87, maskBytes: 4 },
	// Move and line rows, arcs, infinite lines, ellipses and elliptical arcs.
	0x8a: { cells: tagged(2), flag: 18, maskBytes: 1 },
	0x8b: { cells: tagged(2), flag: 18, maskBytes: 1 },
	0x8c: { cells: tagged(3), flag: 27, maskBytes: 1 },
	0x8d: { cells: tagged(4), flag: 36, maskBytes: 1 },
	0x8f: { cells: tagged(6), flag: 54, maskBytes: 1 },
	0x90: { cells: tagged(6), flag: 54, maskBytes: 1 },
	// Character: font, colour, style, case, position, scale, language, size, double underline,
	// overline, strikethrough. The last three are bits of one byte.
	0x94: {
		cells: [
			[4, 2],
			[6, 5],
			[11, 1],
			[12, 1],
			[13, 1],
			[14, 2],
			undefined,
			[18, 8],
			[26, 1],
			[26, 1],
			[26, 1],
		],
		flag: 79,
		maskBytes: 8,
	},
	// Paragraph: indents, spacing, alignment, bullet.
	0x95: { cells: [...tagged(6, 4), [58, 1], [59, 1]], flag: 118, maskBytes: 4 },
	// On a shape this record holds the shadow offsets and scale; on a page also the size, page
	// scale and drawing scale.
	0x92: { cells: tagged(6), flag: 125, maskBytes: 6 },
	0x98: { cells: tagged(4), flag: 59, maskBytes: 2 },
	0x99: { cells: tagged(4), flag: 44, maskBytes: 3 },
	// Transform: pin, size, local pin, angle, flips, resize mode.
	0x9b: { cells: [...tagged(7), [63, 1], [64, 1], [65, 1]], flag: 66, maskBytes: 2 },
	0x9c: { cells: tagged(7), flag: 66, maskBytes: 2 },
	0x9d: { cells: tagged(4), flag: 36, maskBytes: 1 },
	0x9e: { cells: tagged(6), flag: 54, maskBytes: 1 },
	0x9f: { cells: tagged(6), flag: 54, maskBytes: 1 },
	0xa1: { cells: [[8, 8]], flag: 51, maskBytes: 2 },
	0xa2: { cells: tagged(4), flag: 38, maskBytes: 2 },
	0xa5: { cells: [...tagged(2), ...doubles(3, 18), [42, 2]], flag: 44, maskBytes: 1 },
	0xa6: { cells: [...tagged(2), ...doubles(1, 18)], flag: 26, maskBytes: 1 },
	// Layer: name, unused, colour, status, visible, print, active, lock, snap, glue.
	0xa8: {
		cells: [undefined, undefined, [8, 5], ...Array.from({ length: 7 }, (_, i): Cell => [13 + i, 1])],
		flag: 28,
		maskBytes: 4,
	},
	0xaa: { cells: tagged(4), flag: 44, maskBytes: 2 },
	0xb4: { cells: [[1, 8]], flag: 13, maskBytes: 1 },
	0xb6: { cells: [[1, 8]], flag: 31, maskBytes: 4 },
	// Connection points of an older kind.
	0xb9: { cells: tagged(4), flag: 44, maskBytes: 3 },
	// Connection points with four numbers for programs, without and with a name.
	0xba: { cells: tagged(6), flag: 58, maskBytes: 1 },
	0xbb: { cells: tagged(6), flag: 58, maskBytes: 1 },
	// Settings of the document.
	0xbc: { cells: [], flag: 38, maskBytes: 4 },
	0xc1: { cells: tagged(2), flag: 27, maskBytes: 1 },
	0xc3: { cells: [...tagged(2), ...doubles(4, 18)], flag: 59, maskBytes: 1 },
};

export function vsdCellLayout(type: number): VsdCellLayout | undefined {
	return LAYOUTS[type];
}

export interface VsdCellBlock {
	readonly kind: number;
	readonly cell: number;
	/** Offset of the length prefix in the record. */
	readonly offset: number;
	readonly length: number;
}

export interface VsdRecordCells {
	readonly layout: VsdCellLayout;
	/** One bit per cell that holds a local constant. */
	readonly mask: Uint8Array;
	readonly blocks: readonly VsdCellBlock[];
}

/** Split a record into its cell mask and blocks. A record may leave out the whole tail. */
export function readVsdRecordCells(type: number, data: Uint8Array): VsdRecordCells {
	const layout = LAYOUTS[type];
	if (!layout) throw new VsdError('unsupported-cell-record');
	const view = dataView(data);
	const first = layout.flag + 1 + layout.maskBytes;
	if (data.length <= layout.flag) return { layout, mask: new Uint8Array(0), blocks: [] };
	if (data.length < first) throw new VsdError('cell-mask-bounds');
	const mask = data.subarray(layout.flag + 1, first);
	const blocks: VsdCellBlock[] = [];
	let cursor = first;
	while (cursor < data.length) {
		if (data.length - cursor < 6) throw new VsdError('cell-block-bounds');
		const length = view.getUint32(cursor, true);
		if (length < 6 || length > data.length - cursor) throw new VsdError('cell-block-bounds');
		blocks.push({ kind: data[cursor + 4]!, cell: data[cursor + 5]!, offset: cursor, length });
		cursor += length;
	}
	return { layout, mask, blocks };
}

export function vsdChunkData(bytes: Uint8Array, chunk: VsdChunk): Uint8Array {
	return bytes.subarray(chunk.start, chunk.start + chunk.length);
}

export function isLocalVsdCell({ mask }: VsdRecordCells, cell: number): boolean {
	return !!((mask[cell >>> 3] ?? 0) & (1 << (cell & 7)));
}

/** A record's stored values without local marks or formulas: what an instance caches for cells
 * that it inherits. */
export function inheritedVsdRecord(type: number, data: Uint8Array): Uint8Array {
	const { layout } = readVsdRecordCells(type, data);
	const output = new Uint8Array(layout.flag + 1 + layout.maskBytes);
	output.set(data.subarray(0, layout.flag));
	return output;
}

export interface VsdCellChange {
	readonly cell: number;
	/** New stored value, written at the cell's offset. */
	readonly value: Uint8Array;
	/** `local` stores a constant and drops the cell's formula. `cached` only refreshes the value
	 * of a cell whose own or inherited formula has a new result. */
	readonly origin: 'local' | 'cached';
	/** Formula that goes with a local value; without one the value is a plain constant. */
	readonly formula?: Uint8Array;
}

export function vsdDouble(value: number): Uint8Array {
	const bytes = new Uint8Array(8);
	dataView(bytes).setFloat64(0, value, true);
	return bytes;
}

/** Return a record with the given cell values; everything else keeps its bytes. */
export function changeVsdCells(
	type: number,
	data: Uint8Array,
	changes: readonly VsdCellChange[],
): Uint8Array {
	const { layout, blocks } = readVsdRecordCells(type, data);
	const first = layout.flag + 1 + layout.maskBytes;
	let output = data.slice();
	if (output.length < first) {
		// A record without the tail holds constants only; add an empty tail before marking cells.
		const extended = new Uint8Array(first);
		extended.set(output);
		output = extended;
	}
	const dropped = new Set<number>();
	const added: Uint8Array[] = [];
	for (const { cell, value, origin, formula } of changes) {
		const place = layout.cells[cell];
		if (!place || place[1] !== value.length) throw new VsdError('unsupported-cell');
		output.set(value, place[0]);
		if (origin !== 'local') continue;
		output[layout.flag] = 1;
		dropped.add(cell);
		const mask = layout.flag + 1 + (cell >>> 3);
		if (formula) {
			output[mask]! &= ~(1 << (cell & 7));
			const block = new Uint8Array(formula.length + 6);
			dataView(block).setUint32(0, block.length, true);
			block.set([2, cell], 4);
			block.set(formula, 6);
			added.push(block);
		} else output[mask]! |= 1 << (cell & 7);
	}
	const kept: Uint8Array[] = [output.subarray(0, first)];
	for (const block of blocks) {
		if (block.kind !== 3 && block.kind !== 5 && dropped.has(block.cell)) continue;
		kept.push(output.subarray(block.offset, block.offset + block.length));
	}
	kept.push(...added);
	const result = new Uint8Array(kept.reduce((total, part) => total + part.length, 0));
	let cursor = 0;
	for (const part of kept) {
		result.set(part, cursor);
		cursor += part.length;
	}
	return result;
}
