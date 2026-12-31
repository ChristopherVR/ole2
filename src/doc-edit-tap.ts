/**
 * Row properties as one record per cell, so cells can be added, removed,
 * resized and merged. Records that name cells by index or list values cell by
 * cell are split up when read and joined again when written; all others are
 * kept as they are ([MS-DOC] 2.6.3, 2.9.317 TCGRF, 2.9.321 TDefTableOperand).
 *
 * @module doc-edit-tap
 */
import { refuse } from './doc-edit-error.js';
import { newerRowProps, TABLE_PROPS } from './doc-edit-layout.js';
import { concatBytes, prl, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import type { EditSource } from './doc-edit-source.js';

export const MAX_COLUMNS = 63;
/** Largest width of a table, in twips. */
export const MAX_WIDTH = 31680;
const TC_SIZE = 20;

export interface TapCell {
	width: number;
	/** TC80: merge flags, preferred width and four borders. */
	tc: Uint8Array;
	/** Values of the per-cell lists, by the first opcode of the list. */
	arrays: Map<number, Uint8Array>;
	/** Records that apply to this cell, by their place in the row's record list. */
	records: Map<number, Uint8Array>;
}

export interface Tap {
	/** Left edge of the row, in twips. */
	left: number;
	cells: TapCell[];
	/** Records for the whole row, by place. */
	readonly row: Map<number, Uint8Array>;
	/** Place of the cell definitions and of each per-cell list. */
	readonly places: Map<number, number>;
}

/** Lists with one value per cell: first opcode, bytes per value, continuations for cells 23 and 45, value of a cell left out. */
const LISTS: ReadonlyArray<{ opcodes: readonly number[]; size: number; empty: readonly number[] }> = [
	{ opcodes: [0xd609], size: 2, empty: [0xff, 0xff] },
	{ opcodes: [0xd612, 0xd616, 0xd60c], size: 10, empty: [0, 0, 0, 0xff, 0, 0, 0, 0xff, 0, 0] },
	{ opcodes: [0xd670, 0xd671, 0xd672], size: 10, empty: [0, 0, 0, 0xff, 0, 0, 0, 0xff, 0xff, 0xff] },
	...[0xd61a, 0xd61b, 0xd61c, 0xd61d].map((op) => ({ opcodes: [op], size: 4, empty: [0, 0, 0, 0xff] })),
	{ opcodes: [0xd662], size: 4, empty: [0xff, 0xff, 0xff, 0xff] },
];
const LIST_CELLS = 22;

/** Offset of the ItcFirstLim in the records that name a range of cells. */
const RANGES: ReadonlyMap<number, number> = new Map([
	...[0xd620, 0xd62c, 0xd62d, 0xd62e, 0xd62f, 0xd632, 0xd635, 0xd639, 0xd642].map((op) => [op, 3] as const),
	...[0x7627, 0x7629, 0xf636].map((op) => [op, 2] as const),
]);
/** Records for single cells or a range of them. */
export const RANGE_RECORDS: ReadonlySet<number> = new Set(RANGES.keys());

/** The list with one value per cell that says nothing about any of `cells` cells. */
export function perCellDefault(opcode: number, cells: number): number[] | undefined {
	const list = LISTS.find((l) => l.opcodes.includes(opcode));
	if (!list) return undefined;
	const count = Math.max(0, Math.min(LIST_CELLS, cells - list.opcodes.indexOf(opcode) * LIST_CELLS));
	return Array.from({ length: count }, () => list.empty).flat();
}

const CELL_WIDTH = 0xd635;
const VERTICAL_ALIGN = 0xd62c;
/** Records that only make, remove or size cells. */
const CELL_DEFINITIONS: ReadonlySet<number> = new Set([0xd608, 0x9601, 0x7621, 0x5622, 0x7623, 0x5624, 0x5625, 0xd62b]);
const DEFINITION = 0xd608;

const u16 = (b: Uint8Array, at: number) => (b[at] ?? 0) | ((b[at + 1] ?? 0) << 8);
const i16 = (b: Uint8Array, at: number) => (u16(b, at) << 16) >> 16;

export const blankCell = (width: number): TapCell => ({ width, tc: new Uint8Array(TC_SIZE), arrays: new Map(), records: new Map() });

export const copyCell = (cell: TapCell): TapCell => ({
	width: cell.width, tc: new Uint8Array(cell.tc), arrays: new Map(cell.arrays), records: new Map(cell.records),
});

export type VerticalMerge = 'restart' | 'continue' | undefined;

export function setVerticalMerge(cell: TapCell, value: VerticalMerge): void {
	const flags = (u16(cell.tc, 0) & ~0x60) | (value === 'continue' ? 0x20 : value === 'restart' ? 0x60 : 0);
	cell.tc[0] = flags & 255;
	cell.tc[1] = flags >>> 8;
}

export function verticalMerge(cell: TapCell): VerticalMerge {
	const v = (cell.tc[0]! >>> 5) & 3;
	return v === 1 ? 'continue' : v === 3 ? 'restart' : undefined;
}

/** Take the vertical alignment away: the text of a new column starts at the top. */
export function alignTop(cell: TapCell, places: ReadonlyMap<number, number>): void {
	cell.tc[0]! &= ~0x80;
	cell.tc[1]! &= ~0x01;
	for (const seq of cell.records.keys()) if (places.get(seq) === VERTICAL_ALIGN) cell.records.delete(seq);
}

const setHorizontalMerge = (cell: TapCell, value: 0 | 1 | 2) => { cell.tc[0] = (cell.tc[0]! & ~3) | value; };

/** Set the laid out and the preferred width of a cell. */
export function setWidth(cell: TapCell, width: number, places: ReadonlyMap<number, number>): void {
	cell.width = width;
	const flags = (u16(cell.tc, 0) & ~0xe00) | (3 << 9); // ftsWidth: twips
	cell.tc.set([flags & 255, flags >>> 8, width & 255, width >>> 8]);
	for (const seq of cell.records.keys()) if (places.get(seq) === CELL_WIDTH) cell.records.delete(seq);
}

/** Read the properties of a row-end mark, `marks` cells wide. The records newer versions of Word read win. */
export function readTap(src: EditSource, grpprl: Uint8Array, marks: number): Tap {
	const own = splitPrls(grpprl);
	const at = own.findIndex((p) => p.opcode === TABLE_PROPS);
	const prls = at < 0 ? own : [...own.slice(0, at), ...splitPrls(newerRowProps(src, own[at]!))];
	const tap: Tap = { left: 0, cells: [], row: new Map(), places: new Map() };
	const gap = u16(prls.filter((p) => p.opcode === 0x9602).at(-1)?.bytes ?? new Uint8Array(4), 2);
	let defined = false;
	prls.forEach((p, seq) => {
		tap.places.set(seq, p.opcode);
		if (define(tap, p, gap)) {
			if (!defined) tap.places.set(-1, seq);
			defined = true;
		} else if (!perCell(tap, p, seq)) tap.row.set(seq, p.bytes);
	});
	if (tap.cells.length !== marks) foldMerged(tap);
	if (!defined || tap.cells.length !== marks) refuse('unreadable-row');
	return tap;
}

/** Records that create, remove or size cells. */
function define(tap: Tap, p: RawPrl, gap: number): boolean {
	const b = p.bytes;
	const inRange = (first: number, limit: number) => tap.cells.slice(first, limit);
	switch (p.opcode) {
		case DEFINITION: {
			const count = b[4]!;
			const from = 5 + (count + 1) * 2;
			if (count > MAX_COLUMNS || from > b.length) return refuse('unreadable-row');
			tap.left = i16(b, 5);
			tap.cells = Array.from({ length: count }, (_, i) => {
				const cell = blankCell(i16(b, 7 + i * 2) - i16(b, 5 + i * 2));
				if (from + (i + 1) * TC_SIZE <= b.length) cell.tc = new Uint8Array(b.subarray(from + i * TC_SIZE, from + (i + 1) * TC_SIZE));
				return cell;
			});
			return true;
		}
		case 0x9601: // sprmTDxaLeft: where the text of the first cell starts
			tap.left = i16(b, 2) - gap;
			return true;
		case 0x7621: { // sprmTInsert
			if (tap.cells.length + b[3]! > MAX_COLUMNS) return refuse('unreadable-row');
			tap.cells.splice(b[2]!, 0, ...Array.from({ length: b[3]! }, () => blankCell(u16(b, 4))));
			return true;
		}
		case 0x5622: // sprmTDelete
			tap.cells.splice(b[2]!, Math.max(0, b[3]! - b[2]!));
			return true;
		case 0x7623: // sprmTDxaCol
			for (const c of inRange(b[2]!, b[3]!)) c.width = u16(b, 4);
			return true;
		case 0x5624: // sprmTMerge
			inRange(b[2]!, b[3]!).forEach((c, i) => setHorizontalMerge(c, i === 0 ? 1 : 2));
			return true;
		case 0x5625: // sprmTSplit
			for (const c of inRange(b[2]!, b[3]!)) setHorizontalMerge(c, 0);
			return true;
		case 0xd62b: { // sprmTVertMerge
			const cell = tap.cells[b[3]!];
			if (cell) setVerticalMerge(cell, b[4] === 1 ? 'continue' : b[4] === 3 ? 'restart' : undefined);
			return true;
		}
		default:
			return false;
	}
}

function perCell(tap: Tap, p: RawPrl, seq: number): boolean {
	const range = RANGES.get(p.opcode);
	if (range !== undefined) {
		for (const c of tap.cells.slice(p.bytes[range]!, p.bytes[range + 1]!)) c.records.set(seq, p.bytes);
		return true;
	}
	for (const { opcodes, size } of LISTS) {
		const part = opcodes.indexOf(p.opcode);
		if (part < 0) continue;
		if (!tap.places.has(-opcodes[0]!)) tap.places.set(-opcodes[0]!, seq);
		tap.cells.slice(part * LIST_CELLS).forEach((c, i) => {
			const at = 3 + i * size;
			if (at + size <= p.bytes.length && i < (opcodes.length > 1 ? LIST_CELLS : MAX_COLUMNS)) c.arrays.set(opcodes[0]!, p.bytes.slice(at, at + size));
		});
		return true;
	}
	return false;
}

/** Cells merged into their left neighbour have no text of their own: make one wide cell of them. */
function foldMerged(tap: Tap): void {
	const out: TapCell[] = [];
	for (const cell of tap.cells) {
		const last = out.at(-1);
		if ((cell.tc[0]! & 3) === 2 && last) setWidth(last, last.width + cell.width, tap.places);
		else out.push(cell);
	}
	for (const cell of out) setHorizontalMerge(cell, 0);
	tap.cells = out;
}

/** The complete row formatting, with the cells in sprmTDefTable. */
export function writeTap(tap: Tap): Uint8Array {
	const { cells, left } = tap;
	const width = cells.reduce((n, c) => n + c.width, 0);
	if (cells.length < 1 || cells.length > MAX_COLUMNS) refuse('column-count');
	if (cells.some((c) => c.width < 1) || width > MAX_WIDTH || left + width > 0x7fff) refuse('table-width');
	const out = new Map<number, Uint8Array[]>();
	const add = (seq: number, bytes: Uint8Array) => out.set(seq, [...(out.get(seq) ?? []), bytes]);
	const place = tap.places.get(-1)!;
	const early = beforeDefinition(tap, place);
	for (const [seq, bytes] of tap.row) add(early.has(seq) ? place - 1 + seq / 0x10000 : seq, bytes);
	add(place, definition(cells, left));
	for (const list of LISTS) {
		const seq = tap.places.get(-list.opcodes[0]!);
		if (seq !== undefined) for (const bytes of writeList(cells, list)) add(seq, bytes);
	}
	for (const seq of new Set(cells.flatMap((c) => [...c.records.keys()]))) {
		for (let i = 0; i < cells.length; ) {
			const bytes = cells[i]!.records.get(seq);
			let end = i + 1;
			if (bytes) {
				while (end < cells.length && cells[end]!.records.has(seq)) end++;
				const copy = new Uint8Array(bytes);
				copy.set([i, end], RANGES.get(tap.places.get(seq)!)!);
				add(seq, copy);
			}
			i = end;
		}
	}
	return concatBytes([...out.keys()].sort((a, b) => a - b).flatMap((seq) => out.get(seq)!));
}

/**
 * Setting the cell margin moves the left edge by the difference, so with the
 * edge given in full the margin has to come first, after the style that resets
 * it. Newer versions of Word write the rows for themselves the other way round.
 */
function beforeDefinition(tap: Tap, place: number): Set<number> {
	const out = new Set([...tap.row].filter(([seq, b]) => seq > place && b[0] === 0x02 && b[1] === 0x96).map(([seq]) => seq));
	if (!out.size) return out;
	const own = [...tap.places.keys(), ...tap.row.keys()].filter((seq) => seq > place && !CELL_DEFINITIONS.has(tap.places.get(seq) ?? 0));
	const next = Math.min(...own);
	const style = tap.row.get(next);
	if (style?.[0] === 0x3a && style[1] === 0x56) out.add(next);
	return out;
}

function definition(cells: readonly TapCell[], left: number): Uint8Array {
	let last = cells.length;
	// Default definitions at the end may be left out.
	while (last > 0 && cells[last - 1]!.tc.every((v) => v === 0)) last--;
	const size = 1 + (cells.length + 1) * 2 + last * TC_SIZE;
	const out = new Uint8Array(4 + size);
	out.set([DEFINITION & 255, DEFINITION >>> 8, (size + 1) & 255, (size + 1) >>> 8, cells.length]);
	let edge = left;
	[0, ...cells.map((c) => c.width)].forEach((w, i) => {
		edge += w;
		out.set([edge & 255, (edge >> 8) & 255], 5 + i * 2);
	});
	cells.slice(0, last).forEach((c, i) => out.set(c.tc, 5 + (cells.length + 1) * 2 + i * TC_SIZE));
	return out;
}

function writeList(cells: readonly TapCell[], list: (typeof LISTS)[number]): Uint8Array[] {
	const key = list.opcodes[0]!;
	const step = list.opcodes.length > 1 ? LIST_CELLS : MAX_COLUMNS;
	return list.opcodes.flatMap((opcode, part) => {
		const own = cells.slice(part * step, (part + 1) * step).map((c) => c.arrays.get(key));
		while (own.length && !own.at(-1)) own.pop();
		return own.length ? [concatBytes([prl(opcode, own.length * list.size), ...own.map((v) => v ?? Uint8Array.from(list.empty))])] : [];
	});
}

/** Formatting for the rows of a new table. */
export function newTap(widths: readonly number[], left: number, records: readonly Uint8Array[]): Tap {
	const tap: Tap = { left, cells: widths.map((w) => blankCell(w)), row: new Map(), places: new Map() };
	for (const cell of tap.cells) setWidth(cell, cell.width, tap.places);
	records.forEach((bytes, seq) => tap.row.set(seq, bytes));
	tap.places.set(-1, records.length);
	return tap;
}

/** Table membership of a paragraph at nesting `level`: plain content, a cell's last paragraph, or a row end. */
export function membership(level: number, role: 'text' | 'cell' | 'row'): Uint8Array {
	return concatBytes([
		prl(0x2416, 1), ...(role === 'row' && level === 1 ? [prl(0x2417, 1)] : []), prl(0x6649, level, 0, 0, 0),
		...(role !== 'text' && level > 1 ? [prl(0x244b, 1)] : []), ...(role === 'row' && level > 1 ? [prl(0x244c, 1)] : []),
	]);
}

/** Preferred total width, from the cells. */
export function tableWidthRecord(width: number, unit: 2 | 3 = 3): Uint8Array {
	return prl(0xf614, unit, width, width >> 8);
}

