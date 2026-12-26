/**
 * Editable `CELLTABLE` of one BIFF8 worksheet (MS-XLS 2.1.7.20.5).
 *
 * Rows and cells keep their original records, including the `SHRFMLA`,
 * `ARRAY`, `TABLE`, `STRING` and `CONTINUE` records that belong to a formula or
 * label. Only an edited cell gets new records; a packed `MULRK`/`MULBLANK` is
 * split around it with the neighbouring values copied verbatim. `write` emits
 * the row blocks again and derives `ROW` column spans, `DIMENSIONS`, `DBCELL`
 * and `INDEX`.
 *
 * @module legacy-excel-cell-table
 */
import { reject } from './legacy-excel-record-edit-model.js';
import {
	ByteWriter,
	rec,
	viewOf,
	type XlsRec,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import type { XlsRange } from './legacy-excel-workbook-types.js';

/** One physical cell record (or packed run) with the records attached to it. */
export interface CellItem {
	row: number;
	first: number;
	last: number;
	records: XlsRec[];
}

export interface TableRow {
	record?: XlsRec;
	items: CellItem[];
	/** Column span needs recomputing. */
	touched: boolean;
}

export const FORMULA = 0x0006;
const SINGLE = new Set([0x0006, 0x0201, 0x0203, 0x0204, 0x0205, 0x027e, 0x00fd, 0x00d6]);
const ATTACHED = new Set([0x04bc, 0x0221, 0x0236, 0x0207]);
const ROW = 0x0208;
const MULRK = 0x00bd;
const MULBLANK = 0x00be;
const DBCELL = 0x00d7;
const DIMENSIONS = 0x0200;

export function inRange(range: XlsRange, row: number, col: number): boolean {
	return (
		row >= range.firstRow && row <= range.lastRow && col >= range.firstCol && col <= range.lastCol
	);
}

/** Inclusive range of a `RefU`-prefixed record (`SHRFMLA`, `ARRAY`, `TABLE`). */
export function refU(data: Uint8Array): XlsRange {
	if (data.length < 6) reject('malformed-records');
	const view = viewOf(data);
	return {
		firstRow: view.getUint16(0, true),
		lastRow: view.getUint16(2, true),
		firstCol: data[4]!,
		lastCol: data[5]!,
	};
}

export class XlsCellTable {
	readonly rows = new Map<number, TableRow>();
	/** Records found between cell records that are not part of the table. */
	readonly #others: readonly XlsRec[];
	/** The table's records as they are in the sheet until `write` replaces them. */
	readonly #original: readonly XlsRec[];
	readonly #blocked: boolean;

	constructor(private readonly sheet: XlsSubstream) {
		const { records } = sheet;
		let first = -1;
		let last = -1;
		let depth = 0;
		let owner: CellItem | undefined;
		const pending: { record: XlsRec; at: number }[] = [];
		let blocked = false;
		records.forEach((record, at) => {
			if (record.op === 0x0809) depth++;
			if (record.op === 0x000a) depth--;
			const inTable = depth === 1 && this.#place(record, owner, (item) => (owner = item));
			if (inTable) {
				if (record.op === DBCELL) blocked = true;
				if (first < 0) first = at;
				last = at;
			} else {
				owner = undefined;
				pending.push({ record, at });
			}
		});
		for (const row of this.rows.values()) {
			for (let i = 1; i < row.items.length; i++) {
				if (row.items[i]!.first > row.items[i - 1]!.last) continue;
				row.items.sort((a, b) => a.first - b.first);
				break;
			}
		}
		this.#blocked = blocked || sheet.index !== undefined;
		this.#original = first < 0 ? [] : records.slice(first, last + 1);
		if (!records.some((record) => record.op === DIMENSIONS)) reject('malformed-records');
		this.#others = pending
			.filter((item) => item.at > first && item.at < last)
			.map((item) => item.record);
	}

	/** Add one table record to the model. False when it is not part of the table. */
	#place(record: XlsRec, owner: CellItem | undefined, own: (item: CellItem | undefined) => void) {
		const { op, data } = record;
		if (op === DBCELL) {
			own(undefined);
			return true;
		}
		if (op === ROW) {
			if (data.length !== 16) reject('malformed-records');
			const row = this.#row(viewOf(data).getUint16(0, true));
			if (row.record) reject('malformed-records');
			row.record = record;
			own(undefined);
			return true;
		}
		if (owner && (ATTACHED.has(op) || op === 0x003c)) {
			owner.records.push(record);
			return true;
		}
		if (ATTACHED.has(op)) reject('malformed-records');
		const packed = op === MULRK || op === MULBLANK;
		if (!packed && !SINGLE.has(op)) return false;
		const stride = op === MULRK ? 6 : 2;
		if (data.length < 6 + (packed ? stride : 0)) reject('malformed-records');
		const view = viewOf(data);
		const first = view.getUint16(2, true);
		const last = packed ? view.getUint16(data.length - 2, true) : first;
		if (last > 255 || last < first) reject('malformed-records');
		if (packed && (last - first + 1) * stride !== data.length - 6) reject('malformed-records');
		const item: CellItem = { row: view.getUint16(0, true), first, last, records: [record] };
		this.#row(item.row).items.push(item);
		own(item);
		return true;
	}

	#row(index: number): TableRow {
		let row = this.rows.get(index);
		if (!row) this.rows.set(index, (row = { items: [], touched: false }));
		return row;
	}

	*items(): IterableIterator<CellItem> {
		for (const row of this.rows.values()) yield* row.items;
	}

	find(row: number, col: number): CellItem | undefined {
		const found = this.rows.get(row)?.items.filter((i) => col >= i.first && col <= i.last) ?? [];
		if (found.length > 1) reject('ambiguous-cell');
		return found[0];
	}

	/** Cell format index stored at a coordinate. */
	xf(row: number, col: number): number | undefined {
		const item = this.find(row, col);
		if (!item) return undefined;
		const { op, data } = item.records[0]!;
		const stride = op === MULRK ? 6 : op === MULBLANK ? 2 : 0;
		return viewOf(data).getUint16(4 + (col - item.first) * stride, true);
	}

	/** Replace, insert or (with no records) remove the cell at a coordinate. */
	put(row: number, col: number, records: XlsRec[] | undefined): void {
		const existing = this.find(row, col);
		if (!existing && !records) return;
		const target = this.#row(row);
		target.touched = true;
		const next: CellItem[] = [];
		if (existing) next.push(...split(existing, existing.first, col - 1));
		if (records) next.push({ row, first: col, last: col, records });
		if (existing) next.push(...split(existing, col + 1, existing.last));
		let at = existing ? target.items.indexOf(existing) : 0;
		if (!existing) while (at < target.items.length && target.items[at]!.first < col) at++;
		target.items.splice(at, existing ? 1 : 0, ...next);
	}

	/**
	 * Move cells: `move` gives the new place of each one, or undefined for a cell that goes. No two
	 * cells may get the same place. Records that name a cell or a range of an array follow with it.
	 */
	relocate(move: (row: number, col: number) => { row: number; col: number } | undefined): void {
		const placed: CellItem[] = [];
		for (const row of this.rows.values()) {
			const kept = row.items.filter((item) => {
				const places = Array.from({ length: item.last - item.first + 1 }, (_, i) => move(item.row, item.first + i));
				if (places.every((place, i) => place?.row === item.row && place.col === item.first + i)) return true;
				for (let from = 0; from < places.length; ) {
					const start = places[from];
					let to = from + 1;
					while (to < places.length && (start ? places[to]?.row === start.row && places[to]!.col === start.col + to - from : !places[to])) to++;
					if (start) {
						const [part] = item.first === item.last ? [item] : split(item, item.first + from, item.first + to - 1);
						placed.push(relocated(part!, start.row, start.col));
					}
					from = to;
				}
				return false;
			});
			if (kept.length === row.items.length) continue;
			row.items = kept;
			row.touched = true;
		}
		const changed = new Set<TableRow>();
		for (const item of placed) {
			const row = this.#row(item.row);
			row.items.push(item);
			row.touched = true;
			changed.add(row);
		}
		for (const { items } of changed) {
			items.sort((a, b) => a.first - b.first);
			if (items.some((item, i) => i > 0 && item.first <= items[i - 1]!.last)) reject('ambiguous-cell');
		}
	}

	/** The `ROW` record of a row, created with the sheet's default height when missing. */
	rowRecord(index: number): XlsRec {
		const row = this.#row(index);
		if (!row.record) {
			const defaults = this.sheet.records.find((record) => record.op === 0x0225)?.data;
			const height = defaults && defaults.length >= 4 ? viewOf(defaults).getUint16(2, true) : 255;
			row.record = rec(ROW, defaultRow(index, height));
			row.touched = true;
		}
		return row.record;
	}

	/** Write the row blocks back into the sheet's record list. Call once. */
	write(): void {
		for (const [index, row] of this.rows) {
			if (row.items.length === 0 && !row.record) this.rows.delete(index);
			else if (this.#blocked || row.touched) this.rowRecord(index);
		}
		const order = [...this.rows.keys()].sort((a, b) => a - b);
		for (const index of order) {
			const row = this.rows.get(index)!;
			if (!row.touched || !row.record) continue;
			const data = row.record.data.slice();
			const view = viewOf(data);
			view.setUint16(2, row.items[0]?.first ?? 0, true);
			view.setUint16(4, row.items.length ? row.items.at(-1)!.last + 1 : 0, true);
			row.record.data = data;
		}
		let blocks: XlsRec[] | undefined = this.#blocked ? [] : undefined;
		let out: XlsRec[] = [];
		const firstRow = order[0] ?? 0;
		const lastRow = order.at(-1) ?? -1;
		for (let start = firstRow, at = 0; start <= lastRow; start += 32) {
			const block: { index: number; row: TableRow }[] = [];
			for (; at < order.length && order[at]! < start + 32; at++)
				block.push({ index: order[at]!, row: this.rows.get(order[at]!)! });
			for (const { row } of block) if (row.record) out.push(row.record);
			const cellRecords = block.flatMap(({ row }) => row.items.flatMap((item) => item.records));
			for (const record of cellRecords) out.push(record);
			if (!blocks) continue;
			const cell = dbCell(block.map(({ row }) => row));
			if (!cell) blocks = undefined;
			else {
				blocks.push(cell);
				out.push(cell);
			}
		}
		if (!blocks) out = out.filter((record) => record.op !== DBCELL);
		for (const record of this.#others) out.push(record);
		const { records } = this.sheet;
		const start = this.#original.length
			? records.indexOf(this.#original[0]!)
			: records.findIndex((record) => record.op === DIMENSIONS) + 1;
		const tail = records.slice(start + this.#original.length);
		records.length = start;
		for (const record of out) records.push(record);
		for (const record of tail) records.push(record);
		this.#index(blocks, firstRow, lastRow + 1);
		this.#dimensions(order);
	}

	/** Without usable row blocks `INDEX` is dropped: it is optional and only speeds up loading. */
	#index(blocks: XlsRec[] | undefined, first: number, end: number): void {
		const { index, records } = this.sheet;
		if (!index) return;
		if (!blocks || blocks.length > 2048) {
			records.splice(records.indexOf(index.record), 1);
			this.sheet.index = undefined;
			return;
		}
		const data = new ByteWriter().bytes(index.record.data.subarray(0, 4)).u32(first).u32(end);
		index.record.data = data
			.u32(0)
			.bytes(new Uint8Array(blocks.length * 4))
			.done();
		index.pointers.blocks = blocks;
	}

	/** Grow the used range to cover every row and cell; it is never shrunk. */
	#dimensions(order: readonly number[]): void {
		const at = this.sheet.records.findIndex((record) => record.op === DIMENSIONS);
		const record = this.sheet.records[at];
		if (!record || record.data.length < 12) reject('malformed-records');
		const data = record.data.slice();
		const view = viewOf(data);
		const old = [
			view.getUint32(0, true),
			view.getUint32(4, true),
			view.getUint16(8, true),
			view.getUint16(10, true),
		] as const;
		let [firstRow, endRow, firstCol, endCol] = old as readonly number[] as number[];
		if (old[1] <= old[0] || old[3] <= old[2]) [firstRow, endRow, firstCol, endCol] = [65536, 0, 256, 0];
		for (const index of order) {
			const row = this.rows.get(index)!;
			if (!row.items.length) continue;
			firstRow = Math.min(firstRow!, index);
			endRow = Math.max(endRow!, index + 1);
			firstCol = Math.min(firstCol!, row.items[0]!.first);
			endCol = Math.max(endCol!, row.items.at(-1)!.last + 1);
		}
		if (endRow! <= firstRow!) return;
		view.setUint32(0, firstRow!, true);
		view.setUint32(4, endRow!, true);
		view.setUint16(8, firstCol!, true);
		view.setUint16(10, endCol!, true);
		record.data = data;
	}
}

/** The same cells at another place. */
function relocated(item: CellItem, row: number, col: number): CellItem {
	const [down, right] = [row - item.row, col - item.first];
	const records = item.records.map((record, i) => {
		const own = i === 0;
		if (!own && record.op !== 0x0221 && record.op !== 0x0236) return record;
		const data = record.data.slice();
		const view = viewOf(data);
		if (own) {
			view.setUint16(0, row, true);
			view.setUint16(2, col, true);
			if (record.op === MULRK || record.op === MULBLANK) view.setUint16(data.length - 2, item.last + right, true);
		} else {
			view.setUint16(0, view.getUint16(0, true) + down, true);
			view.setUint16(2, view.getUint16(2, true) + down, true);
			view.setUint8(4, data[4]! + right);
			view.setUint8(5, data[5]! + right);
		}
		return rec(record.op, data);
	});
	return { row, first: col, last: item.last + right, records };
}

/** The cells `[from, to]` of a packed run as their own records. */
function split(item: CellItem, from: number, to: number): CellItem[] {
	if (to < from) return [];
	const { op, data } = item.records[0]!;
	const stride = op === MULRK ? 6 : 2;
	const cells = data.subarray(4 + (from - item.first) * stride, 4 + (to - item.first + 1) * stride);
	const out = new ByteWriter().u16(item.row).u16(from).bytes(cells);
	if (from === to) {
		const single = rec(op === MULRK ? 0x027e : 0x0201, out.done());
		return [{ row: item.row, first: from, last: to, records: [single] }];
	}
	return [{ row: item.row, first: from, last: to, records: [rec(op, out.u16(to).done())] }];
}

/** `ROW` payload: default height, no outline or format. */
function defaultRow(row: number, height: number): Uint8Array {
	return new ByteWriter()
		.u16(row)
		.u16(0)
		.u16(0)
		.u16(height)
		.u32(0)
		.u16(0x0100)
		.u16(0x000f)
		.done();
}

/**
 * `DBCELL` of one block: distance back to the first `ROW`, then for each row
 * the distance from the previous row's first cell (from the end of the first
 * `ROW` for the first). Undefined when a distance does not fit 16 bits.
 */
function dbCell(rows: readonly TableRow[]): XlsRec | undefined {
	if (rows.length === 0) return rec(DBCELL, [0, 0, 0, 0]);
	const offsets: number[] = [];
	let cells = 0;
	let previous = -(rows.length - 1) * 20;
	for (const row of rows) {
		// A block that ends in rows without cells has no cell address left to point at.
		offsets.push(cells - previous);
		previous = cells;
		for (const item of row.items)
			for (const record of item.records) cells += 4 + record.data.length;
	}
	if (offsets.some((offset) => offset > 0xffff)) return undefined;
	const out = new ByteWriter().u32(rows.length * 20 + cells);
	for (const offset of offsets) out.u16(offset);
	return rec(DBCELL, out.done());
}
