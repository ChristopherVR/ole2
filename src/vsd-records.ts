/** Builders for the chunks of new shapes, and edits that change which sheets a record refers to. */
import { readVsdRecordCells, vsdCellLayout } from './vsd-cells.js';
import { dataView, VSD_CHUNK_HEADER } from './vsd-chunks.js';
import { readVsdFormula, type VsdCellAddress } from './vsd-formula.js';
import { VsdError } from './vsd-reader.js';

/** Most characters of a text in a formula that this package writes. */
const MAX_TEXT = 32_000;

export function joinBytes(parts: readonly Uint8Array[]): Uint8Array {
	const output = new Uint8Array(parts.reduce((total, part) => total + part.length, 0));
	let cursor = 0;
	for (const part of parts) {
		output.set(part, cursor);
		cursor += part.length;
	}
	return output;
}

export function u32(...values: readonly number[]): Uint8Array {
	const bytes = new Uint8Array(values.length * 4);
	values.forEach((value, i) => dataView(bytes).setUint32(i * 4, value, true));
	return bytes;
}

export function f64(...values: readonly number[]): Uint8Array {
	const bytes = new Uint8Array(values.length * 8);
	values.forEach((value, i) => dataView(bytes).setFloat64(i * 8, value, true));
	return bytes;
}

function chunkHeader(
	type: number,
	id: number,
	list: number,
	length: number,
	level: number,
	marker: number,
): Uint8Array {
	const header = new Uint8Array(VSD_CHUNK_HEADER);
	const view = dataView(header);
	view.setUint32(0, type, true);
	view.setUint32(4, id, true);
	view.setUint32(8, list, true);
	view.setUint32(12, length, true);
	view.setUint16(16, level, true);
	header[18] = marker;
	return header;
}

/** A chunk without a trailer, such as text or a picture. */
export function vsdChunk(
	type: number,
	id: number,
	level: number,
	data: Uint8Array,
	marker = 0x50,
): Uint8Array {
	return joinBytes([chunkHeader(type, id, 0, data.length, level, marker), data]);
}

/** A list of the given child ids. `next` is the id its next child will get. */
export function vsdList(
	type: number,
	id: number,
	level: number,
	ids: readonly number[],
	next = ids.length ? Math.max(...ids) + 1 : 0,
	marker = 0x50,
	head = new Uint8Array(24),
): Uint8Array {
	const sub = head.slice();
	const view = dataView(sub);
	view.setUint32(sub.length - 12, ids.length, true);
	view.setUint32(sub.length - 8, next, true);
	view.setUint32(sub.length - 4, 0, true);
	const body = joinBytes([u32(sub.length, ids.length * 4), sub, u32(...ids), u32(0)]);
	return joinBytes([chunkHeader(type, id, next, body.length - 12, level, marker), body]);
}

/** A cell block of a record: kind 2 is a formula and kind 3 a list of dependents. */
export function vsdCellBlock(kind: 1 | 2 | 3 | 4 | 5, cell: number, data: Uint8Array): Uint8Array {
	return joinBytes([u32(data.length + 6), Uint8Array.of(kind, cell), data]);
}

export function vsdDependent(sheet: number, address: VsdCellAddress): Uint8Array {
	return joinBytes([u32(sheet, address.row), Uint8Array.of(address.section, address.cell)]);
}

/** Pieces of formulas in stored postfix order. */
export const vsdFormulaCode = {
	cell: (cell: number): Uint8Array => Uint8Array.of(0x75, cell, 0, 0, 0x60),
	number: (value: number): Uint8Array => joinBytes([Uint8Array.of(0x20), f64(value)]),
	whole: (value: number): Uint8Array => Uint8Array.of(0x62, value & 0xff, value >>> 8),
	add: Uint8Array.of(3),
	subtract: Uint8Array.of(4),
	multiply: Uint8Array.of(5),
	divide: Uint8Array.of(6),
	power: Uint8Array.of(7),
	group: Uint8Array.of(0xe4),
	call: (fn: number): Uint8Array => Uint8Array.of(0x80, fn, 0, 0, 0x40),
	row: (row: number, section: number, cell: number): Uint8Array =>
		joinBytes([Uint8Array.of(0x72), u32(row), Uint8Array.of(section, cell, 0)]),
	/** `a;b` as a string constant. */
	text: (text: string): Uint8Array => {
		const value = text.replaceAll('"', '""');
		if (value.length > MAX_TEXT) throw new VsdError('string-length');
		// A long text has its length in four bytes.
		const head = value.length > 255 ? joinBytes([Uint8Array.of(0x69), u32(value.length)]) : Uint8Array.of(0x60, value.length);
		const bytes = new Uint8Array(value.length * 2 + 2);
		for (let i = 0; i < value.length; i++) {
			dataView(bytes).setUint16(i * 2, value.charCodeAt(i), true);
		}
		return joinBytes([head, bytes]);
	},
	end: Uint8Array.of(0xfe),
};

export function vsdFormula(cell: number, ...code: readonly Uint8Array[]): Uint8Array {
	return vsdCellBlock(2, cell, joinBytes([...code, vsdFormulaCode.end]));
}

export interface VsdDependentEntry extends VsdCellAddress {
	readonly sheet: number;
}

export interface VsdRecordFormula {
	readonly cell: number;
	readonly bytes: Uint8Array;
	/** Offsets of sheet ids inside the formula. */
	readonly sheets: readonly number[];
}

export interface VsdRecordLinks {
	readonly formulas: readonly VsdRecordFormula[];
	readonly dependents: ReadonlyMap<number, readonly VsdDependentEntry[]>;
}

/** Everything in a record that names a sheet; undefined for records without cells. */
export function readVsdRecordLinks(type: number, data: Uint8Array): VsdRecordLinks | undefined {
	if (!vsdCellLayout(type)) return undefined;
	const formulas: VsdRecordFormula[] = [];
	const dependents = new Map<number, VsdDependentEntry[]>();
	const view = dataView(data);
	for (const { kind, cell, offset, length } of readVsdRecordCells(type, data).blocks) {
		const start = offset + 6;
		const end = offset + length;
		if (kind === 2) {
			const bytes = data.subarray(start, end);
			const tokens = readVsdFormula(bytes);
			if (!tokens) throw new VsdError('unsupported-formula');
			const sheets = tokens.flatMap(({ sheetAt }) => (sheetAt === undefined ? [] : [sheetAt]));
			formulas.push({ cell, bytes, sheets });
		} else if (kind === 3) {
			if ((length - 6) % 10) throw new VsdError('dependent-list');
			const entries = dependents.get(cell) ?? [];
			dependents.set(cell, entries);
			for (let at = start; at < end; at += 10) {
				entries.push({
					sheet: view.getUint32(at, true),
					row: view.getUint32(at + 4, true),
					section: data[at + 8]!,
					cell: data[at + 9]!,
				});
			}
		} else if (kind !== 1 && kind !== 4 && kind !== 5) {
			throw new VsdError('unsupported-cell-block');
		}
	}
	return { formulas, dependents };
}

export interface VsdLinkChange {
	/** New formula bytes, or undefined to leave the stored value as a constant. */
	readonly formula?: (formula: VsdRecordFormula) => Uint8Array | undefined;
	/** New dependents of one cell; an empty list removes the block. */
	readonly dependents?: (
		cell: number,
		entries: readonly VsdDependentEntry[],
	) => readonly VsdDependentEntry[];
	/** Dependents to add, by cell. */
	readonly add?: ReadonlyMap<number, readonly VsdDependentEntry[]>;
}

/** Rewrite the formulas and dependent lists of a record; stored values keep their bytes. */
export function changeVsdRecordLinks(
	type: number,
	data: Uint8Array,
	change: VsdLinkChange,
): Uint8Array {
	const { layout, blocks: stored } = readVsdRecordCells(type, data);
	const links = readVsdRecordLinks(type, data)!;
	const first = layout.flag + 1 + layout.maskBytes;
	const head = new Uint8Array(Math.max(first, Math.min(data.length, first)));
	head.set(data.subarray(0, first));
	const blocks: Uint8Array[] = [];
	const pending = new Map(change.add ?? []);
	for (const [cell, entries] of links.dependents) {
		const next = [
			...(change.dependents?.(cell, entries) ?? entries),
			...(pending.get(cell) ?? []),
		];
		pending.delete(cell);
		if (next.length) {
			blocks.push(vsdCellBlock(3, cell, joinBytes(next.map((item) => vsdDependent(item.sheet, item)))));
		}
	}
	for (const [cell, entries] of pending) {
		blocks.push(
			vsdCellBlock(3, cell, joinBytes(entries.map((item) => vsdDependent(item.sheet, item)))),
		);
	}
	for (const formula of links.formulas) {
		const bytes = change.formula ? change.formula(formula) : formula.bytes;
		if (bytes) blocks.push(vsdCellBlock(2, formula.cell, bytes));
		else {
			head[layout.flag] = 1;
			head[layout.flag + 1 + (formula.cell >>> 3)]! |= 1 << (formula.cell & 7);
		}
	}
	// Errors and large values belong to a formula, and readers in styles stay as they are.
	for (const { kind, cell, offset, length } of stored) {
		if (kind === 2 || kind === 3) continue;
		const formula = links.formulas.find((item) => item.cell === cell);
		if (kind !== 5 && formula && change.formula && !change.formula(formula)) continue;
		blocks.push(data.subarray(offset, offset + length));
	}
	return joinBytes([head, ...blocks]);
}

