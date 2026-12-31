/**
 * Raw `Prl` handling for the DOC edit engine: split a grpprl into complete
 * records without interpreting them, drop or replace selected properties, and
 * keep every other record byte for byte ([MS-DOC] 2.2.5, 2.6).
 *
 * @module doc-edit-prl
 */
import { refuse } from './doc-edit-error.js';
import { sprmGroup } from './doc-sprm.js';

/** One property modifier with its complete bytes (opcode, length prefix, operand). */
export interface RawPrl {
	readonly opcode: number;
	readonly bytes: Uint8Array;
}

/** Remove every record of `remove`, then add `add` at the end (or at the front). */
export interface PrlEdit {
	readonly remove: readonly number[];
	readonly add?: Uint8Array | undefined;
	readonly front?: boolean;
}

const FIXED = [1, 1, 2, 4, 2, 2, -1, 3] as const;

function prlLength(b: Uint8Array, at: number): number {
	const opcode = b[at]! | (b[at + 1]! << 8);
	const fixed = FIXED[opcode >>> 13]!;
	if (fixed >= 0) return 2 + fixed;
	if (at + 3 > b.length) return Infinity;
	if (opcode === 0xd608) return at + 4 > b.length ? Infinity : 3 + (b[at + 2]! | (b[at + 3]! << 8));
	const cb = b[at + 2]!;
	if (opcode !== 0xc615 || cb !== 255) return 3 + cb;
	// Oversized sprmPChgTabs: the counts inside the operand give its size.
	const del = b[at + 3] ?? 0;
	const add = b[at + 4 + del * 4] ?? 0;
	return 5 + del * 4 + add * 3;
}

/** Split a grpprl; zero padding at the end is dropped, any other damage refuses the edit. */
export function splitPrls(grpprl: Uint8Array): RawPrl[] {
	const out: RawPrl[] = [];
	for (let at = 0; at < grpprl.length; ) {
		if (at + 2 > grpprl.length || (grpprl[at] === 0 && grpprl[at + 1] === 0)) {
			if (grpprl.subarray(at).some((v) => v !== 0)) refuse('opaque-formatting');
			break;
		}
		const length = prlLength(grpprl, at);
		if (at + length > grpprl.length) refuse('opaque-formatting');
		out.push({ opcode: grpprl[at]! | (grpprl[at + 1]! << 8), bytes: grpprl.subarray(at, at + length) });
		at += length;
	}
	return out;
}

export function concatBytes(parts: readonly Uint8Array[]): Uint8Array {
	const out = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
	let at = 0;
	for (const p of parts) {
		out.set(p, at);
		at += p.length;
	}
	return out;
}

export function joinPrls(prls: readonly RawPrl[]): Uint8Array {
	return concatBytes(prls.map((p) => p.bytes));
}

/** Keep the records `keep` accepts, in order. */
export function filterPrls(grpprl: Uint8Array, keep: (opcode: number) => boolean): Uint8Array {
	return joinPrls(splitPrls(grpprl).filter((p) => keep(p.opcode)));
}

export function editGrpprl(grpprl: Uint8Array, edits: readonly PrlEdit[]): Uint8Array {
	const removed = new Set(edits.flatMap((e) => e.remove));
	const kept = splitPrls(grpprl).filter((p) => !removed.has(p.opcode)).map((p) => p.bytes);
	const front = edits.filter((e) => e.add && e.front).map((e) => e.add!);
	const back = edits.filter((e) => e.add && !e.front).map((e) => e.add!);
	return concatBytes([...front, ...kept, ...back]);
}

/** Serialize one Prl with a fixed-size operand given as little-endian bytes. */
export function prl(opcode: number, ...operand: number[]): Uint8Array {
	return Uint8Array.from([opcode & 255, opcode >>> 8, ...operand.map((v) => v & 255)]);
}

export function prl16(opcode: number, value: number): Uint8Array {
	return prl(opcode, value, value >> 8);
}

/** Properties that make a character a placeholder (field mark, picture, note mark) or a tracked change:
 * text inserted next to such a character must not inherit them. */
const NOT_INHERITED = new Set([
	0x0800, 0x0801, 0x0802, 0x0806, 0x080a, 0x0855, 0x0856, 0x0818, 0x2a90, 0x6a03, 0x6a09, 0x680e,
	0x4804, 0x4863, 0x4867, 0x4807, 0x6805, 0x6864, 0xca57, 0xca62, 0xca89, 0x2a83, 0x2859, 0xc81a,
]);

/** Character formatting new text takes over from an existing neighbour. */
export function inheritableChpx(grpprl: Uint8Array): Uint8Array {
	return filterPrls(grpprl, (op) => !NOT_INHERITED.has(op));
}

const PARAGRAPH_TABLE_FLAGS = new Set([0x2417, 0x244b, 0x244c, 0x6646, 0x646b]);
/** Table membership: must follow the mark, not the paragraph's own formatting. */
const TABLE_MEMBERSHIP = new Set([0x2416, 0x6649, 0x664a, 0x244b, 0x244c, 0x2417]);

/** Where a paragraph stands in tables, and the table row it ends. */
export const isTableProperty = (op: number): boolean => sprmGroup(op) === 5 || TABLE_MEMBERSHIP.has(op) || op === 0x6646 || op === 0x646b;

/** Paragraph formatting for an additional paragraph next to an existing one: no cell or row end, no TAP, no tracked change. */
export function inheritablePapx(grpprl: Uint8Array): Uint8Array {
	return filterPrls(grpprl, (op) => sprmGroup(op) !== 5 && !PARAGRAPH_TABLE_FLAGS.has(op) && op !== 0xc645 && op !== 0xc66f && op !== 0xc63f && op !== 0x2664);
}

/** `formatting` with the table membership records of `mark` (used when a paragraph takes over a cell mark). */
export function withTableMembership(formatting: Uint8Array, mark: Uint8Array): Uint8Array {
	return concatBytes([
		filterPrls(formatting, (op) => !TABLE_MEMBERSHIP.has(op) && sprmGroup(op) !== 5),
		filterPrls(mark, (op) => TABLE_MEMBERSHIP.has(op)),
	]);
}
