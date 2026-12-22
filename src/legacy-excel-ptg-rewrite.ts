/**
 * In-place changes to BIFF8 token streams: turning the relative tokens of a
 * shared formula into the tokens of one cell, and renumbering the workbook
 * tables (`NAME`, `EXTERNSHEET`) that tokens index. Any token this module does
 * not know stops the edit, because its size would be a guess.
 *
 * @module legacy-excel-ptg-rewrite
 */
import { reject } from './legacy-excel-record-edit-model.js';
import { refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

export interface PtgToken {
	/** Offset of the token byte. */
	at: number;
	ptg: number;
	/** Token without its class bits (0x20..0x3F for operands, as stored otherwise). */
	base: number;
	size: number;
}

/** Payload size of fixed-size tokens, by `base`. */
const SIZES: Readonly<Record<number, number>> = {
	0x01: 4,
	0x02: 4,
	0x16: 0,
	0x1c: 1,
	0x1d: 1,
	0x1e: 2,
	0x1f: 8,
	0x20: 7,
	0x21: 2,
	0x22: 3,
	0x23: 4,
	0x24: 4,
	0x25: 8,
	0x26: 6,
	0x27: 6,
	0x28: 6,
	0x29: 2,
	0x2a: 4,
	0x2b: 8,
	0x2c: 4,
	0x2d: 8,
	0x39: 6,
	0x3a: 6,
	0x3b: 10,
	0x3c: 6,
	0x3d: 10,
};

/** Every token of an `Rgce`. */
export function ptgTokens(rgce: Uint8Array): PtgToken[] {
	const out: PtgToken[] = [];
	const view = viewOf(rgce);
	let at = 0;
	while (at < rgce.length) {
		const ptg = rgce[at]!;
		const base = ptg >= 0x40 && ptg < 0x80 ? (ptg & 0x1f) | 0x20 : ptg;
		let payload = base >= 0x03 && base <= 0x15 ? 0 : SIZES[base];
		if (base === 0x17) {
			if (at + 3 > rgce.length) reject('malformed-records');
			payload = 2 + rgce[at + 1]! * (rgce[at + 2]! & 1 ? 2 : 1);
		} else if (base === 0x18) {
			// PtgExtend: elf tokens of natural-language formulas, 4 bytes after the type.
			payload = 5;
		} else if (base === 0x19) {
			if (at + 4 > rgce.length) reject('malformed-records');
			payload = rgce[at + 1]! & 0x04 ? 3 + 2 * (view.getUint16(at + 2, true) + 1) : 3;
		}
		if (payload === undefined || at + 1 + payload > rgce.length) refuse('formula-tokens-not-supported');
		out.push({ at, ptg, base, size: payload + 1 });
		at += payload + 1;
	}
	return out;
}

/** The tokens a shared formula has in one of its cells. */
export function unshareTokens(rgce: Uint8Array, row: number, col: number): Uint8Array {
	const out = rgce.slice();
	const view = viewOf(out);
	const relocate = (rowAt: number, colAt: number): void => {
		const field = view.getUint16(colAt, true);
		if (field & 0x8000)
			view.setUint16(rowAt, (view.getUint16(rowAt, true) + row) & 0xffff, true);
		if (field & 0x4000) view.setUint16(colAt, (field & 0xc000) | ((field + col) & 0xff), true);
	};
	for (const { at, ptg, base } of ptgTokens(rgce)) {
		if (base === 0x2c) {
			out[at] = ptg - 0x08;
			relocate(at + 1, at + 3);
		} else if (base === 0x2d) {
			out[at] = ptg - 0x08;
			relocate(at + 1, at + 5);
			relocate(at + 3, at + 7);
		} else if (base === 0x3a) relocate(at + 3, at + 5);
		else if (base === 0x3b) {
			relocate(at + 3, at + 7);
			relocate(at + 5, at + 9);
		}
	}
	return out;
}

/** Location of the token bytes in one formula-bearing record. */
interface FormulaSpan {
	start: number;
	length: number;
}

function spans(record: XlsRec): FormulaSpan[] {
	const { op, data } = record;
	const view = viewOf(data);
	const u16 = (at: number): number => {
		if (at + 2 > data.length) reject('malformed-records');
		return view.getUint16(at, true);
	};
	const checked = (list: FormulaSpan[]): FormulaSpan[] => {
		if (list.some((span) => span.start + span.length > data.length)) reject('malformed-records');
		return list.filter((span) => span.length > 0);
	};
	switch (op) {
		case 0x0006:
			return checked([{ start: 22, length: u16(20) }]);
		case 0x04bc:
			return checked([{ start: 10, length: u16(8) }]);
		case 0x0221:
			return checked([{ start: 14, length: u16(12) }]);
		case 0x0018: {
			const wide = (data[14]! & 1) !== 0;
			return checked([{ start: 15 + data[3]! * (wide ? 2 : 1), length: u16(4) }]);
		}
		case 0x01b1: {
			const first = u16(2);
			const second = u16(4);
			const end = data.length - first - second;
			return checked([
				{ start: end, length: first },
				{ start: end + first, length: second },
			]);
		}
		case 0x01be: {
			let at = 4;
			for (let i = 0; i < 4; i++) at += 3 + u16(at) * (data[at + 2]! & 1 ? 2 : 1);
			const first = u16(at);
			const second = u16(at + 4 + first);
			return checked([
				{ start: at + 4, length: first },
				{ start: at + 8 + first, length: second },
			]);
		}
		case 0x1051:
			return checked([{ start: 8, length: u16(6) }]);
		case 0x087a:
			return checked(conditionSpans(data) ?? []);
		default:
			return [];
	}
}

/**
 * Formulas of a `CF12` rule (MS-XLS 2.4.43): its conditions, and the values of a colour scale, data bar
 * or icon set. Undefined when the record does not have the expected layout.
 */
function conditionSpans(data: Uint8Array): FormulaSpan[] | undefined {
	const view = viewOf(data);
	const out: FormulaSpan[] = [];
	let at = 0;
	const u16 = (): number => {
		at += 2;
		return view.getUint16(at - 2, true);
	};
	const formula = (length: number): void => {
		out.push({ start: at, length });
		at += length;
	};
	/** `CFVO`: a formula, or a number unless it is the smallest or largest value. */
	const value = (): void => {
		const type = view.getUint8(at++);
		const length = u16();
		if (length) formula(length);
		else if (type !== 2 && type !== 3) at += 8;
	};
	try {
		at = 22 + (view.getUint32(18, true) || 2);
		formula(view.getUint16(14, true));
		formula(view.getUint16(16, true));
		formula(u16());
		at += 5; // stop flag, priority and template
		at += 1 + view.getUint8(at);
		const kind = data[12];
		if (kind === 3 || kind === 4 || kind === 6) {
			const count = kind === 4 ? 2 : view.getUint8(at + 3);
			if (count > (kind === 3 ? 3 : 5)) return undefined;
			at += 6;
			if (kind === 4) at += 16; // colour
			for (let i = 0; i < count; i++) {
				value();
				at += kind === 3 ? 8 : kind === 6 ? 5 : 0;
			}
		}
	} catch (error) {
		if (error instanceof RangeError) return undefined;
		throw error;
	}
	return at <= data.length ? out : undefined;
}

/** Records that may hold tokens this module does not locate. */
const OPAQUE_FORMULAS = new Set([0x005d, 0x01b6, 0x087a]);

/**
 * Visit every token of every formula in `records`, allowing same-size changes.
 * Returns false when a record may hold further formulas that were not visited.
 */
export function visitFormulas(
	records: readonly XlsRec[],
	visit: (token: PtgToken, view: DataView, record: XlsRec) => void,
): boolean {
	let complete = true;
	for (const record of records) {
		if (OPAQUE_FORMULAS.has(record.op) && hasOpaqueFormula(record)) complete = false;
		for (const span of spans(record)) {
			const rgce = record.data.subarray(span.start, span.start + span.length);
			const view = viewOf(rgce);
			for (const token of ptgTokens(rgce)) visit(token, view, record);
		}
	}
	return complete;
}

/** `OBJ` and `TXO` without a linked cell, list range or macro hold no tokens; those of a `CF12` are located. */
function hasOpaqueFormula(record: XlsRec): boolean {
	const { op, data } = record;
	const view = viewOf(data);
	if (op === 0x01b6) return data.length > 18;
	if (op === 0x087a) return conditionSpans(data) === undefined;
	if (op !== 0x005d) return true;
	for (let at = 0; at + 4 <= data.length; ) {
		const type = view.getUint16(at, true);
		const size = view.getUint16(at + 2, true);
		if (type === 0) return false;
		// A drop-down list ends the record; the filter arrows of Excel name no range.
		if (type === 0x13) return at + 6 > data.length || view.getUint16(at + 4, true) !== 0;
		// FtCmo, FtGmo, FtCf, FtPioGrbit, FtSbs, FtNts carry no formula.
		if (![0x15, 0x06, 0x07, 0x08, 0x0c, 0x0d].includes(type)) return true;
		at += 4 + size;
	}
	return false;
}
