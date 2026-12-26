/**
 * Formula tokens of Excel 5.0 in the layout of Excel 2, 3 and 4: the reverse of
 * `legacy-excel-old-formulas`. A formula without a form there gives undefined.
 *
 * @module legacy-excel-old-write-formulas
 */
import type { OldFormula } from './legacy-excel-old-formulas.js';
import type { OldVersion } from './legacy-excel-old-records.js';
import { ByteWriter } from './legacy-excel-stream-model.js';
import { XLS_FUNCTIONS } from './legacy-excel-workbook-functions.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

/** Links and names of the sheet that a formula is on. */
export interface OldTarget {
	/** Position of the link to a sheet of the workbook, 0 for the own one, undefined when it has none. */
	sheet(tab: number): number | undefined;
	/** Position of the link to the file of an `EXTERNSHEET` record of Excel 5.0. */
	external(index: number): number | undefined;
	/** A defined name by its position in Excel 5.0. */
	name(index: number): { link: number; name: number } | undefined;
	/** A name of another file or an add-in function. */
	externalName(link: number, name: number): { link: number; name: number } | undefined;
}

export interface OldFormulaOptions {
	/** The formula defines a name of this sheet. */
	inName?: boolean;
	/** First cell of a shared formula, whose references become those of this cell. */
	at?: readonly [row: number, col: number];
}

const range = (from: number, to: number): number[] => Array.from({ length: to - from + 1 }, (_, i) => from + i);
/** Worksheet functions of Excel 2, and those that Excel 3 and Excel 4 added. */
const FUNCTIONS: Readonly<Record<OldVersion, readonly number[]>> = {
	2: [
		...range(0, 52), ...range(56, 78), 82, 83, 86, 97, 98, 99, 100, 101, 102, 105, 109, ...range(111, 121), ...range(124, 131),
		...range(140, 144), 148, ...range(162, 165), 167, 168, 169, 183, 184, 189, 190, ...range(193, 199), 255,
	],
	3: [...range(204, 215), ...range(219, 222), ...range(227, 235), 244],
	4: [216, 247, 252, 261, ...range(269, 332)],
};
const KNOWN: Readonly<Record<OldVersion, ReadonlySet<number>>> = {
	2: new Set(FUNCTIONS[2]),
	3: new Set([...FUNCTIONS[2], ...FUNCTIONS[3]]),
	4: new Set([...FUNCTIONS[2], ...FUNCTIONS[3], ...FUNCTIONS[4]]),
};
/** Functions with a fixed number of arguments up to a version, which can have more later. */
const FIXED: Readonly<Record<number, readonly [count: number, until: OldVersion]>> = {
	14: [2, 3], 70: [1, 4], 101: [3, 4], 102: [3, 4], 144: [4, 2], 197: [1, 2], 220: [2, 4],
};
/** `LINEST`, `TREND`, `LOGEST` and `GROWTH` have two arguments in Excel 2. */
const STATISTICS = new Set([49, 50, 51, 52]);
const RELATIVE_ROW = 0x8000;
const RELATIVE_COLUMN = 0x4000;
/** Longest text and longest formula. */
const MAX_SHORT = 0xff;

/** Tokens and array constants for an older version, or undefined for a formula that it does not know. */
export function writeOldFormula(
	data: Uint8Array,
	size: number,
	version: OldVersion,
	target: OldTarget,
	{ inName = false, at }: OldFormulaOptions = {},
): OldFormula | undefined {
	if (size > data.length) return undefined;
	const r = new ByteReader(data.subarray(0, size));
	const extra = new ByteReader(data, size);
	const out = new ByteWriter();
	const tail = new ByteWriter();
	const short = version === 2;
	const zeros = (count: number): Uint8Array => new Uint8Array(count);
	const functionId = (id: number): void => void (version === 4 ? out.u16(id) : out.u8(id));
	const starts = new Map<number, number>();
	const jumps: { at: number; base: number; target: number; less: number }[] = [];
	const jump = (from: number, base: number, less = 0): void => {
		const value = r.u16();
		jumps.push({ at: out.length, base, target: (from < 0 ? r.pos : from) + value + less, less });
		if (short) out.u8(0);
		else out.u16(0);
	};
	const width = short ? 1 : 2;
	/** Position of a cell with its flags, in the form for the place that it is used at. */
	const cell = (row: number, col: number, offset: boolean): [number, number] => {
		if (!offset || !at) return [row, col];
		return [
			(row & 0xc000) | ((row & RELATIVE_ROW ? at[0] + row : row) & 0x3fff),
			(row & RELATIVE_COLUMN ? at[1] + col : col) & 0xff,
		];
	};
	const reference = (kind: number, area: boolean, deleted: boolean, offset: boolean): void => {
		const rows = area ? [r.u16(), r.u16()] : [r.u16()];
		const cells = rows.map((row) => cell(row, r.u8(), offset));
		// Distances instead of positions are for names.
		const relative = inName && rows.some((row) => row & (RELATIVE_ROW | RELATIVE_COLUMN));
		out.u8(kind | ((deleted ? 0x0a : relative ? 0x0c : 0x04) + (area ? 1 : 0)));
		for (const [row] of cells) out.u16(row);
		for (const [, col] of cells) out.u8(col);
	};
	const linked = (link: number, write: () => void): void => {
		if (!link) return write();
		out.u8(0x1a).bytes(zeros(short ? 4 : 6)).u16(link).bytes(zeros(width));
		write();
		out.u8(0x1b).bytes(zeros(short ? 3 : 4));
	};
	const named = (kind: number, found: { link: number; name: number }): void =>
		linked(found.link, () => void out.u8(0x03 | kind).u16(found.name).bytes(zeros(short ? 5 : 8)));
	while (r.remaining > 0) {
		starts.set(r.pos, out.length);
		const ptg = r.u8();
		const kind = ptg >= 0x20 ? ptg & 0x60 : 0;
		const base = kind ? (ptg & 0x1f) | 0x20 : ptg;
		if (base >= 0x03 && base <= 0x16) {
			out.u8(ptg);
			continue;
		}
		switch (base) {
			case 0x01:
			case 0x02:
				out.u8(ptg).u16(r.u16());
				if (short) out.u8(r.u16());
				else out.u16(r.u16());
				break;
			case 0x17: {
				const count = r.u8();
				out.u8(ptg).u8(count).bytes(r.bytes.subarray(r.pos, r.pos + count));
				r.skip(count);
				break;
			}
			case 0x19: {
				const flags = r.u8();
				if (flags === 0x02 || flags === 0x08) {
					out.u8(ptg).u8(flags);
					jump(-1, out.length + width, flags >>> 3);
				} else if (flags === 0x04) {
					const count = r.u16();
					const table = r.pos;
					if ((count + 1) * 2 > r.remaining) return undefined;
					out.u8(ptg).u8(flags);
					if (short) out.u8(count);
					else out.u16(count);
					const own = out.length;
					for (let i = 0; i <= count; i++) jump(table, own);
				} else if (flags === 0x40 || flags === 0x41) {
					const [type, count] = [r.u8(), r.u8()];
					// Only Excel 4 keeps all the spaces of a formula.
					if (version === 4) out.u8(ptg).u8(flags).u8(type).u8(count);
					else if (flags === 0x41) out.u8(ptg).u8(0x01).bytes(zeros(width));
				} else if ([0x01, 0x10, 0x20].includes(flags)) {
					r.skip(2);
					out.u8(ptg).u8(flags).bytes(zeros(width));
				} else if (flags === 0) r.skip(2);
				else return undefined;
				break;
			}
			case 0x1c:
			case 0x1d:
				out.u8(ptg).u8(r.u8());
				break;
			case 0x1e:
				out.u8(ptg).u16(r.u16());
				break;
			case 0x1f:
				out.u8(ptg).bytes(r.bytes.subarray(r.pos, r.pos + 8));
				r.skip(8);
				break;
			case 0x20: {
				r.skip(7);
				out.u8(ptg).bytes(zeros(short ? 6 : 7));
				const from = extra.pos;
				const cells = (extra.u8() || 256) * extra.u16();
				if (!cells || cells > extra.remaining) return undefined;
				for (let i = 0; i < cells && extra.remaining >= 0; i++) extra.skip(extra.u8() === 0x02 ? extra.u8() : 8);
				if (extra.remaining < 0) return undefined;
				tail.bytes(extra.bytes.subarray(from, extra.pos));
				break;
			}
			case 0x21:
			case 0x22: {
				const given = base === 0x22 ? r.u8() : undefined;
				const id = r.u16();
				if (!KNOWN[version].has(id) || (given ?? 0) & 0x80) return undefined;
				const fixed = FIXED[id];
				if (fixed && version <= fixed[1]) {
					if ((given ?? fixed[0]) !== fixed[0]) return undefined;
					// Excel 16 only reads `FIXED` with its number of arguments.
					if (id === 14) out.u8(0x02 | kind).u8(2);
					else out.u8(0x01 | kind);
				} else if (given === undefined) {
					if (XLS_FUNCTIONS.get(id)?.argc === -1) return undefined;
					out.u8(ptg);
				} else {
					if (short && given > 2 && STATISTICS.has(id)) return undefined;
					out.u8(ptg).u8(given);
				}
				functionId(id);
				break;
			}
			case 0x23: {
				const found = target.name(r.u16());
				r.skip(12);
				if (!found) return undefined;
				named(kind, found);
				break;
			}
			case 0x39: {
				const link = r.i16();
				r.skip(8);
				const index = r.u16();
				r.skip(12);
				const found = link < 0 ? target.name(index) : target.externalName(link, index);
				if (!found) return undefined;
				named(kind, found);
				break;
			}
			case 0x24:
			case 0x25:
			case 0x2a:
			case 0x2b:
			case 0x2c:
			case 0x2d:
				reference(kind, (base & 1) === 1, base === 0x2a || base === 0x2b, base >= 0x2c);
				break;
			case 0x3a:
			case 0x3b:
			case 0x3c:
			case 0x3d: {
				const area = (base & 1) === 1;
				const index = r.i16();
				r.skip(8);
				const [first, last] = [r.u16(), r.u16()];
				const deleted = base >= 0x3c || (index < 0 && first === 0xffff);
				const link = deleted ? 0 : index > 0 ? target.external(index) : first === last ? target.sheet(first) : undefined;
				if (link === undefined) return undefined;
				linked(link, () => reference(kind, area, deleted, false));
				break;
			}
			case 0x26:
			case 0x27:
			case 0x28: {
				out.u8(ptg).bytes(r.bytes.subarray(r.pos, r.pos + (short ? 3 : 4)));
				r.skip(4);
				jump(-1, out.length + width);
				if (base === 0x26) {
					const count = extra.u16();
					if (count * 6 > extra.remaining) return undefined;
					tail.u16(count).bytes(extra.bytes.subarray(extra.pos, extra.pos + count * 6));
					extra.skip(count * 6);
				}
				break;
			}
			case 0x29:
			case 0x2e:
			case 0x2f:
				out.u8(ptg);
				jump(-1, out.length + width);
				break;
			default:
				return undefined;
		}
		if (r.remaining < 0) return undefined;
	}
	starts.set(r.pos, out.length);
	if (short && out.length > MAX_SHORT) return undefined;
	const tokens = out.done();
	for (const { at: place, base, target: wanted, less } of jumps) {
		const end = starts.get(wanted);
		if (end === undefined || end < base + less) return undefined;
		const value = end - base - less;
		if (short && value > MAX_SHORT) return undefined;
		tokens[place] = value & 0xff;
		if (!short) tokens[place + 1] = value >>> 8;
	}
	return { tokens, extra: tail.done() };
}
