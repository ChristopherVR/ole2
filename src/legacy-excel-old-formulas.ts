/**
 * Formula tokens of Excel 2, 3 and 4 in the layout of Excel 5.0. The tokens themselves
 * are the same; their unused bytes, function numbers and distances have other sizes.
 *
 * A reference to another sheet or file is an ordinary reference between two marks here, or
 * a hidden name whose text starts with the character 1. Both become the 3-D tokens of
 * Excel 5.0. References in names belong to the sheet of the name.
 *
 * @module legacy-excel-old-formulas
 */
import type { OldVersion } from './legacy-excel-old-records.js';
import { ByteWriter } from './legacy-excel-stream-model.js';
import { XLS_FUNCTIONS } from './legacy-excel-workbook-functions.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

/** Tokens and the data of array constants behind them. */
export interface OldFormula {
	tokens: Uint8Array;
	extra: Uint8Array;
}

/** What an `EXTERNSHEET` record names. */
export type OldLink =
	| { kind: 'tab'; tab: number }
	| { kind: 'missing' }
	/** A file, the add-in functions, or another program. */
	| { kind: 'external' | 'addin' | 'other' };

export interface OldName {
	/** Position in the converted list from 1, for a name that is kept. */
	index?: number;
	/** A hidden name that only stands for a reference to another sheet. */
	reference?: Uint8Array;
}

/** Links and names that the formulas of one sheet refer to by position. */
export interface OldScope {
	tab: number;
	links: { link: OldLink; names: OldName[] }[];
	names: OldName[];
	/** Where the links of the sheet start in the list that names use. */
	offset?: number;
}

/**
 * Functions that got more arguments in a later version and are stored with their number of
 * arguments since then. Excel 16 reads the same ones, except for `FIXED`.
 */
const GREW: Readonly<Record<number, number>> = {
	14: 2, 70: 1, 101: 3, 102: 3, 144: 4, 197: 1, 220: 2,
	// `HALT`, `WINDOWS`, `DOCUMENTS`, `RESULT`, `GET.NAME`, `REGISTER` and those of menus and bars.
	54: 0, 91: 0, 93: 0, 96: 1, 107: 1, 149: 3, 151: 0, 152: 2, 153: 3, 154: 4, 155: 4, 156: 4, 158: 2, 159: 3, 182: 0, 237: 0,
};
/** A jump that leads nowhere: the writer refuses such a formula. */
const NOWHERE = 0xffff;
const RELATIVE = 0xc000;

/** Tokens in the layout of Excel 5.0, or undefined when they cannot be converted. */
export function convertOldFormula(
	data: Uint8Array,
	size: number,
	version: OldVersion,
	scope: OldScope,
	inName = false,
	/** The reference of a hidden name, with the link that is open where the name is used. */
	inner?: { link: OldScope['links'][number] | undefined; index: number; offset: number },
): OldFormula | undefined {
	if (size > data.length) return undefined;
	const r = new ByteReader(data.subarray(0, size));
	const extra = new ByteReader(data, size);
	const out = new ByteWriter();
	const tail = new ByteWriter();
	/** Sizes and distances are bytes in Excel 2. */
	const short = version === 2;
	const width = short ? 1 : 2;
	const number = (): number => (short ? r.u8() : r.u16());
	const functionId = (): number => (version === 4 ? r.u16() : r.u8());
	const starts = new Map<number, number>();
	const jumps: { at: number; from: number; target: number; less: number }[] = [];
	const jump = (from: number, base: number, less = 0): void => {
		const value = number();
		jumps.push({ at: out.length, from: base, target: (from < 0 ? r.pos : from) + value + less, less });
		out.u16(NOWHERE);
	};
	/** Definitions of names use one list of links for all sheets. */
	const offset = inName && !inner ? (scope.offset ?? 0) : (inner?.offset ?? 0);
	let link = inner?.link;
	let index = inner?.index ?? 0;
	while (r.remaining > 0) {
		starts.set(r.pos, out.length);
		const ptg = r.u8();
		const base = ptg >= 0x40 && ptg < 0x80 ? (ptg & 0x1f) | 0x20 : ptg;
		const kind = ptg >= 0x20 ? ptg & 0x60 : 0;
		if (base >= 0x03 && base <= 0x16) {
			out.u8(ptg);
			continue;
		}
		switch (base) {
			case 0x01:
			case 0x02:
				out.u8(ptg).u16(r.u16()).u16(number());
				break;
			case 0x17: {
				const count = r.u8();
				out.u8(ptg).u8(count).bytes(r.bytes.subarray(r.pos, r.pos + count));
				r.skip(count);
				break;
			}
			case 0x19: {
				const flags = r.u8();
				if (flags === 0x02) {
					out.u8(ptg).u8(flags);
					jump(-1, out.length + 2);
				} else if (flags === 0x08 || (flags === 0 && r.bytes.subarray(r.pos, r.pos + width).some(Boolean))) {
					// Excel 2 also keeps jumps without the mark of one.
					// A jump to the end of a function counts one byte less.
					out.u8(ptg).u8(0x08);
					jump(-1, out.length + 2, 1);
				} else if (flags === 0x04) {
					const count = number();
					const table = r.pos;
					if ((count + 1) * width > r.remaining) return undefined;
					out.u8(ptg).u8(flags).u16(count);
					const own = out.length;
					for (let i = 0; i <= count; i++) jump(table, own);
				} else if (flags === 0x40 || flags === 0x41) {
					if (short) return undefined;
					// Excel 3 has spaces only behind the equality sign, which is type 6 later.
					if (version === 3) out.u8(ptg).u8(flags).u8(6).u8(Math.min(255, r.u16()));
					else out.u8(ptg).u8(flags).u16(r.u16());
				} else if ([0x01, 0x10, 0x20].includes(flags)) {
					out.u8(ptg).u8(flags).u16(0);
					r.skip(width);
				}
				// A token without a type says nothing.
				else if (flags === 0) r.skip(width);
				else return undefined;
				break;
			}
			case 0x1a:
				r.skip(short ? 4 : 6);
				index = r.i16();
				r.skip(width);
				link = scope.links[index - 1];
				if (!link) return undefined;
				break;
			case 0x1b:
				r.skip(short ? 3 : 4);
				link = undefined;
				break;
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
			case 0x20:
				r.skip(short ? 6 : 7);
				out.u8(ptg).bytes(new Uint8Array(7));
				if (!arrayConstant(extra, tail)) return undefined;
				break;
			case 0x21: {
				const id = functionId();
				const count = GREW[id];
				if (count !== undefined) out.u8(0x02 | kind).u8(count).u16(id);
				else if (XLS_FUNCTIONS.get(id)?.argc === -1) return undefined;
				else out.u8(ptg).u16(id);
				break;
			}
			case 0x22:
				out.u8(ptg).u8(r.u8()).u16(functionId());
				break;
			case 0x38: {
				// A macro command; Excel 4 marks it in the number of the function.
				if (version === 4) return undefined;
				const count = r.u8();
				out.u8(0x02 | kind).u8(count).u16(0x8000 | r.u8());
				break;
			}
			case 0x23: {
				const name = (link ?? scope).names[r.u16() - 1];
				r.skip(short ? 5 : 8);
				if (!name) return undefined;
				if (name.reference) {
					if (inner) return undefined;
					const { tokens } = convertOldFormula(name.reference, name.reference.length, version, scope, true, { link, index, offset }) ?? {};
					// It has to be one reference that does not depend on the cell.
					if (!tokens || ![18, 21].includes(tokens.length) || (tokens[0]! & 0x1f) < 0x1a) return undefined;
					const row = (at: number): number => tokens[at]! | (tokens[at + 1]! << 8);
					if (!inName && (row(15) & RELATIVE || (tokens.length === 21 && row(17) & RELATIVE))) return undefined;
					out.u8((tokens[0]! & 0x1f) | kind).bytes(tokens.subarray(1));
				} else if (!link) {
					if (name.index === undefined) return undefined;
					out.u8(ptg).u16(name.index).bytes(new Uint8Array(12));
				} else {
					const own = link.link.kind === 'tab';
					if (link.link.kind === 'missing' || (own && name.index === undefined)) return undefined;
					const position = own ? name.index! : link.names.indexOf(name) + 1;
					out.u8(0x19 | kind).u16(own ? -index : index + offset).bytes(new Uint8Array(8)).u16(position).bytes(new Uint8Array(12));
				}
				break;
			}
			case 0x24:
			case 0x2a:
			case 0x2c:
			case 0x25:
			case 0x2b:
			case 0x2d: {
				const area = (base & 1) === 1;
				const cells = r.bytes.subarray(r.pos, r.pos + (area ? 6 : 3));
				r.skip(area ? 6 : 3);
				if (!link && !inName) {
					out.u8(ptg).bytes(cells);
					break;
				}
				const target: OldLink = link?.link ?? { kind: 'tab', tab: scope.tab };
				if (target.kind === 'addin' || target.kind === 'other') return undefined;
				const deleted = target.kind === 'missing' || base === 0x2a || base === 0x2b;
				const tab = target.kind === 'tab' ? target.tab : target.kind === 'missing' ? 0xffff : 0;
				out.u8((area ? 0x3b : 0x3a) + (deleted ? 2 : 0) - 0x20 + (kind || 0x20));
				out.u16(target.kind === 'external' ? index + offset : -(index || 1)).bytes(new Uint8Array(8)).u16(tab).u16(tab).bytes(cells);
				break;
			}
			case 0x26:
			case 0x27:
			case 0x28: {
				out.u8(ptg).bytes(r.bytes.subarray(r.pos, r.pos + (short ? 3 : 4)));
				if (short) out.u8(0);
				r.skip(short ? 3 : 4);
				jump(-1, out.length + 2);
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
				jump(-1, out.length + 2);
				break;
			default:
				return undefined;
		}
		if (r.remaining < 0) return undefined;
	}
	starts.set(r.pos, out.length);
	for (const { at, from, target, less } of jumps) {
		const end = starts.get(target);
		if (end !== undefined && end >= from + less) out.patch16(at, end - from - less);
	}
	return { tokens: out.done(), extra: tail.done() };
}

/** The values of an array constant have the same layout up to Excel 5.0. */
function arrayConstant(extra: ByteReader, tail: ByteWriter): boolean {
	const from = extra.pos;
	const cells = (extra.u8() || 256) * extra.u16();
	if (cells === 0 || cells > extra.remaining) return false;
	for (let i = 0; i < cells; i++) {
		const type = extra.u8();
		extra.skip(type === 0x02 ? extra.u8() : 8);
		if (extra.remaining < 0) return false;
	}
	tail.bytes(extra.bytes.subarray(from, extra.pos));
	return true;
}
