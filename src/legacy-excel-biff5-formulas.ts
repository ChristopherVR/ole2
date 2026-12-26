/**
 * Formula tokens of BIFF8 in the form of Excel 5.0/95. A sheet of that version
 * lists the sheets, workbooks and add-in functions its own formulas use, so the
 * lists are filled while formulas are converted.
 *
 * @module legacy-excel-biff5-formulas
 */
import type { Biff5TextEncoder } from './legacy-excel-biff5-text.js';
import { ptgTokens } from './legacy-excel-ptg-rewrite.js';
import { boundSheetName } from './legacy-excel-reference-tables.js';
import { ByteWriter, joinRecord, rec, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

/** Rows of a sheet in this version. */
export const BIFF5_ROWS = 0x4000;
/** Last function of Excel 95; later ones have no number there. */
const LAST_FUNCTION = 357;
const FUTURE = /^_xlfn\./i;
const WORKBOOK_LEVEL = 0xfffe;
const DELETED = 0xffff;
const ADD_IN = 0x3a;

interface Book {
	kind: 'own' | 'addin' | 'external' | 'object' | 'other';
	path: string;
	sheets: string[];
	/** `EXTERNNAME` payloads. */
	names: Uint8Array[];
	/** Cached cells by sheet: `CRN` payloads. */
	cells: Map<number, Uint8Array[]>;
}

/** The sheet references and names of a BIFF8 workbook. */
export class Biff8Links {
	readonly sheets: string[];
	readonly books: Book[] = [];
	readonly xtis: { book: number; first: number; last: number }[] = [];
	/** Names in the order formulas count them. */
	readonly names: string[] = [];

	constructor(globals: readonly XlsRec[]) {
		this.sheets = globals.filter(({ op }) => op === 0x0085).map(boundSheetName);
		let sheet = 0;
		globals.forEach(({ op }, at) => {
			const book = this.books.at(-1);
			if (![0x01ae, 0x0023, 0x0059, 0x005a, 0x0017, 0x0018].includes(op)) return;
			const data = joinRecord(globals, at);
			const r = new ByteReader(data);
			if (op === 0x01ae) this.books.push(readBook(data));
			else if (op === 0x0023) book?.names.push(data);
			else if (op === 0x0059) {
				r.skip(2);
				sheet = r.u16();
			} else if (op === 0x005a) book?.cells.set(sheet, [...(book.cells.get(sheet) ?? []), data]);
			else if (op === 0x0017) {
				for (let left = r.u16(); left > 0 && r.remaining >= 6; left--) this.xtis.push({ book: r.u16(), first: r.u16(), last: r.u16() });
			} else {
				const wide = data[14]! & 1;
				let name = '';
				for (let i = 0; i < data[3]!; i++) name += String.fromCharCode(wide ? viewOf(data).getUint16(15 + i * 2, true) : data[15 + i]!);
				this.names.push(name);
			}
		});
	}
}

function readBook(data: Uint8Array): Book {
	const out: Book = { kind: 'other', path: '', sheets: [], names: [], cells: new Map() };
	const r = new ByteReader(data);
	const count = r.u16();
	if (data.length === 4) {
		const marker = r.u16();
		return { ...out, kind: marker === 0x0401 ? 'own' : marker === 0x3a01 ? 'addin' : 'other' };
	}
	out.path = r.xlString();
	for (let i = 0; i < count && r.remaining > 2; i++) out.sheets.push(r.xlString());
	const kind = out.path.charCodeAt(0) > 8 && out.path.includes('\u0003') ? 'object' : count > 0 ? 'external' : 'other';
	return { ...out, kind };
}

/** Name of a sheet of another workbook: the file name in brackets, then the sheet. */
function externalName(path: string, sheet: string): string {
	const file = path.search(/[^\u0001-\u0008\\/]*$/);
	return `${path.slice(0, file)}[${path.slice(file)}]${sheet}`;
}

/** The `EXTERNSHEET` list of the globals or one sheet. */
export class Biff5Links {
	readonly #entries: { key: string; text: Uint8Array; names: { key: string; data: Uint8Array }[]; cells: Uint8Array[] }[] = [];

	/** `tab` is the zero-based position of the sheet, or -1 for the globals. */
	constructor(
		readonly source: Biff8Links,
		readonly text: Biff5TextEncoder,
		private readonly tab: number,
	) {}

	#add(key: string, text: () => Uint8Array): number {
		const found = this.#entries.findIndex((entry) => entry.key === key);
		return (found < 0 ? this.#entries.push({ key, text: text(), names: [], cells: [] }) : found + 1);
	}

	/** One-based entry of a sheet of this workbook. */
	sheet(tab: number): number {
		if (tab === this.tab) return this.#add('own', () => Uint8Array.of(1, 2));
		const name = this.text.encode(this.source.sheets[tab] ?? '', 31);
		return this.#add(`sheet ${tab}`, () => Uint8Array.of(name.length, 3, ...name));
	}

	/** Entry that stands for the workbook itself. */
	workbook(): number {
		return this.#add('workbook', () => Uint8Array.of(1, 4));
	}

	/** Entry of another workbook, or of one of its sheets. */
	book(at: number, sheet?: number): number | undefined {
		const book = this.source.books[at];
		if (!book) return undefined;
		const name = book.kind === 'addin' ? undefined : this.text.encode(sheet === undefined ? book.path : externalName(book.path, book.sheets[sheet] ?? ''));
		if (name && name.length > 0xff) return undefined;
		const index = this.#add(`book ${at} ${sheet ?? ''}`, () => (name ? Uint8Array.of(name.length, ...name) : Uint8Array.of(1, ADD_IN)));
		if (sheet !== undefined && !this.#entries[index - 1]!.cells.length)
			this.#entries[index - 1]!.cells = (book.cells.get(sheet) ?? []).flatMap((data) => cachedCells(data, this.text) ?? []);
		return index;
	}

	/** Entry and one-based position of a name of another workbook, an add-in function or a linked file. */
	name(at: number, index: number): [entry: number, name: number] | undefined {
		const book = this.source.books[at];
		const data = book?.names[index - 1];
		if (!book || !data || data.length < 8 || book.kind === 'other') return undefined;
		const entry = this.book(at);
		if (entry === undefined) return undefined;
		const own = this.#entries[entry - 1]!;
		const found = own.names.findIndex(({ key }) => key === String(index));
		if (found >= 0) return [entry, found + 1];
		const converted = book.kind === 'object' ? this.#objectName(data) : this.#name(at, data);
		return converted && [entry, own.names.push({ key: String(index), data: converted })];
	}

	#objectName(data: Uint8Array): Uint8Array {
		const text = this.text.encode(shortText(data, 6).text, 255);
		return Uint8Array.of(...data.subarray(0, 6), text.length, ...text);
	}

	#name(at: number, data: Uint8Array): Uint8Array {
		const r = new ByteReader(data);
		const [flags, sheet] = [r.u16(), r.u16()];
		const { text, end } = shortText(data, 6);
		const name = this.text.encode(text, 255);
		const local = sheet > 0 ? (this.book(at, sheet - 1) ?? 0) : 0;
		const out = new ByteWriter().u16(flags).u16(local).u16(0).u8(name.length).bytes(name);
		const body = new ByteReader(data, end);
		const size = body.remaining >= 2 ? body.u16() : 0;
		const token = size && body.remaining >= size ? body.u8() : 0;
		if ((token === 0x3a && size === 9) || (token === 0x3b && size === 13)) {
			const [first, last] = [body.u16(), body.u16()];
			const entry = first === last && first < this.source.books[at]!.sheets.length ? this.book(at, first) : undefined;
			const target = new ByteWriter();
			const fits = token === 0x3a ? cellFields(target, body.u16(), body.u16(), false) : areaFields(target, body.u16(), body.u16(), body.u16(), body.u16(), false);
			if (entry !== undefined && fits) {
				const tokens = sheetToken(new ByteWriter().u8(token), entry, 0, 1).bytes(target.done()).done();
				return out.u16(tokens.length).bytes(tokens).done();
			}
		}
		return out.u16(2).u8(0x1c).u8(0x17).done();
	}

	records(): XlsRec[] {
		if (!this.#entries.length) return [];
		return [
			rec(0x0016, new ByteWriter().u16(this.#entries.length).done()),
			...this.#entries.flatMap(({ text, names, cells }) => [
				rec(0x0017, text),
				...names.map(({ data }) => rec(0x0023, data)),
				...(cells.length ? [rec(0x0059, new ByteWriter().u16(cells.length).done())] : []),
				...cells.map((data) => rec(0x005a, data)),
			]),
		];
	}
}

/** `ShortXLUnicodeString` at a position. */
function shortText(data: Uint8Array, at: number): { text: string; end: number } {
	const count = data[at] ?? 0;
	const wide = (data[at + 1] ?? 0) & 1;
	const end = at + 2 + count * (wide ? 2 : 1);
	const bytes = data.subarray(at + 2, end);
	let text = '';
	for (let i = 0; i < count; i++) text += String.fromCharCode(wide ? (bytes[i * 2] ?? 0) | ((bytes[i * 2 + 1] ?? 0) << 8) : (bytes[i] ?? 0));
	return { text, end };
}

/** A row of cached values of another workbook; undefined below the last row or when it is damaged. */
function cachedCells(data: Uint8Array, text: Biff5TextEncoder): Uint8Array | undefined {
	const r = new ByteReader(data);
	const [last, first, row] = [r.u8(), r.u8(), r.u16()];
	if (row >= BIFF5_ROWS || last < first) return undefined;
	const out = new ByteWriter().u8(last).u8(first).u16(row);
	for (let col = first; col <= last; col++) {
		const type = r.u8();
		out.u8(type);
		if (type === 0x02) {
			const value = text.encode(r.xlString(), 255);
			out.u8(value.length).bytes(value);
		} else {
			out.bytes(data.subarray(r.pos, r.pos + 8));
			r.skip(8);
		}
		if (r.remaining < 0) return undefined;
	}
	return out.done();
}

const sheetToken = (out: ByteWriter, ixals: number, first: number, last: number): ByteWriter =>
	out.u16(ixals & 0xffff).u16(0).u16(0).u16(0).u16(1).u16(first).u16(last);

/** Row with relative flags and a byte column; false when the row does not exist in this version. */
function cellFields(out: ByteWriter, row: number, col: number, offset: boolean): boolean {
	const field = rowField(row, col, offset);
	out.u16(field ?? 0).u8(col & 0xff);
	return field !== undefined;
}

function areaFields(out: ByteWriter, first: number, last: number, left: number, right: number, offset: boolean): boolean {
	// A whole column ends at the last row of either version.
	const whole = !offset && first === 0 && last === 0xffff;
	const top = rowField(first, left, offset);
	const bottom = whole ? (BIFF5_ROWS - 1) | (right & 0xc000) : rowField(last, right, offset);
	out.u16(top ?? 0).u16(bottom ?? 0).u8(left & 0xff).u8(right & 0xff);
	return top !== undefined && bottom !== undefined;
}

function rowField(row: number, col: number, offset: boolean): number | undefined {
	const relative = offset && (col & 0x8000) !== 0;
	const signed = relative && row & 0x8000 ? row - 0x10000 : row;
	if (relative ? signed < -0x2000 || signed >= 0x2000 : row >= BIFF5_ROWS) return undefined;
	return (signed & 0x3fff) | (col & 0xc000);
}

/** Tokens that stay as they are: the numbers of bytes after the token. */
const COPIED: Readonly<Record<number, number>> = {
	0x01: 4, 0x02: 4, 0x1c: 1, 0x1d: 1, 0x1e: 2, 0x1f: 8, 0x20: 7, 0x21: 2, 0x22: 3,
	0x26: 6, 0x27: 6, 0x28: 6, 0x29: 2, 0x2e: 2, 0x2f: 2,
};
const MEMORY = new Set([0x26, 0x27, 0x28, 0x29, 0x2e, 0x2f]);

/** What a formula that this version cannot hold becomes in Excel: `#N/A`, with its last result kept. */
export const UNAVAILABLE = Uint8Array.of(0x1c, 0x2a);

export interface Biff5Formula {
	/** Tokens, then the data of array constants. */
	bytes: Uint8Array;
	size: number;
	/** References to rows below the last one, which became `#REF!`. */
	cut: number;
}

/**
 * Tokens and their extra data in BIFF5 form; undefined when a function or reference has none.
 * With `clamp`, areas end at the last row instead of becoming `#REF!`.
 */
export function biff5Formula(data: Uint8Array, size: number, links: Biff5Links, clamp = false): Biff5Formula | undefined {
	if (size > data.length) return undefined;
	const { source, text } = links;
	let tokens;
	try {
		tokens = ptgTokens(data.subarray(0, size));
	} catch (error) {
		if (error instanceof XlsRefusal || (error instanceof Error && error.name === 'EditError')) return undefined;
		throw error;
	}
	const out = new ByteWriter();
	const tail = new ByteWriter();
	const extra = new ByteReader(data, size);
	const starts = new Map<number, number>();
	const distances: { at: number; from: number; target: number; short: number }[] = [];
	const distance = (value: number, from: number, back = 0, short = 0): void => {
		distances.push({ at: out.length, from: out.length + 2 - back, target: from + value + short, short });
		out.u16(value);
	};
	let cut = 0;
	for (const { at, ptg, base, size: length } of tokens) {
		starts.set(at, out.length);
		const r = new ByteReader(data.subarray(0, at + length), at + 1);
		const copy = COPIED[base];
		if (copy !== undefined) {
			if (base === 0x21 || base === 0x22) {
				const index = viewOf(data).getUint16(at + (base === 0x21 ? 1 : 2), true) & 0x7fff;
				if (index > LAST_FUNCTION && index !== 0xff) return undefined;
			}
			const covers = MEMORY.has(base) ? 2 : 0;
			out.u8(ptg).bytes(data.subarray(at + 1, at + 1 + copy - covers));
			if (covers) distance(viewOf(data).getUint16(at + 1 + copy - 2, true), at + 1 + copy);
			if (base === 0x20 && !arrayData(extra, tail, text)) return undefined;
			if (base === 0x26) {
				const count = extra.u16();
				if (count * 8 > extra.remaining) return undefined;
				tail.u16(count);
				for (let i = 0; i < count; i++) {
					const area = [extra.u16(), extra.u16(), extra.u16(), extra.u16()] as const;
					if (area[1] >= BIFF5_ROWS && !(area[0] === 0 && area[1] === 0xffff)) return undefined;
					tail.u16(area[0]).u16(Math.min(area[1], BIFF5_ROWS - 1)).u8(area[2]).u8(area[3]);
				}
			}
			continue;
		}
		if (base >= 0x03 && base <= 0x16) {
			out.u8(ptg);
			continue;
		}
		/** A reference to cells; without them it is an error of the same kind. */
		const reference = (head: ByteWriter, area: boolean, offset: boolean, error: number): void => {
			const body = new ByteWriter();
			let fits;
			if (area) {
				const [first, last] = [r.u16(), r.u16()];
				fits = areaFields(body, first, clamp && !offset && first < BIFF5_ROWS ? Math.min(last, BIFF5_ROWS - 1) : last, r.u16(), r.u16(), offset);
			} else fits = cellFields(body, r.u16(), r.u16(), offset);
			if (!fits) cut++;
			out.u8(fits ? ptg : ptg + error).bytes(head.done()).bytes(fits ? body.done() : new Uint8Array(body.length));
		};
		switch (base) {
			case 0x17: {
				const value = text.encode(shortText(data, at + 1).text, 255);
				out.u8(ptg).u8(value.length).bytes(value);
				break;
			}
			case 0x19: {
				const flags = r.u8();
				const value = r.u16();
				out.u8(ptg).u8(flags);
				if (flags & 0x04) {
					out.u16(value);
					const table = r.pos;
					for (let i = 0; i <= value; i++) distance(r.u16(), table, 2 + i * 2);
				} else if (flags & 0x02) distance(value, r.pos);
				else if (flags & 0x08) distance(value, r.pos, 0, 1);
				else out.u16(value);
				break;
			}
			case 0x23: {
				const index = r.u16();
				if (FUTURE.test(source.names[index - 1] ?? '')) return undefined;
				out.u8(ptg).u16(index).bytes(new Uint8Array(12));
				break;
			}
			case 0x24:
			case 0x2c:
				reference(new ByteWriter(), false, base === 0x2c, base === 0x2c ? -2 : 6);
				break;
			case 0x25:
			case 0x2d:
				reference(new ByteWriter(), true, base === 0x2d, base === 0x2d ? -2 : 6);
				break;
			case 0x2a:
				out.u8(ptg).bytes(new Uint8Array(3));
				break;
			case 0x2b:
				out.u8(ptg).bytes(new Uint8Array(6));
				break;
			case 0x39: {
				const xti = source.xtis[r.u16()];
				const index = r.u16();
				const own = xti && source.books[xti.book]?.kind === 'own';
				if (!xti || (own && FUTURE.test(source.names[index - 1] ?? ''))) return undefined;
				const found = own ? ([-links.workbook(), index] as const) : links.name(xti.book, index);
				if (!found) return undefined;
				out.u8(ptg).u16(found[0] & 0xffff).u16(0).u16(0).u16(0).u16(1).u16(found[1]).bytes(new Uint8Array(12));
				break;
			}
			case 0x3a:
			case 0x3b:
			case 0x3c:
			case 0x3d: {
				const xti = source.xtis[r.u16()];
				if (!xti) return undefined;
				const head = new ByteWriter();
				if (source.books[xti.book]?.kind === 'own') {
					const gone = xti.first === DELETED || xti.first === WORKBOOK_LEVEL || xti.first >= source.sheets.length;
					if (gone) sheetToken(head, -links.workbook(), DELETED, DELETED);
					else {
						const entry = links.sheet(xti.first);
						if (xti.last !== xti.first) links.sheet(xti.last);
						sheetToken(head, -entry, xti.first, xti.last);
					}
				} else {
					const entry = xti.first === xti.last && xti.first < WORKBOOK_LEVEL ? links.book(xti.book, xti.first) : undefined;
					if (entry === undefined) return undefined;
					sheetToken(head, entry, 0, 1);
				}
				if (base >= 0x3c) out.u8(ptg).bytes(head.done()).bytes(new Uint8Array(base === 0x3c ? 3 : 6));
				else reference(head, base === 0x3b, false, 2);
				break;
			}
			default:
				return undefined;
		}
		if (r.remaining < 0) return undefined;
	}
	starts.set(size, out.length);
	const bytes = out.done();
	for (const { at, from, target, short } of distances) {
		const end = starts.get(target);
		if (end === undefined || end < from + short) return undefined;
		viewOf(bytes).setUint16(at, end - from - short, true);
	}
	return { bytes: new ByteWriter().bytes(bytes).bytes(tail.done()).done(), size: bytes.length, cut };
}

/** An array constant: its size as counts, texts with a byte length. */
function arrayData(extra: ByteReader, tail: ByteWriter, text: Biff5TextEncoder): boolean {
	const cols = extra.u8() + 1;
	const rows = extra.u16() + 1;
	if (cols * rows > extra.remaining) return false;
	tail.u8(cols & 0xff).u16(rows);
	for (let i = 0; i < cols * rows; i++) {
		const type = extra.u8();
		tail.u8(type);
		if (type === 0x02) {
			const value = text.encode(extra.xlString(), 255);
			tail.u8(value.length).bytes(value);
		} else {
			tail.bytes(extra.bytes.subarray(extra.pos, extra.pos + 8));
			extra.skip(8);
		}
		if (extra.remaining < 0) return false;
	}
	return true;
}
