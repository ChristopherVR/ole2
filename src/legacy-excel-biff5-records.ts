/**
 * Reads Excel 5.0/95 (BIFF5/7) workbooks by rewriting their records in BIFF8
 * form, so that one reader handles both versions. Only layouts that differ are
 * converted: code page strings, `FONT`, `FORMAT`, `XF`, `STYLE`, `BOUNDSHEET`, `NAME`,
 * `DIMENSIONS`, `NOTE`, `OBJ`, text cells, and the tokens of formulas.
 *
 * BIFF5 formulas name other sheets by position, or through the `EXTERNSHEET`
 * list of their own sheet. These become entries of one workbook-wide BIFF8
 * `SUPBOOK`/`EXTERNSHEET` table.
 *
 * @module legacy-excel-biff5-records
 */
import { convertChartRecord, type Biff5ChartContext } from './legacy-excel-biff5-charts.js';
import { XlsRefusal } from './legacy-excel-stream-model.js';
import { DEFAULT_XLS_PALETTE, parsePalette } from './legacy-excel-workbook-styles.js';
import { ByteWriter } from './legacy-excel-stream-model.js';
import { ByteReader, joinedData, type XlsRecord } from './legacy-excel-workbook-records.js';

const BOF = 0x0809;
const EOF = 0x000a;
/** Relative flags: bit 15 row, bit 14 column. BIFF5 keeps them with the row, BIFF8 with the column. */
const COLUMN_FLAGS = 0xc000;
const MAX_LINKS = 0xffff;
/** Longest `NOTE` text gathered from continuation records. */
const MAX_NOTE = 32767;
/** Between the class and the path of a file that an object shows. */
const OBJECT_LINK = '\u0003';

const CODE_PAGES: Readonly<Record<number, string>> = {
	866: 'ibm866',
	874: 'windows-874',
	932: 'shift_jis',
	936: 'gbk',
	949: 'euc-kr',
	950: 'big5',
	10000: 'macintosh',
	10007: 'x-mac-cyrillic',
	0x8000: 'macintosh',
	0x8001: 'windows-1252',
};

export function biff5TextDecoder(codePage: number): TextDecoder {
	const label =
		CODE_PAGES[codePage] ??
		(codePage >= 1250 && codePage <= 1258 ? `windows-${codePage}` : 'windows-1252');
	try {
		return new TextDecoder(label);
	} catch {
		return new TextDecoder('windows-1252');
	}
}

/** Decoder for the texts of a BIFF5/7 workbook. */
export function biff5Decoder(records: readonly XlsRecord[]): TextDecoder {
	const page = records.find((record) => record.opcode === 0x0042);
	return biff5TextDecoder(page ? new ByteReader(page.data).u16() : 1252);
}

type Link =
	| { kind: 'own' }
	| { kind: 'sheet'; name: string }
	| { kind: 'addin' }
	/** `names` are its `EXTERNNAME` records. */
	| { kind: 'external'; path: string; sheet: string; cache: Uint8Array[]; names: Uint8Array[] }
	/** A file that an object shows; `items` are its `EXTERNNAME` records. */
	| { kind: 'object'; path: string; items: Uint8Array[] };

/** `EXTERNSHEET` entries of one substream, with the add-in names that follow them. */
interface Links {
	entries: Link[];
	names: Map<number, string[]>;
}

/** Whether a workbook stream starts with a BIFF5/7 `BOF`. */
export function isBiff5(records: readonly XlsRecord[]): boolean {
	const first = records[0];
	return first?.opcode === BOF && new ByteReader(first.data).u16() === 0x0500;
}

/**
 * The records of a BIFF5/7 stream in BIFF8 form. Offsets keep their original values.
 * With `hooks`, for writing, charts are converted as well, and a formula also needs
 * correct distances between its tokens and named sheets in other workbooks.
 */
export function upgradeBiff5Records(records: readonly XlsRecord[], hooks?: Biff5Hooks): XlsRecord[] {
	return new Upgrade(records, hooks).run();
}

interface Book {
	path: string;
	sheets: { name: string; cache: Map<string, Uint8Array> }[];
	/** `EXTERNNAME` records by the ones they were made from. */
	names: Map<string, Uint8Array>;
	/** `EXTERNNAME` records of a file that an object shows. */
	items?: Uint8Array[];
}

const FILTER_NAME = '_FilterDatabase';
const FILTER_BUILTIN = '\x0d';
/** Flag of a built-in name in `NAME`. */
const BUILTIN = 0x20;

/** Told about objects and charts while their references can be converted. */
export interface Biff5Hooks {
	object(offset: number, data: Uint8Array, text: (bytes: Uint8Array) => string, formula: TokenConverter, more: readonly Uint8Array[]): void;
	/** A chart record that has no BIFF8 form. */
	unconverted(offset: number): void;
}
export type TokenConverter = (tokens: Uint8Array, size: number) => Uint8Array | undefined;

/** Whether a converted `NAME` or formula record could not be decoded: its only token is 0xFF. */
export const UNDECODED_TOKEN = 0xff;

class Upgrade {
	readonly #decoder: TextDecoder;
	readonly #sheets: string[] = [];
	/** `SUPBOOK` entries after the workbook's own (0) and the add-in one (1). */
	readonly #books: Book[] = [];
	readonly #addins: string[] = [];
	readonly #xtis: [number, number, number][] = [];
	readonly #xtiIndex = new Map<string, number>();
	#links: Links = { entries: [], names: new Map() };
	/** Zero-based tab of the current sheet substream, or -1 in the globals. */
	#tab = -1;
	#notes = 0;
	#palette: string[] | undefined;
	private readonly strict: boolean;

	constructor(
		private readonly records: readonly XlsRecord[],
		private readonly hooks: Biff5Hooks | undefined,
	) {
		this.strict = hooks !== undefined;
		this.#decoder = biff5Decoder(records);
	}

	#text(bytes: Uint8Array): string {
		return this.#decoder.decode(bytes);
	}

	run(): XlsRecord[] {
		const tabs = new Map<number, number>();
		for (const { opcode, data } of this.records) {
			if (opcode !== 0x0085) continue;
			tabs.set(new ByteReader(data).u32(), this.#sheets.length);
			this.#sheets.push(this.#text(data.subarray(7, 7 + (data[6] ?? 0))));
		}
		const out: XlsRecord[] = [];
		let depth = 0;
		let globalsEnd = -1;
		let position = -1;
		let outer: Links | undefined;
		for (let index = 0; index < this.records.length; index++) {
			const record = this.records[index]!;
			const { opcode } = record;
			if (opcode === BOF && depth++ === 0) {
				this.#links = this.#readLinks(index);
				this.#tab = position < 0 ? -1 : (tabs.get(record.offset) ?? position);
				position++;
			}
			else if (opcode === BOF && depth === 2 && this.hooks) {
				// A chart on a sheet has references of its own.
				outer = this.#links;
				this.#links = this.#readLinks(index);
			}
			if (opcode === EOF) {
				if (depth === 2 && outer) this.#links = outer;
				depth--;
				if (depth === 0 && globalsEnd < 0) globalsEnd = out.length;
			}
			if (opcode === 0x001c) {
				index = this.#note(index, out);
				continue;
			}
			const data = this.#convert(record);
			if (data) out.push({ opcode, offset: record.offset, data, continues: [] });
		}
		if (globalsEnd < 0) return out;
		return [...out.slice(0, globalsEnd), ...this.#tables(), ...out.slice(globalsEnd)];
	}

	#readLinks(start: number): Links {
		const links: Links = { entries: [], names: new Map() };
		let depth = 0;
		for (let index = start; index < this.records.length; index++) {
			const { opcode, data } = this.records[index]!;
			if (opcode === BOF) depth++;
			if (opcode === EOF && --depth === 0) break;
			if (depth !== 1) continue;
			if (opcode === 0x0017) {
				const text = data.subarray(1);
				const count = data[0] ?? 0;
				const body = (from: number, length: number) => this.#text(text.subarray(from, from + length));
				if (text[0] === 0x02) links.entries.push({ kind: 'own' });
				else if (text[0] === 0x03) links.entries.push({ kind: 'sheet', name: body(1, count) });
				else if (count === 1 && text[0] === 0x3a) links.entries.push({ kind: 'addin' });
				else {
					const name = body(0, count);
					if (name.includes(OBJECT_LINK) && name.charCodeAt(0) > 8) {
						links.entries.push({ kind: 'object', path: name, items: [] });
						continue;
					}
					// An encoded path, with the file name in brackets and the sheet after it.
					const parts = /^([^[]*)\[([^\]]*)\]([^]*)$/.exec(name);
					links.entries.push({
						kind: 'external',
						path: parts ? parts[1]! + parts[2]! : name,
						sheet: parts?.[3] ?? '',
						cache: [],
						names: [],
					});
				}
			} else if (opcode === 0x005a) {
				const link = links.entries.at(-1);
				const cells = this.#cachedCells(data);
				if (link?.kind === 'external' && cells) link.cache.push(cells);
			} else if (opcode === 0x0023) {
				const at = links.entries.length;
				const link = links.entries.at(-1);
				if (link?.kind === 'object') {
					link.items.push(short(new ByteWriter().bytes(data.subarray(0, 6)), this.#text(data.subarray(7, 7 + (data[6] ?? 0)))).done());
					continue;
				}
				if (link?.kind === 'external') link.names.push(data);
				const names = links.names.get(at) ?? [];
				names.push(this.#text(data.subarray(7, 7 + (data[6] ?? 0))));
				links.names.set(at, names);
			}
		}
		return links;
	}

	/** `CRN` with BIFF8 strings, or undefined when it is damaged. */
	#cachedCells(data: Uint8Array): Uint8Array | undefined {
		const r = new ByteReader(data);
		const [last, first] = [r.u8(), r.u8()];
		if (last < first || data.length < 4) return undefined;
		const out = new ByteWriter().bytes(data.subarray(0, 4));
		r.skip(2);
		for (let col = first; col <= last; col++) {
			const type = r.u8();
			out.u8(type);
			if (type === 0x02) {
				const count = r.u8();
				long(out, this.#text(data.subarray(r.pos, r.pos + count)));
				r.skip(count);
			} else {
				out.bytes(data.subarray(r.pos, r.pos + 8));
				r.skip(8);
			}
			if (r.remaining < 0) return undefined;
		}
		return out.done();
	}

	#xti(book: number, first: number, last: number): number {
		const key = `${book},${first},${last}`;
		let index = this.#xtiIndex.get(key);
		if (index === undefined) {
			index = this.#xtis.length;
			if (index >= MAX_LINKS) throw new RangeError('too many sheet references');
			this.#xtis.push([book, first, last]);
			this.#xtiIndex.set(key, index);
		}
		return index;
	}

	/** Positions of another workbook and of its sheet, or -1 for a link to the whole book. */
	#bookSheet({ path, sheet }: { path: string; sheet: string }): [book: number, sheet: number] {
		let book = this.#books.findIndex((item) => !item.items && item.path === path);
		if (book < 0) book = this.#books.push({ path, sheets: [], names: new Map() }) - 1;
		if (!sheet) return [book, -1];
		const { sheets } = this.#books[book]!;
		let at = sheets.findIndex((item) => item.name === sheet);
		if (at < 0) at = sheets.push({ name: sheet, cache: new Map() }) - 1;
		return [book, at];
	}

	/** Book and one-based position of a name of another workbook. */
	#externalName(link: Link & { kind: 'external' }, index: number): [book: number, name: number] | undefined {
		const data = link.names[index - 1];
		if (!data || data.length < 7) return undefined;
		const sheetOf = (ixals: number): [number, number] | undefined => {
			const own = this.#links.entries[ixals - 1];
			return own?.kind === 'external' && own.sheet ? this.#bookSheet(own) : undefined;
		};
		const [book] = this.#bookSheet(link);
		const r = new ByteReader(data);
		r.skip(2);
		const local = sheetOf(r.u16());
		r.skip(2);
		const name = this.#text(r.bytes.subarray(7, 7 + r.u8()));
		r.skip(data[6]!);
		const size = r.remaining >= 2 ? r.u16() : 0;
		const out = short(new ByteWriter().u16(data[0]! | (data[1]! << 8)).u16(local?.[0] === book ? local[1] + 1 : 0).u16(0), name);
		const token = r.remaining >= size && size > 0 ? r.u8() : 0;
		const target = (token === 0x3a && size === 18) || (token === 0x3b && size === 21) ? sheetOf(r.u16()) : undefined;
		if (target?.[0] === book) {
			r.skip(12);
			const body = new ByteWriter().u8(token).u16(target[1]).u16(target[1]);
			if (token === 0x3a) cellFields(body, r.u16(), r.u8(), false);
			else areaFields(body, r.u16(), r.u16(), r.u8(), r.u8(), false);
			out.u16(body.length).bytes(body.done());
		} else out.u16(2).u8(0x1c).u8(0x17);
		const { names } = this.#books[book]!;
		const key = `${local?.[1] ?? -1} ${name.toLowerCase()}`;
		if (!names.has(key)) names.set(key, out.done());
		return [book, [...names.keys()].indexOf(key) + 1];
	}

	/** BIFF8 sheet table index of a 3-D token: `ixals`, 8 unused bytes, first and last tab. */
	#sheetIndex(ixals: number, first: number, last: number): number {
		// Negative entries belong to this workbook and use the tab positions.
		if (ixals < 0) return this.#xti(0, first, last);
		const link = this.#links.entries[ixals - 1];
		if (link?.kind === 'external') {
			const [book, sheet] = this.#bookSheet(link);
			const { sheets } = this.#books[book]!;
			// Every sheet that refers to a book has its own copy of the cached cells.
			for (const cells of link.cache)
				sheets[sheet]!.cache.set(cells.subarray(0, 4).join(), cells);
			link.cache = [];
			return this.#xti(book + 2, sheet, sheet);
		}
		const tab = link?.kind === 'sheet' ? this.#sheets.indexOf(link.name) : this.#tab;
		return this.#xti(0, tab < 0 ? 0xffff : tab, tab < 0 ? 0xffff : tab);
	}

	#tables(): XlsRecord[] {
		const record = (opcode: number, data: Uint8Array): XlsRecord => ({
			opcode,
			offset: -1,
			data,
			continues: [],
		});
		const out = [
			record(0x01ae, new ByteWriter().u16(this.#sheets.length).u16(0x0401).done()),
			record(0x01ae, new ByteWriter().u16(1).u16(0x3a01).done()),
			...this.#addins.map((name) =>
				// A function has no value of its own: its definition is `#REF!`.
				record(0x0023, short(new ByteWriter().bytes(new Uint8Array(6)), name).u16(2).u8(0x1c).u8(0x17).done()),
			),
			...this.#books.flatMap(({ path, sheets, names, items }) => {
				const book = long(new ByteWriter().u16(sheets.length), path);
				if (items) return [record(0x01ae, book.done()), ...items.map((item) => record(0x0023, item))];
				for (const { name } of sheets) long(book, name);
				return [
					record(0x01ae, book.done()),
					...[...names.values()].map((name) => record(0x0023, name)),
					...sheets.flatMap(({ cache }, i) => [
						...(cache.size ? [record(0x0059, new ByteWriter().u16(cache.size).u16(i).done())] : []),
						...[...cache.values()].map((cells) => record(0x005a, cells)),
					]),
				];
			}),
		];
		const table = new ByteWriter().u16(this.#xtis.length);
		for (const [book, first, last] of this.#xtis) table.u16(book).u16(first).u16(last);
		out.push(record(0x0017, table.done()));
		return out;
	}

	/** One-based tab a name belongs to: the sheet of an entry of the `EXTERNSHEET` list, which Excel goes by. */
	#nameSheet(ixals: number, tab: number): number {
		if (!ixals) return 0;
		const link = this.#links.entries[ixals - 1];
		const at = link?.kind === 'sheet' ? this.#sheets.indexOf(link.name) : -1;
		return at < 0 ? tab : at + 1;
	}

	/** Converted payload, the original one, or undefined for a record that is dropped. */
	#convert(record: XlsRecord): Uint8Array | undefined {
		const { opcode } = record;
		const data = joinedData(record);
		const r = new ByteReader(data);
		const out = new ByteWriter();
		if (this.hooks && opcode >= 0x1000 && opcode < 0x1100) {
			try {
				return convertChartRecord(opcode, data, this.#chartContext);
			} catch (error) {
				if (!(error instanceof XlsRefusal)) throw error;
				this.hooks.unconverted(record.offset);
				return data;
			}
		}
		switch (opcode) {
			case BOF:
				return out.u16(0x0600).bytes(data.subarray(2)).done();
			case 0x0085:
				return short(out.bytes(data.subarray(0, 6)), this.#text(data.subarray(7, 7 + data[6]!))).done();
			case 0x0031:
				return short(
					out.bytes(data.subarray(0, 14)),
					this.#text(data.subarray(15, 15 + data[14]!)),
				).done();
			case 0x041e:
				return long(
					out.bytes(data.subarray(0, 2)),
					this.#text(data.subarray(3, 3 + data[2]!)),
				).done();
			case 0x0014:
			case 0x0015:
				// Header and footer of a sheet or chart; without data there is none.
				return data[0] ? long(out, this.#text(data.subarray(1, 1 + data[0]))).done() : new Uint8Array();
			case 0x00e0:
				return format(r);
			case 0x0293:
				if (data.length < 4 || data[1]! & 0x80) return data;
				return long(
					out.bytes(data.subarray(0, 2)),
					this.#text(data.subarray(3, 3 + data[2]!)),
				).done();
			case 0x0200:
				return out
					.u32(r.u16())
					.u32(r.u16())
					.u16(r.u16())
					.u16(r.u16())
					.u16(0)
					.done();
			case 0x0204:
			case 0x00d6: {
				r.skip(6);
				const count = r.u16();
				const bytes = data.subarray(8, 8 + count);
				long(out.bytes(data.subarray(0, 6)), this.#text(bytes));
				if (opcode === 0x0204) return out.done();
				r.skip(count);
				const runs = Math.min(r.u8(), Math.floor(Math.max(0, r.remaining) / 2));
				out.u16(runs);
				for (let i = 0; i < runs; i++) {
					// Runs count bytes, which are not characters in double-byte code pages.
					out.u16(this.#text(bytes.subarray(0, r.u8())).length).u16(r.u8());
				}
				return out.done();
			}
			case 0x0207: {
				const count = r.u16();
				return long(out, this.#text(data.subarray(2, 2 + count))).done();
			}
			case 0x0018: {
				const [length, size] = [data[3] ?? 0, new ByteReader(data, 4).u16()];
				let name = this.#text(data.subarray(14, 14 + length));
				let flags = r.u16();
				// The range of a filter has a built-in name in later versions.
				if (name === FILTER_NAME) [name, flags] = [FILTER_BUILTIN, flags | BUILTIN];
				const tokens = data.subarray(14 + length);
				// Names are found by position, so an undecodable one keeps its place.
				const body = this.#formula(tokens, size, true) ?? { bytes: Uint8Array.of(UNDECODED_TOKEN), size: 1 };
				return out
					.u16(flags)
					.u8(0)
					.u8(name.length)
					.u16(body.size)
					.u16(0)
					.u16(this.#nameSheet(new ByteReader(data, 6).u16(), new ByteReader(data, 8).u16()))
					.u32(0)
					.u8(1)
					.chars(name, true)
					.bytes(body.bytes)
					.done();
			}
			case 0x0006:
				return this.#withFormula(data, 20);
			case 0x04bc: {
				// Excel refuses a file in which the reserved byte is set, as it is here.
				const shared = this.#withFormula(data, 8);
				shared[6] = 0;
				return shared;
			}
			case 0x0221:
				return this.#withFormula(data, 12);
			case 0x005d:
				if (this.hooks) {
					this.hooks.object(record.offset, record.data, (bytes) => this.#text(bytes), this.#tokens, record.continues);
					return data;
				}
				// Object type and id follow the object count.
				return out
					.u16(0x15)
					.u16(0x12)
					.bytes(data.subarray(4, 8))
					.bytes(new Uint8Array(14))
					.done();
			// Replaced by the workbook-wide tables; these keep their old layout otherwise.
			case 0x0017:
			case 0x0023:
			case 0x0059:
			case 0x005a:
			case 0x01b6:
				return undefined;
			default:
				return data;
		}
	}

	readonly #tokens = (tokens: Uint8Array, size: number): Uint8Array | undefined => {
		const body = this.#formula(tokens, size);
		// Charts and controls have no room for the data of array constants.
		return body && body.bytes.length === body.size ? body.bytes : undefined;
	};
	readonly #chartContext: Biff5ChartContext = {
		text: (bytes) => this.#text(bytes),
		formula: this.#tokens,
		index: (rgb) => {
			const stored = this.records.find((record) => record.opcode === 0x0092);
			this.#palette ??= stored ? parsePalette(joinedData(stored)) : [...DEFAULT_XLS_PALETTE];
			const parts = (value: number): number[] => [value & 0xff, (value >>> 8) & 0xff, (value >>> 16) & 0xff];
			const wanted = parts(rgb);
			let best = 8;
			let least = Infinity;
			this.#palette.forEach((color, i) => {
				if (i < 8 || i > 63) return;
				const own = [0, 2, 4].map((at) => parseInt(color.slice(at, at + 2), 16));
				const distance = own.reduce((sum, value, k) => sum + (value - wanted[k]!) ** 2, 0);
				if (distance < least) [least, best] = [distance, i];
			});
			return best;
		},
	};

	/** Header up to the token size at `at`, then converted tokens; undecodable ones stay marked. */
	#withFormula(data: Uint8Array, at: number): Uint8Array {
		const size = new ByteReader(data, at).u16();
		const body = this.#formula(data.subarray(at + 2), size);
		const out = new ByteWriter().bytes(data.subarray(0, at));
		// 0xFF is no token, so the reader reports the formula as undecoded.
		return body
			? out.u16(body.size).bytes(body.bytes).done()
			: out.u16(1).u8(UNDECODED_TOKEN).done();
	}

	/** Tokens and their extra data in BIFF8 layout. Relative references of names are offsets, also those to sheets. */
	#formula(data: Uint8Array, size: number, inName = false): { bytes: Uint8Array; size: number } | undefined {
		if (size > data.length) return undefined;
		const r = new ByteReader(data.subarray(0, size));
		const extra = new ByteReader(data, size);
		const out = new ByteWriter();
		const tail = new ByteWriter();
		/** Where each token starts in the converted tokens, for distances between tokens. */
		const starts = new Map<number, number>();
		const distances: { at: number; from: number; target: number; short: number }[] = [];
		const distance = (value: number, from: number, back = 0, short = 0): void => {
			const start = out.length + 2 - back;
			distances.push({ at: out.length, from: start, target: from + value + short, short });
			out.u16(value);
		};
		while (r.remaining > 0) {
			starts.set(r.pos, out.length);
			const ptg = r.u8();
			const base = ptg >= 0x40 && ptg < 0x80 ? (ptg & 0x1f) | 0x20 : ptg;
			// Computed references in names have a token of their own up to here. Excel 97 refuses it.
			out.u8(base === 0x2e || base === 0x2f ? ptg - base + 0x29 : ptg);
			if (base >= 0x03 && base <= 0x16) continue;
			const copy = COPIED[base];
			if (copy !== undefined) {
				if (r.remaining < copy) return undefined;
				// Tokens for a computed reference end with the size of the tokens they cover.
				const covers = MEMORY.has(base) ? 2 : 0;
				out.bytes(r.bytes.subarray(r.pos, r.pos + copy - covers));
				r.skip(copy - covers);
				if (covers) distance(r.u16(), r.pos);
				if (base === 0x20 && !this.#array(extra, tail)) return undefined;
				if (base === 0x26) {
					// Cached areas of a PtgMemArea have byte columns.
					const count = extra.u16();
					if (count * 6 > extra.remaining) return undefined;
					tail.u16(count);
					for (let i = 0; i < count; i++)
						tail.u16(extra.u16()).u16(extra.u16()).u16(extra.u8()).u16(extra.u8());
				}
				continue;
			}
			switch (base) {
				case 0x17: {
					const count = r.u8();
					const text = this.#text(r.bytes.subarray(r.pos, r.pos + count));
					r.skip(count);
					short(out, text);
					break;
				}
				case 0x19: {
					const flags = r.u8();
					const value = r.u16();
					out.u8(flags);
					if (flags & 0x04) {
						out.u16(value);
						const table = r.pos;
						if ((value + 1) * 2 > r.remaining) return undefined;
						for (let i = 0; i <= value; i++) distance(r.u16(), table, 2 + i * 2);
					} else if (flags & 0x02) distance(value, r.pos);
					// A jump to the end of a function counts one byte less.
					else if (flags & 0x08) distance(value, r.pos, 0, 1);
					else out.u16(value);
					break;
				}
				case 0x23:
					out.u16(r.u16()).u16(0);
					r.skip(12);
					break;
				case 0x24:
				case 0x2a:
				case 0x2c: {
					const [row, col] = [r.u16(), r.u8()];
					cellFields(out, row, col, base === 0x2c);
					break;
				}
				case 0x25:
				case 0x2b:
				case 0x2d: {
					const [first, last, left, right] = [r.u16(), r.u16(), r.u8(), r.u8()];
					areaFields(out, first, last, left, right, base === 0x2d);
					break;
				}
				case 0x39: {
					const ixals = r.i16();
					r.skip(8);
					const index = r.u16();
					r.skip(12);
					const link = ixals > 0 ? this.#links.entries[ixals - 1] : undefined;
					const name = this.#links.names.get(ixals)?.[index - 1];
					if (link?.kind === 'addin' && name !== undefined) {
						let at = this.#addins.indexOf(name);
						if (at < 0) at = this.#addins.push(name) - 1;
						out.u16(this.#xti(1, 0xfffe, 0xfffe)).u16(at + 1).u16(0);
					} else if (link?.kind === 'object' && index >= 1 && index <= link.items.length) {
						let book = this.#books.findIndex(({ items }) => items === link.items);
						if (book < 0) book = this.#books.push({ path: link.path, sheets: [], names: new Map(), items: link.items }) - 1;
						out.u16(this.#xti(book + 2, 0xfffe, 0xfffe)).u16(index).u16(0);
					} else if (link?.kind === 'external') {
						const found = this.#externalName(link, index);
						if (!found) return undefined;
						out.u16(this.#xti(found[0] + 2, 0xfffe, 0xfffe)).u16(found[1]).u16(0);
					} else if (link?.kind === 'object') return undefined;
					else out.u16(this.#xti(0, 0xfffe, 0xfffe)).u16(index).u16(0);
					break;
				}
				case 0x3a:
				case 0x3b:
				case 0x3c:
				case 0x3d: {
					const ixals = r.i16();
					r.skip(8);
					const link = ixals > 0 ? this.#links.entries[ixals - 1] : undefined;
					if (this.strict && link?.kind === 'external' && !link.sheet) return undefined;
					out.u16(this.#sheetIndex(ixals, r.u16(), r.u16()));
					if (base === 0x3a || base === 0x3c) cellFields(out, r.u16(), r.u8(), inName);
					else areaFields(out, r.u16(), r.u16(), r.u8(), r.u8(), inName);
					break;
				}
				default:
					return undefined;
			}
			if (r.remaining < 0) return undefined;
		}
		starts.set(r.pos, out.length);
		const tokens = out.done();
		for (const { at, from, target, short } of distances) {
			const end = starts.get(target);
			if (end !== undefined && end >= from + short)
				new DataView(tokens.buffer, tokens.byteOffset).setUint16(at, end - from - short, true);
			else if (this.strict) return undefined;
		}
		return {
			bytes: new ByteWriter().bytes(tokens).bytes(tail.done()).done(),
			size: tokens.length,
		};
	}

	/** Array constant: BIFF5 stores its size as counts and its strings with a byte length. */
	#array(extra: ByteReader, tail: ByteWriter): boolean {
		const cols = extra.u8() || 256;
		const rows = extra.u16();
		if (cols * rows > extra.remaining || rows === 0) return false;
		tail.u8(cols - 1).u16(rows - 1);
		for (let i = 0; i < cols * rows; i++) {
			const type = extra.u8();
			tail.u8(type);
			if (type === 0x02) {
				const count = extra.u8();
				long(tail, this.#text(extra.bytes.subarray(extra.pos, extra.pos + count)));
				extra.skip(count);
			} else {
				tail.bytes(extra.bytes.subarray(extra.pos, extra.pos + 8));
				extra.skip(8);
			}
			if (extra.remaining < 0) return false;
		}
		return true;
	}

	/** A cell note with its text becomes the BIFF8 object, text and `NOTE` records. */
	#note(index: number, out: XlsRecord[]): number {
		const { data, offset } = this.records[index]!;
		const r = new ByteReader(data);
		const [row, col, length] = [r.u16(), r.u16(), r.u16()];
		const parts = [data.subarray(6)];
		let left = Math.min(length, MAX_NOTE) - (data.length - 6);
		let at = index;
		// Longer texts continue in NOTE records without a row.
		while (left > 0 && this.records[at + 1]?.opcode === 0x001c) {
			const next = this.records[at + 1]!.data;
			if (new ByteReader(next).u16() !== 0xffff) break;
			parts.push(next.subarray(6));
			left -= next.length - 6;
			at++;
		}
		const all = new ByteWriter();
		for (const part of parts) all.bytes(part);
		const text = this.#text(all.done().subarray(0, length));
		const id = 0x8000 | (++this.#notes & 0x7fff);
		const push = (opcode: number, payload: Uint8Array, continues: Uint8Array[] = []): void => {
			out.push({ opcode, offset: opcode === 0x001c ? offset : -1, data: payload, continues });
		};
		push(0x005d, new ByteWriter().u16(0x15).u16(0x12).u16(0x19).u16(id).bytes(new Uint8Array(14)).done());
		push(
			0x01b6,
			new ByteWriter().bytes(new Uint8Array(10)).u16(text.length).bytes(new Uint8Array(6)).done(),
			[new ByteWriter().u8(1).chars(text, true).done()],
		);
		push(0x001c, long(new ByteWriter().u16(row).u16(col).u16(0).u16(id), '').done());
		return at;
	}
}

/** Tokens with the same payload in both versions, by size. */
const COPIED: Readonly<Record<number, number>> = {
	0x01: 4,
	0x02: 4,
	0x1c: 1,
	0x1d: 1,
	0x1e: 2,
	0x1f: 8,
	0x20: 7,
	0x21: 2,
	0x22: 3,
	0x26: 6,
	0x27: 6,
	0x28: 6,
	0x29: 2,
	0x2e: 2,
	0x2f: 2,
};

/** `PtgMemArea`, `PtgMemErr`, `PtgMemNoMem`, `PtgMemFunc` and their forms in shared formulas. */
const MEMORY = new Set([0x26, 0x27, 0x28, 0x29, 0x2e, 0x2f]);

/** Row with its two relative flags and a byte column, as BIFF8 row and flagged column. */
function cellFields(out: ByteWriter, row: number, col: number, offset: boolean): void {
	out.u16(rowField(row, offset)).u16(col | columnFlags(row));
}

function areaFields(
	out: ByteWriter,
	first: number,
	last: number,
	left: number,
	right: number,
	offset: boolean,
): void {
	// A whole column ends at the last BIFF5 row.
	const whole = (!offset || !((first | last) & 0x8000)) && (first & 0x3fff) === 0 && (last & 0x3fff) === 0x3fff;
	out
		.u16(rowField(first, offset))
		.u16(whole ? 0xffff : rowField(last, offset))
		.u16(left | columnFlags(first))
		.u16(right | columnFlags(last));
}

/** Relative rows of shared formulas and names are signed 14-bit offsets. */
function rowField(row: number, offset: boolean): number {
	const value = row & 0x3fff;
	return offset && row & 0x8000 && value & 0x2000 ? value | 0xc000 : value;
}

const columnFlags = (row: number): number => row & COLUMN_FLAGS;

/** `ShortXLUnicodeString`. */
function short(out: ByteWriter, text: string): ByteWriter {
	return out.u8(text.length).u8(1).chars(text, true);
}

/** `XLUnicodeString`. */
function long(out: ByteWriter, text: string): ByteWriter {
	return out.u16(text.length).u8(1).chars(text, true);
}

/** 16-byte BIFF5 `XF` as a 20-byte BIFF8 one. */
function format(r: ByteReader): Uint8Array {
	const [font, code, type, align, colors, bottom, sides, left] = Array.from({ length: 8 }, () =>
		r.u16(),
	) as [number, number, number, number, number, number, number, number];
	const rotation = [0, 255, 90, 180][(align >>> 8) & 0x03]!;
	const first =
		((sides >>> 3) & 0x07) |
		(((sides >>> 6) & 0x07) << 4) |
		((sides & 0x07) << 8) |
		(((bottom >>> 6) & 0x07) << 12) |
		((left & 0x7f) << 16) |
		(((left >>> 7) & 0x7f) << 23);
	const second = (sides >>> 9) | ((bottom >>> 9) << 7) | ((bottom & 0x3f) << 26);
	return new ByteWriter()
		.u16(font)
		.u16(code)
		.u16(type)
		.u8(align & 0x7f)
		.u8(rotation)
		.u8(0)
		.u8((align >>> 8) & 0xfc)
		.u32(first >>> 0)
		.u32(second >>> 0)
		.u16(colors & 0x3fff)
		.done();
}
