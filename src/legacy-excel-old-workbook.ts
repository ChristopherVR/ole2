/**
 * Workbooks of Excel 2, 3 and 4 as the stream of an Excel 5.0 workbook, so that the reader
 * and the upgrade of that version handle them too. A file of these versions is one sheet;
 * only Excel 4 can bind several into a workbook.
 *
 * @module legacy-excel-old-workbook
 */
import { convertOldChart, type OldChartContext } from './legacy-excel-old-charts.js';
import { convertOldFormula, type OldFormula, type OldLink, type OldName, type OldScope } from './legacy-excel-old-formulas.js';
import { biff5TextDecoder } from './legacy-excel-biff5-records.js';
import type { OldMacros } from './legacy-excel-old-macros.js';
import { convertOldObject } from './legacy-excel-old-objects.js';
import { OLD_KIND, readOldFile, type OldFile, type OldPart, type OldRecord, type OldVersion } from './legacy-excel-old-records.js';
import { OldStyles, type OldStyleMap } from './legacy-excel-old-styles.js';
import { ByteWriter, XlsRefusal } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { XlsReadError } from './legacy-excel-workbook-types.js';

export interface ConvertedWorkbook {
	version: OldVersion;
	/** The `Book` stream of an Excel 5.0 workbook. */
	stream: Uint8Array;
	/** What that stream does not have. */
	lost: string[];
	/** There are only charts, and none could be converted. */
	empty: boolean;
	/** Excel 5.0 has them as formulas, which need the finished workbook. */
	macros: OldMacros;
}

const MAX_ROW = 16383;
const MAX_COL = 255;
const DEFAULT_WIDTH = 8;
const DEFAULT_HEIGHT = 255;
const UNDECODED: OldFormula = { tokens: Uint8Array.of(0xff), extra: new Uint8Array() };
const MARGIN = 0.5;
/** Built-in names by number; Excel 2 writes them in full. */
const BUILTIN_NAMES = [
	'Consolidate_Area', 'Auto_Open', 'Auto_Close', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles',
	'Recorder', 'Data_Form', 'Auto_Activate', 'Auto_Deactivate',
];
/** Built-in names that belong to a sheet: Extract, Criteria, Print_Area and Print_Titles. */
const SHEET_NAMES = new Set([3, 5, 6, 7]);
/** Records of a file that are about the whole workbook in Excel 5.0. */
const GLOBAL = [0x0019, 0x0040, 0x008d, 0x0022, 0x000e];
/** Records of a sheet with the same layout in all versions. */
const UNCHANGED = [
	0x000d, 0x000c, 0x000f, 0x0011, 0x0010, 0x005f, 0x002a, 0x002b, 0x0082, 0x0080, 0x001b, 0x001a, 0x0014, 0x0015, 0x0083,
	0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x004d, 0x0012, 0x0063, 0x0013, 0x0055, 0x0099, 0x00a0, 0x001d,
];
const LOST: Readonly<Record<number, string>> = {
	0x0096: 'sounds in notes',
};

/** Convert the stream of a file. Throws `XlsReadError` for one that is damaged or encrypted. */
export function convertOldWorkbook(bytes: Uint8Array): ConvertedWorkbook {
	return new Conversion(readOldFile(bytes)).run();
}

const words = (...values: number[]): Uint8Array =>
	values.reduce((out, value) => out.u16(value), new ByteWriter()).done();
const u16 = (data: Uint8Array, at: number): number => (data[at] ?? 0) | ((data[at + 1] ?? 0) << 8);
const textOf = (bytes: Uint8Array): string => Array.from(bytes, (value) => String.fromCharCode(value)).join('');
/** `SETUP` with the margins and copies that Excel 5.0 has besides. */
const pageSetup = (data: Uint8Array): Uint8Array => {
	if (data.length >= 34) return data.subarray(0, 34);
	const page = new ByteWriter().bytes(data.subarray(0, 16)).bytes(new Uint8Array(16 - Math.min(16, data.length)));
	return page.f64(MARGIN).f64(MARGIN).u16(1).done();
};
/** `GUTS`, which some Excel 4.0 files keep without the levels of the outline. */
const gutters = (data: Uint8Array, records: readonly OldRecord[]): Uint8Array => {
	if (data.length >= 8) return data;
	const levels = (op: number, from: number, shift: number): number =>
		records.reduce((most, item) => (item.op === op ? Math.max(most, (u16(item.data, from) >>> shift) & 7) : most), 0);
	const [rows, columns] = [levels(0x0208, 12, 0), levels(0x007d, 8, 8)].map((level) => level && level + 1);
	const width = (count: number): number => count && count * 12 + 5;
	return words(width(rows!), width(columns!), rows!, columns!);
};
const corrupt = (message: string): never => {
	throw new XlsReadError('corrupt', message);
};

interface Row {
	data?: Uint8Array;
	cells: Map<number, { op: number; data: Uint8Array }[]>;
}

class Conversion {
	readonly #lost = new Set<string>();
	#filled = false;
	readonly #macros = new Map<number, Map<number, string>>();
	readonly #decoder: TextDecoder;
	#out = new ByteWriter();
	readonly #styles: OldStyles;
	readonly #version: OldVersion;
	readonly #titles: Uint8Array[] = [];
	readonly #scopes: OldScope[] = [];
	readonly #names: Uint8Array[] = [];
	readonly #linkLists: (readonly OldRecord[])[] = [];

	constructor(private readonly file: OldFile) {
		this.#version = file.version;
		const parts = [...(file.globals ? [file.globals] : []), ...file.sheets];
		if (parts.some(({ records }) => records.some(({ op }) => op === 0x002f)))
			throw new XlsReadError('encrypted', 'The workbook is password protected (encrypted).');
		this.#styles = new OldStyles(file.version, this.#codePage());
		this.#decoder = biff5TextDecoder(this.#codePage());
	}

	#codePage(): number {
		const all = [this.file.globals, ...this.file.sheets];
		const found = all.flatMap((part) => part?.records.filter(({ op }) => op === 0x0042) ?? [])[0];
		return found ? u16(found.data, 0) : 1252;
	}

	#record(op: number, data: Uint8Array): void {
		this.#out.u16(op).u16(data.length).bytes(data);
	}

	run(): ConvertedWorkbook {
		const { globals, sheets } = this.file;
		this.#nameSheets();
		const styles = sheets.map((part) => this.#styles.add(part.records, globals?.records));
		if (this.#styles.stylesLost) this.#lost.add('names of cell styles on later sheets');
		this.#readNames();
		// Cells of Excel 2 can add formats, so the sheets are converted before the globals.
		const bodies = sheets.map((part, i) => {
			this.#out = new ByteWriter();
			this.#record(0x0809, words(0x0500, part.kind, 0, 0));
			if (part.kind === OLD_KIND.chart) this.#chartSheet(part, i, styles[i]!);
			else this.#sheet(part, styles[i]!, this.#scopes[i]!, i);
			this.#record(0x000a, new Uint8Array());
			return this.#out.done();
		});
		const out = (this.#out = new ByteWriter());
		this.#record(0x0809, words(0x0500, 5, 0, 0));
		this.#record(0x0042, words(this.#codePage()));
		const about = [...(globals?.records ?? []), ...(globals ? [] : sheets[0]!.records)];
		const pick = (op: number): OldRecord | undefined =>
			about.find((record) => record.op === op) ?? (op === 0x0019 ? undefined : sheets[0]!.records.find((record) => record.op === op));
		for (const op of GLOBAL) {
			const found = pick(op);
			if (found) this.#record(op, found.data);
		}
		// The protection of a file without a workbook is that of its sheet.
		if (globals) for (const { op, data } of globals.records) if (op === 0x0012 || op === 0x0013) this.#record(op, data);
		// Excel 3 and 4 say in the sheet settings that values of links are not saved.
		const settings = pick(0x0081);
		if (settings && u16(settings.data, 0) & 0x0200) this.#record(0x00da, words(1));
		const window = pick(0x003d)?.data ?? new Uint8Array();
		const size = [0, 2, 4, 6].map((at) => u16(window, at));
		this.#record(0x003d, words(...(size[2] && size[3] ? size : [360, 270, 14940, 9150]), 0x0038 | (window[8] ? 1 : 0), 0, 0, 1, 600));
		for (const { op, data } of this.#styles.records()) this.#record(op, data);
		const places = sheets.map(({ kind }, i) => {
			const title = this.#titles[i]!;
			const at = out.length + 4;
			const type = kind === OLD_KIND.macro ? 1 : kind === OLD_KIND.chart ? 2 : 0;
			this.#record(0x0085, new ByteWriter().u32(0).u8(0).u8(type).u8(title.length).bytes(title).done());
			return at;
		});
		// Names are global, so their links are too: `offset` of a scope says where those of its sheet are.
		for (const records of this.#linkLists) this.#links(records);
		for (const data of this.#names) this.#record(0x0018, data);
		this.#record(0x000a, new Uint8Array());
		bodies.forEach((body, i) => {
			out.patch16(places[i]!, out.length & 0xffff);
			out.patch16(places[i]! + 2, out.length >>> 16);
			out.bytes(body);
		});
		return {
			version: this.#version,
			stream: out.done(),
			lost: [...this.#lost],
			empty: !this.#filled,
			macros: this.#macros,
		};
	}

	/** Titles in the code page of the file. A file without a workbook does not know its own. */
	#nameSheets(): void {
		const used = new Set<string>();
		this.file.sheets.forEach(({ name, kind }, i) => {
			const base = kind === OLD_KIND.macro ? 'Macro' : kind === OLD_KIND.chart ? 'Chart' : 'Sheet';
			let title = textOf(name ?? new Uint8Array()).replace(/[\0-\x1f:\\/?*[\]]/g, '_').replace(/^'|'$/g, '_').slice(0, 31);
			for (let n = i + 1; !title || used.has(title.toLowerCase()); n++) title = `${base}${n}`;
			used.add(title.toLowerCase());
			this.#titles.push(Uint8Array.from(title, (char) => char.charCodeAt(0)));
		});
	}

	/** Names and links of every part. The global ones of a workbook come first. */
	#readNames(): void {
		const { globals, sheets } = this.file;
		const known = new Map<string, number>();
		const read = (records: readonly OldRecord[], tab: number, single: boolean): { scope: OldScope; later: (() => void)[] } => {
			const scope: OldScope = { tab, links: [], names: [] };
			const later: (() => void)[] = [];
			for (const { op, data } of records) {
				if (op === 0x0017) scope.links.push({ link: this.#link(data, tab), names: [] });
				else if (op === 0x0023 || op === 0x0223) {
					const link = scope.links.at(-1);
					if (link) link.names.push(this.#externalName(data, op));
				} else if (op === 0x0018 || op === 0x0218) later.push(...this.#name(data, scope, single, known));
			}
			return { scope, later };
		};
		// Names can refer to later ones, so all get their place first.
		const parts = [
			...(globals ? [read(globals.records, 0, true)] : []),
			...sheets.map(({ records }, tab) => read(records, tab, !globals)),
		];
		// A name of another sheet is found by its text.
		const scopes = parts.slice(globals ? 1 : 0).map(({ scope }) => scope);
		for (const { scope } of parts)
			for (const { link, names } of scope.links)
				if (link.kind === 'tab')
					for (const name of names) {
						const text = this.#externalTexts.get(name)?.toLowerCase();
						const index = text === undefined ? undefined : (known.get(`${link.tab}:${text}`) ?? known.get(`-1:${text}`));
						if (index !== undefined && !name.reference) name.index = index;
					}
		let offset = 0;
		parts.forEach(({ scope }, i) => {
			if (!scope.links.length) return;
			scope.offset = offset;
			offset += scope.links.length;
			this.#linkLists.push((globals ? [globals, ...sheets] : sheets)[i]!.records);
		});
		// A sheet without links or names of its own uses those of the workbook.
		if (globals)
			for (const scope of scopes) {
				if (!scope.links.length) scope.links.push(...parts[0]!.scope.links);
				if (!scope.names.length) scope.names.push(...parts[0]!.scope.names);
			}
		for (const { later } of parts) for (const run of later) run();
		this.#scopes.push(...scopes);
	}
	readonly #externalTexts = new Map<OldName, string>();

	#link(data: Uint8Array, tab: number): OldLink {
		const first = data[1] ?? 0;
		const count = data[0] ?? 0;
		if (count === 0 || (count === 1 && (first === 0x02 || first === 0))) return { kind: 'tab', tab };
		// The length of the name of an own sheet is one less than it should be.
		const own = first === 0x03 ? textOf(data.subarray(2, 2 + count))
			: first === 0x01 && data[2] === 0x09 ? textOf(data.subarray(3, 1 + count)) : undefined;
		if (own !== undefined) {
			const wanted = own.toLowerCase();
			const found = this.file.sheets.findIndex(({ name }) => name && textOf(name).toLowerCase() === wanted);
			return found < 0 ? { kind: 'missing' } : { kind: 'tab', tab: found };
		}
		if (first === 0x04) return { kind: 'missing' };
		const text = textOf(data.subarray(1, 1 + count));
		if (text === ':') return { kind: 'addin' };
		return text.includes('\x03') && first !== 0x01 ? { kind: 'other' } : { kind: 'external' };
	}

	#externalName(data: Uint8Array, op: number): OldName {
		const at = op === 0x0223 ? 2 : 0;
		const text = textOf(data.subarray(at + 1, at + 1 + (data[at] ?? 0)));
		const rest = data.subarray(at + 1 + text.length);
		const head = this.#version === 2 ? 1 : 2;
		const size = head === 1 ? (rest[0] ?? 0) : u16(rest, 0);
		const name: OldName = {};
		// References to other files are kept in names whose text starts with 1.
		if (text.length > 1 && text.startsWith('\x01') && size && head + size <= rest.length)
			name.reference = rest.subarray(head, head + size);
		this.#externalTexts.set(name, text);
		return name;
	}

	/** Give a name its place. The returned function converts its definition. */
	#name(data: Uint8Array, scope: OldScope, single: boolean, known: Map<string, number>): (() => void)[] {
		const old = this.#version === 2;
		let flags = old ? 0 : u16(data, 0);
		if (old && data[0]! & 0x02) flags |= 0x08 | (data[1] === 1 ? 0x02 : 0);
		if (old && data[0]! & 0x04) flags |= 0x10;
		const [count, size, head] = [data[3] ?? 0, old ? (data[4] ?? 0) : u16(data, 4), old ? 5 : 6];
		if (data.length < head + count + size || !count) return corrupt('A defined name is damaged.');
		let text = data.subarray(head, head + count);
		const tokens = data.subarray(head + count, old ? head + count + size : undefined);
		if (count > 1 && text[0] === 1) {
			scope.names.push({ reference: tokens.subarray(0, size) });
			return [];
		}
		const builtin = old ? BUILTIN_NAMES.findIndex((name) => name.toLowerCase() === textOf(text).toLowerCase()) : flags & 0x20 && count === 1 ? text[0]! : -1;
		if (builtin >= 0) {
			flags |= 0x20;
			text = Uint8Array.of(builtin);
		}
		const local = !single || SHEET_NAMES.has(builtin);
		const key = `${local ? scope.tab : -1}:${builtin >= 0 ? BUILTIN_NAMES[builtin] : textOf(text)}`.toLowerCase();
		const own = known.get(key);
		if (own !== undefined) {
			scope.names.push({ index: own });
			return [];
		}
		const index = this.#names.push(new Uint8Array());
		known.set(key, index);
		scope.names.push({ index });
		return [() => {
			const formula = convertOldFormula(tokens, size, this.#version, scope, true) ?? UNDECODED;
			const tab = local ? scope.tab + 1 : 0;
			this.#names[index - 1] = new ByteWriter()
				.u16(flags).u8(data[2]!).u8(text.length).u16(formula.tokens.length).u16(tab).u16(tab).u32(0)
				.bytes(text).bytes(formula.tokens).bytes(formula.extra).done();
		}];
	}

	#links(records: readonly OldRecord[]): void {
		for (const { op, data } of records) {
			if (op === 0x0017) this.#record(op, this.#externSheet(data));
			else if (op === 0x0059 || op === 0x005a) this.#record(op, data);
			else if (op === 0x0023 || op === 0x0223) {
				const at = op === 0x0223 ? 2 : 0;
				const count = data[at] ?? 0;
				this.#record(0x0023, new ByteWriter().u16(at ? u16(data, 0) : 0).u32(0).u8(count).bytes(data.subarray(at + 1, at + 1 + count)).done());
			}
		}
	}

	#externSheet(data: Uint8Array): Uint8Array {
		const text = data.subarray(1, 1 + (data[0] ?? 0));
		if (this.#link(data, 0).kind !== 'external' || text.includes(0x5b)) return data;
		// Excel 5.0 needs a sheet: that of a file with one sheet has the name of the file.
		const from = Math.max(...[1, 2, 3, 0x5c, 0x2f, 0x3a].map((char) => text.lastIndexOf(char))) + 1;
		const file = text.subarray(from);
		const dot = file.lastIndexOf(0x2e);
		const title = dot > 0 ? file.subarray(0, dot) : file;
		const out = new ByteWriter().bytes(text.subarray(0, from)).u8(0x5b).bytes(file).u8(0x5d).bytes(title).done();
		return out.length > 255 ? data : new ByteWriter().u8(out.length).bytes(out).done();
	}

	#sheet(part: OldPart, styles: OldStyleMap, scope: OldScope, tab: number): void {
		this.#filled = true;
		const { records } = part;
		for (const { op } of records) if (LOST[op]) this.#lost.add(LOST[op]);
		const find = (...ops: number[]): OldRecord | undefined => records.find(({ op }) => ops.includes(op));
		for (const { op, data } of records) {
			if (UNCHANGED.includes(op) && op !== 0x0055 && op !== 0x001d) this.#record(op, op === 0x0080 ? gutters(data, records) : data);
		}
		const height = find(0x0025, 0x0225);
		if (height) {
			const value = u16(height.data, height.op === 0x0025 ? 0 : 2);
			this.#record(0x0225, words(height.op === 0x0025 ? (value & 0x8000 ? 0 : 1) : u16(height.data, 0), value & 0x7fff));
		}
		const settings = find(0x0081);
		// Three of the bits have a meaning only before Excel 5.0.
		if (settings) this.#record(0x0081, words(u16(settings.data, 0) & ~0x3210));
		const setup = find(0x00a1);
		if (setup && setup.data.length >= 12) this.#record(0x00a1, pageSetup(setup.data));
		if (this.file.globals && !find(0x0017)) this.#links(this.file.globals.records);
		else this.#links(records);
		const chars = find(0x0055);
		if (chars) this.#record(0x0055, chars.data);
		for (const data of this.#columns(records, styles, chars ? u16(chars.data, 0) : DEFAULT_WIDTH)) this.#record(0x007d, data);
		this.#cells(records, styles, scope);
		this.#objects(part, styles, tab);
		for (const { op, data } of records) if (op === 0x001c) this.#record(op, data);
		for (const { op, data } of records) {
			if (op === 0x0050) this.#record(op, data);
			else if (op === 0x0051 || op === 0x0052) this.#record(op, this.#consolidated(data, op === 0x0051 ? 6 : 1 + (data[0] ?? 0), tab));
		}
		this.#view(records, tab);
	}

	/** A source of consolidated data. One of this file names its sheet since Excel 5.0. */
	#consolidated(data: Uint8Array, at: number, tab: number): Uint8Array {
		if (at >= data.length || at + 1 + data[at]! > data.length) return corrupt('The consolidation settings are damaged.');
		const link = this.#link(data.subarray(at), tab);
		const title = link.kind === 'tab' ? this.#titles[link.tab] : undefined;
		if (!title) return data;
		return new ByteWriter().bytes(data.subarray(0, at)).u8(title.length + 1).u8(2).bytes(title).done();
	}

	#columns(records: readonly OldRecord[], styles: OldStyleMap, chars: number): Uint8Array[] {
		const out: Uint8Array[] = [];
		const add = (first: number, last: number, width: number, xf: number, flags: number): void => {
			out.push(words(first, last, width, xf, flags, 0));
		};
		/** Digits of the usual fonts are 7 pixels wide, and columns get 5 more, up to a multiple of 8. */
		const plain = Math.ceil((Math.ceil((chars * 7 + 5) / 8) * 8 * 256) / 7);
		const columns: { width?: number; xf?: number }[] = Array.from({ length: MAX_COL + 1 }, () => ({}));
		for (const { op, data } of records) {
			const r = new ByteReader(data);
			if (op === 0x007d && data.length >= 10) {
				const [first, last, width, xf, flags] = [r.u16(), r.u16(), r.u16(), r.u16(), r.u16()];
				if (first <= last && first <= MAX_COL) add(first, Math.min(last, MAX_COL), width, styles.xf(xf), flags);
			} else if (op === 0x0024 && data.length >= 4) {
				const [first, last, width] = [r.u8(), r.u8(), r.u16()];
				for (let col = first; col <= last; col++) columns[col]!.width = width;
			} else if (op === 0x0020) {
				const [first, last] = [r.u16(), r.u16()];
				const count = Math.min(last - first + 1, Math.floor((data.length - 4) / 3), MAX_COL + 1 - first);
				for (let i = 0; i < count; i++) columns[first + i]!.xf = styles.attributes(r.u8(), r.u8(), r.u8(), 0);
			}
		}
		const standard = styles.xf(0xffff);
		for (let col = 0; col <= MAX_COL; col++) {
			const { width, xf = standard } = columns[col]!;
			if (width === undefined && xf === standard) continue;
			let last = col;
			while (last < MAX_COL && columns[last + 1]!.width === width && (columns[last + 1]!.xf ?? standard) === xf) last++;
			// A column without a width is hidden.
			add(col, last, width || plain, xf, width === 0 ? 1 : 0);
			col = last;
		}
		return out;
	}

	#cells(records: readonly OldRecord[], styles: OldStyleMap, scope: OldScope): void {
		const rows = new Map<number, Row>();
		const rowAt = (index: number): Row => {
			if (index > MAX_ROW) return corrupt('A cell is outside of the sheet.');
			let row = rows.get(index);
			if (!row) rows.set(index, (row = { cells: new Map() }));
			return row;
		};
		let extended = 0;
		/** The records of the formula that array, table and string records belong to. */
		let formula: { op: number; data: Uint8Array }[] | undefined;
		const formulaBytes = (data: Uint8Array, at: number): { size: number; from: number } =>
			this.#version === 2 ? { size: data[at] ?? 0, from: at + 1 } : { size: u16(data, at), from: at + 2 };
		const convert = (data: Uint8Array, at: number): OldFormula => {
			const { size, from } = formulaBytes(data, at);
			return convertOldFormula(data.subarray(from), size, this.#version, scope) ?? UNDECODED;
		};
		const finish = (head: ByteWriter, { tokens, extra }: OldFormula): Uint8Array =>
			head.u16(tokens.length).bytes(tokens).bytes(extra).done();
		for (const { op, data } of records) {
			if (op === 0x0044) {
				extended = u16(data, 0);
				continue;
			}
			if (op === 0x0008 || op === 0x0208) {
				const index = u16(data, 0);
				rowAt(index).data = this.#row(op, data, styles);
				continue;
			}
			if ([0x0021, 0x0221, 0x0036, 0x0236, 0x0037, 0x0007, 0x0207].includes(op)) {
				if (!formula) continue;
				if (op === 0x0007) formula.push({ op: 0x0207, data: new ByteWriter().u16(data[0] ?? 0).bytes(data.subarray(1)).done() });
				else if (op === 0x0207) formula.push({ op, data });
				else {
					const head = new ByteWriter().bytes(data.subarray(0, 6));
					if (op === 0x0021) formula.push({ op: 0x0221, data: finish(head.u16(data[6] ?? 0).u32(0), convert(data, 7)) });
					else if (op === 0x0221) formula.push({ op, data: finish(head.u16(u16(data, 6)).u32(0), convert(data, 8)) });
					else if (op === 0x0236) formula.push({ op, data });
					// The table with one input cell says whether that cell takes a row.
					else if (op === 0x0036) formula.push({ op: 0x0236, data: head.u16((data[6] ? 1 : 0) | (data[7] ? 4 : 0)).bytes(data.subarray(8, 12)).u32(0).done() });
					else formula.push({ op: 0x0236, data: head.u16((data[6] ? 1 : 0) | 8).bytes(data.subarray(8, 16)).done() });
				}
				continue;
			}
			const simple = op <= 0x0006;
			if (!(simple ? op >= 1 : [0x0201, 0x0203, 0x0204, 0x0205, 0x0206, 0x0406, 0x027e, 0x007e].includes(op))) continue;
			if (op === 0x0006 && this.#version !== 2) continue;
			const at = simple ? 7 : 6;
			if (data.length < at) return corrupt('A cell record is damaged.');
			const [row, col] = [u16(data, 0), u16(data, 2)];
			if (col > MAX_COL) return corrupt('A cell is outside of the sheet.');
			const xf = simple ? styles.attributes(data[4]!, data[5]!, data[6]!, extended) : styles.xf(u16(data, 4));
			const head = new ByteWriter().u16(row).u16(col).u16(xf);
			const rest = data.subarray(at);
			const cell: { op: number; data: Uint8Array }[] = [];
			formula = undefined;
			const kind = simple ? op : op & 0xff;
			const need = (size: number): void => {
				if (rest.length < size) corrupt('A cell record is damaged.');
			};
			if (kind === 0x01) cell.push({ op: 0x0201, data: head.done() });
			else if (kind === 0x02) {
				need(2);
				cell.push({ op: 0x0203, data: head.f64(u16(rest, 0)).done() });
			} else if (kind === 0x03) {
				need(8);
				cell.push({ op: 0x0203, data: head.bytes(rest.subarray(0, 8)).done() });
			} else if (kind === 0x04) {
				const wide = !simple;
				const count = wide ? u16(rest, 0) : (rest[0] ?? 0);
				const from = wide ? 2 : 1;
				need(from + count);
				cell.push({ op: 0x0204, data: head.u16(count).bytes(rest.subarray(from, from + count)).done() });
			} else if (kind === 0x05) {
				need(2);
				cell.push({ op: 0x0205, data: head.bytes(rest.subarray(0, 2)).done() });
			} else if (kind === 0x7e) {
				need(4);
				cell.push({ op: 0x027e, data: head.bytes(rest.subarray(0, 4)).done() });
			} else {
				const flags = simple ? 9 : 10;
				need(flags + 1);
				head.bytes(rest.subarray(0, 8)).u16(simple ? rest[8]! : u16(rest, 8)).u32(0);
				cell.push({ op: 0x0006, data: finish(head, convert(rest, flags)) });
				formula = cell;
			}
			rowAt(row).cells.set(col, cell);
		}
		this.#writeRows(rows);
	}

	#writeRows(rows: ReadonlyMap<number, Row>): void {
		const order = [...rows].sort(([left], [right]) => left - right);
		const cols = order.flatMap(([, { cells }]) => (cells.size ? [Math.min(...cells.keys()), Math.max(...cells.keys()) + 1] : []));
		const used = cols.length > 0;
		this.#record(0x0200, words(
			used ? order[0]![0] : 0, used ? order.at(-1)![0] + 1 : 0,
			cols.reduce((least, col) => Math.min(least, col), used ? 256 : 0), cols.reduce((most, col) => Math.max(most, col), 0), 0,
		));
		for (let from = 0; from < order.length; ) {
			// Rows come in blocks of 32, each before its cells.
			const block = order[from]![0] >>> 5;
			let to = from;
			while (to < order.length && order[to]![0] >>> 5 === block) to++;
			const part = order.slice(from, to).map(([index, row]) => ({ index, row, cells: [...row.cells].sort(([a], [b]) => a - b) }));
			for (const { index, row, cells } of part) {
				const data = row.data ?? words(0, 0, 0, DEFAULT_HEIGHT | 0x8000, 0, 0, 0x0100, 15);
				const [first, last] = cells.length ? [cells[0]![0], cells.at(-1)![0] + 1] : [0, 0];
				this.#record(0x0208, new ByteWriter().u16(index).u16(first).u16(last).bytes(data.subarray(6)).done());
			}
			for (const { cells } of part) for (const [, list] of cells) for (const { op, data } of list) this.#record(op, data);
			from = to;
		}
	}

	#row(op: number, data: Uint8Array, styles: OldStyleMap): Uint8Array {
		const r = new ByteReader(data, 6);
		const height = r.u16();
		const out = new ByteWriter().bytes(new Uint8Array(6));
		if (op === 0x0208) {
			r.skip(4);
			const [flags, xf] = [r.u16(), r.u16()];
			return out.u16(height).u32(0).u16((flags & 0xff) | 0x0100).u16((flags & 0x80 ? styles.xf(xf & 0xfff) : 15) | (xf & 0x3000)).done();
		}
		const hidden = height === 0;
		let [flags, xf] = [0x0100 | (hidden ? 0x20 : height & 0x8000 ? 0 : 0x40), 15];
		// Byte 10 says whether the row has a format of its own.
		if (data[10] === 1 && data.length >= 18) {
			flags |= 0x80;
			xf = styles.attributes(data[13]!, data[14]!, data[15]!, u16(data, 16));
		}
		return out.u16(hidden ? DEFAULT_HEIGHT | 0x8000 : height).u32(0).u16(flags).u16(xf).done();
	}

	/** A chart with the records of Excel 5.0, or undefined for one that cannot be converted. */
	#chart(own: readonly OldRecord[], tab: number, styles: OldStyleMap): OldRecord[] | undefined {
		const links = own.filter(({ op }) => op === 0x0017);
		const context: OldChartContext = {
			font: styles.font,
			colored: (font, rgb) => this.#styles.coloredFont(font, rgb),
			index: (rgb) => this.#styles.colorIndex(rgb),
			format: styles.format,
			reference: (index, cells) => {
				const record = links[index - 1];
				const link = record && this.#link(record.data, tab);
				if (!link || (link.kind !== 'tab' && link.kind !== 'external')) return undefined;
				const single = cells[0] === cells[2] && cells[1] === cells[3] && cells[4] === cells[5];
				const [place, sheet] = link.kind === 'tab' ? [-1, link.tab] : [index, 0];
				const out = new ByteWriter().u8(single ? 0x3a : 0x3b).u16(place & 0xffff).bytes(new Uint8Array(8)).u16(sheet).u16(sheet);
				return (single ? out.bytes(cells.subarray(0, 2)).u8(cells[4]!) : out.bytes(cells.subarray(0, 6))).done();
			},
		};
		try {
			return convertOldChart(own, context).flatMap(({ op, data }) => (op !== 0x00a1 ? [{ op, data }] : data.length < 12 ? [] : [{ op, data: pageSetup(data) }]));
		} catch (error) {
			if (!(error instanceof XlsRefusal)) throw error;
			this.#lost.add('charts');
			return undefined;
		}
	}

	/** A chart has a list of links of its own, after its page settings. */
	#chartRecords(converted: readonly OldRecord[], own: readonly OldRecord[]): void {
		const at = converted.findIndex(({ op }) => op >= 0x1000 || op === 0x005d);
		for (const { op, data } of converted.slice(0, at)) this.#record(op, data);
		this.#links(own);
		for (const { op, data } of converted.slice(at)) this.#record(op, data);
	}

	#chartSheet(part: OldPart, tab: number, styles: OldStyleMap): void {
		const converted = this.#chart(part.records, tab, styles);
		if (!converted) return;
		this.#filled = true;
		this.#chartRecords(converted, part.records);
		this.#record(0x023e, words(0x00b6 | (tab === 0 ? 0x0600 : 0), 0, 0, 0, 0));
	}

	#objects(part: OldPart, styles: OldStyleMap, tab: number): void {
		const { records, charts } = part;
		let kept = false;
		for (const record of records) {
			const { op, data } = record;
			// Pictures and points of polygons follow their object.
			if (op === 0x007f || op === 0x00a9) {
				if (kept) this.#record(op, data);
				continue;
			}
			if (op !== 0x005d) continue;
			const own = charts.get(record);
			const isChart = own !== undefined || u16(data, 4) === 5;
			const chart = own && this.#chart(own, tab, this.#styles.add(own, records));
			const object = isChart && !chart ? undefined : convertOldObject(data, styles.font);
			kept = object !== undefined;
			if (!object) this.#lost.add(isChart ? 'charts' : 'drawings');
			else {
				this.#record(op, object.data);
				if (chart) {
					this.#record(0x0809, words(0x0500, OLD_KIND.chart, 0, 0));
					this.#chartRecords(chart, own!);
					this.#record(0x000a, new Uint8Array());
				}
				if (object.macro) {
					const macros = this.#macros.get(tab) ?? new Map<number, string>();
					this.#macros.set(tab, macros.set(u16(data, 6), this.#decoder.decode(object.macro)));
				}
			}
		}
	}

	#view(records: readonly OldRecord[], tab: number): void {
		const selected = tab === 0 ? 0x0600 : 0;
		const view = records.find(({ op }) => op === 0x003e || op === 0x023e);
		const out = new ByteWriter();
		if (view?.op === 0x003e) {
			// Formulas, grid lines, headings, frozen, zeros, and the colour of the grid.
			const flag = (at: number, bit: number): number => (view.data[at] ? bit : 0);
			out.u16(flag(0, 1) | flag(1, 2) | flag(2, 4) | flag(3, 0x108) | flag(4, 0x10) | flag(9, 0x20) | 0x80 | selected);
			out.bytes(view.data.subarray(5, 9)).bytes(view.data.subarray(10, 14));
		} else if (view) out.u16((u16(view.data, 0) & 0x01ff) | selected).bytes(view.data.subarray(2, 10));
		else out.u16(0x00b6 | selected).u16(0).u16(0).u32(0);
		if (out.length !== 10) corrupt('The window settings are damaged.');
		this.#record(0x023e, out.done());
		const pane = records.find(({ op }) => op === 0x0041);
		if (pane && pane.data.length >= 9) this.#record(0x0041, new ByteWriter().bytes(pane.data.subarray(0, 9)).u8(0).done());
		for (const { op, data } of records) if (op === 0x001d) this.#record(op, data);
	}
}
