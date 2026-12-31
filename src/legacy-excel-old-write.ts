/**
 * Writes a workbook of Excel 5.0/95 as one of Excel 2, 3 or 4. Excel 2 and 3 have one sheet in a
 * file. Excel 4 has workbooks too, in which each sheet keeps fonts, formats, links and names of
 * its own.
 *
 * @module legacy-excel-old-write
 */
import { Biff5Losses, type XlsBiff5Loss } from './legacy-excel-biff5-losses.js';
import type { XlsBiff5Options } from './legacy-excel-biff5-write.js';
import { OLD_KIND, type OldVersion } from './legacy-excel-old-records.js';
import { chartParts, oldChartPage, writeOldChart } from './legacy-excel-old-write-charts.js';
import { writeOldFormula, type OldTarget } from './legacy-excel-old-write-formulas.js';
import { drawnParts, writeOldObjects, type DrawnRecord } from './legacy-excel-old-write-objects.js';
import { OldStyleWriter, type DrawnUse } from './legacy-excel-old-write-styles.js';
import { ByteWriter, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader, joinedData, readXlsRecords } from './legacy-excel-workbook-records.js';

export interface XlsOldBiffOptions extends XlsBiff5Options {
	/** Zero-based position of the worksheet to write alone. */
	sheet?: number;
}

export interface OldWriteResult {
	bytes: Uint8Array;
	lost: XlsBiff5Loss[];
}

const BOF = 0x0809;
const EOF = 0x000a;
const NAME = 0x0018;
const EXTERNSHEET = 0x0017;
const EXTERNNAME = 0x0023;
const BOFS: Readonly<Record<OldVersion, number>> = { 2: 0x0009, 3: 0x0209, 4: 0x0409 };
/** Settings of a sheet with the same layout in all versions, in the order of a file. */
const FIRST = [0x000d, 0x000c, 0x000f, 0x0011, 0x0010, 0x005f];
const PAGE = [0x002a, 0x002b, 0x001b, 0x001a, 0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029];
const GLOBAL = [0x0040, 0x008d, 0x0022, 0x000e];
/** Records that Excel 2 does not have. */
const LATER = new Set([0x005f, 0x0080, 0x0081, 0x0082, 0x0083, 0x0084, 0x008d, 0x0063]);
const MAX_TEXT = 255;
/** Built-in names by number; Excel 2 writes them in full. */
const BUILTIN = ['Consolidate_Area', 'Auto_Open', 'Auto_Close', 'Extract', 'Database', 'Criteria', 'Print_Area', 'Print_Titles', 'Recorder', 'Data_Form', 'Auto_Activate', 'Auto_Deactivate'];
const LOST: Readonly<Record<number, string>> = { 0x009d: 'filters', 0x00ae: 'scenarios', 0x00b0: 'pivot tables', 0x00dc: 'query tables' };
/** `VBA`, dialog and Excel 4 macro sheets have no form here. */
const WORKSHEET = 0;
const CHART_SHEET = 2;
const OBJ = 0x005d;
/** Sheets that are left out. */
const ABSENT = ['chart sheets', 'other sheets', 'macro and dialog sheets'];

interface Part {
	name: Uint8Array;
	type: number;
	hidden: boolean;
	records: DrawnRecord[];
	/** The records of the charts on the sheet, by the `OBJ` record that they follow. */
	charts: Map<XlsRec, DrawnRecord[]>;
}

interface Name {
	flags: number;
	key: number;
	text: Uint8Array;
	/** One-based position of the sheet that the name belongs to. */
	tab: number;
	size: number;
	tokens: Uint8Array;
	/** The sheet that has it here, or undefined for one that each sheet repeats. */
	owner?: number;
}

const words = (...values: number[]): Uint8Array => values.reduce((out, value) => out.u16(value), new ByteWriter()).done();
const u16 = (data: Uint8Array, at: number): number => (data[at] ?? 0) | ((data[at + 1] ?? 0) << 8);
const short = (text: Uint8Array): Uint8Array => new ByteWriter().u8(Math.min(text.length, MAX_TEXT)).bytes(text.subarray(0, MAX_TEXT)).done();
const same = (left: Uint8Array, right: Uint8Array): boolean => left.length === right.length && left.every((value, i) => value === right[i]);

/** The records of a substream, and those of the charts on it. */
function outer(bytes: Uint8Array, start: number): Pick<Part, 'records' | 'charts'> {
	const records: DrawnRecord[] = [];
	const charts: Part['charts'] = new Map();
	let depth = 0;
	for (const record of readXlsRecords(bytes, start)) {
		if (record.opcode === BOF) {
			if (depth++ === 1 && records.at(-1)) charts.set(records.at(-1)!, []);
			continue;
		}
		if (record.opcode === EOF) {
			if (--depth <= 0) return { records, charts };
			continue;
		}
		const own = { op: record.opcode, data: joinedData(record), first: record.data.length };
		if (depth === 1) records.push(own);
		else if (depth === 2) charts.get(records.at(-1)!)?.push(own);
	}
	return refuse('malformed-records');
}

/** The links and names of one sheet. */
class SheetLinks implements OldTarget {
	readonly #entries: { key: string; text: Uint8Array; names: { key: string; data: Uint8Array }[]; cells: XlsRec[] }[] = [];
	readonly #names: number[] = [];
	readonly #source: { data: Uint8Array; names: Uint8Array[]; cells: XlsRec[] }[] = [];

	constructor(
		private readonly book: OldWorkbookWriter,
		private readonly tab: number,
		records: readonly XlsRec[],
		/** The links of a chart, which name its own sheet too. */
		private readonly inChart = false,
	) {
		for (const record of records) {
			if (record.op === EXTERNSHEET) this.#source.push({ data: record.data, names: [], cells: [] });
			else if (record.op === EXTERNNAME) this.#source.at(-1)?.names.push(record.data);
			else if (record.op === 0x0059 || record.op === 0x005a) this.#source.at(-1)?.cells.push(record);
		}
	}

	#entry(key: string, text: Uint8Array, cells: XlsRec[] = []): number {
		const known = this.#entries.findIndex((entry) => entry.key === key);
		return known < 0 ? this.#entries.push({ key, text, names: [], cells }) : known + 1;
	}

	sheet(tab: number): number | undefined {
		if (tab === this.tab) return this.inChart ? this.#entry('own', Uint8Array.of(2)) : 0;
		const name = this.book.linkedSheet(tab);
		return name && this.#entry(`sheet ${tab}`, Uint8Array.of(1, 9, ...name));
	}

	external(index: number): number | undefined {
		const link = this.#source[index - 1];
		const text = link && this.book.file(link.data);
		// The values of another workbook are kept since Excel 3.
		return text && this.#entry(`file ${index}`, text, this.book.version > 2 ? link.cells : []);
	}

	name(index: number): { link: number; name: number } | undefined {
		const name = this.book.names[index - 1];
		if (!name) return undefined;
		if (name.owner === undefined || name.owner === this.tab) return { link: 0, name: this.own(index) };
		const link = this.sheet(name.owner);
		if (!link) return undefined;
		this.book.use(name.owner, index);
		return { link, name: this.#external(link, `own ${index}`, () => this.#externalName(0, this.book.nameText(name))) };
	}

	/** Position of a name that this sheet has itself. */
	own(index: number): number {
		const known = this.#names.indexOf(index);
		return known < 0 ? this.#names.push(index) : known + 1;
	}

	externalName(index: number, position: number): { link: number; name: number } | undefined {
		const link = this.#source[index - 1];
		const data = link?.names[position - 1];
		if (!data) return undefined;
		// Add-in functions are in a list of their own.
		const addin = link.data[0] === 1 && link.data[1] === 0x3a;
		if (addin && this.book.version === 2) return undefined;
		const entry = addin ? this.#entry(`file ${index}`, Uint8Array.of(0x3a)) : this.external(index);
		if (!entry) return undefined;
		const text = data.subarray(7, 7 + (data[6] ?? 0));
		return { link: entry, name: this.#external(entry, String(position), () => this.#externalName(u16(data, 0), text)) };
	}

	#external(link: number, key: string, data: () => Uint8Array): number {
		const { names } = this.#entries[link - 1]!;
		const known = names.findIndex((name) => name.key === key);
		return known < 0 ? names.push({ key, data: data() }) : known + 1;
	}

	#externalName(flags: number, text: Uint8Array): Uint8Array {
		const out = new ByteWriter();
		return (this.book.version === 2 ? out : out.u16(flags)).bytes(short(text)).done();
	}

	records(): XlsRec[] {
		const names: XlsRec[] = [];
		// A definition can need more names, which follow.
		for (let i = 0; i < this.#names.length; i++) {
			const name = this.book.names[this.#names[i]! - 1]!;
			names.push(this.book.nameRecord(name, this));
		}
		return [
			...(this.#entries.length ? [rec(0x0016, words(this.#entries.length))] : []),
			...this.#entries.flatMap(({ text, names: list, cells }) => [
				rec(EXTERNSHEET, short(text)),
				...list.map(({ data }) => rec(this.book.version === 2 ? EXTERNNAME : 0x0223, data)),
				...cells,
			]),
			...names,
		];
	}
}

class OldWorkbookWriter {
	readonly losses = new Biff5Losses();
	readonly names: Name[] = [];
	readonly #globals: XlsRec[];
	readonly #parts: Part[];
	/** Positions of the sheets that are written. */
	readonly #tabs: number[];
	readonly #links = new Map<number, SheetLinks>();

	constructor(
		stream: Uint8Array,
		readonly version: OldVersion,
		sheet: number | undefined,
	) {
		if (u16(stream, 0) !== BOF || u16(stream, 4) !== 0x0500) refuse('unsupported-model');
		this.#globals = outer(stream, 0).records;
		if (this.#globals.some(({ op }) => op === 0x002f)) refuse('encrypted');
		this.#parts = this.#globals.filter(({ op, data }) => op === 0x0085 && data.length > 7).map(({ data }) => {
			const { records, charts } = outer(stream, viewOf(data).getUint32(0, true));
			return { name: data.subarray(7, 7 + data[6]!), type: data[5]!, hidden: (data[4]! & 3) !== 0, records, charts };
		});
		const kinds = (...types: number[]): number[] => this.#parts.flatMap(({ type }, tab) => (types.includes(type) ? [tab] : []));
		const worksheets = kinds(WORKSHEET);
		if (sheet !== undefined && !worksheets.includes(sheet)) refuse('not-a-worksheet');
		const active = u16(this.#globals.find(({ op }) => op === 0x003d)?.data ?? new Uint8Array(), 10);
		const one = version < 4 ? (sheet ?? (worksheets.includes(active) ? active : worksheets[0])) : sheet;
		if (!worksheets.length) refuse('no-worksheets');
		this.#tabs = one === undefined ? kinds(WORKSHEET, CHART_SHEET).filter((tab) => this.#parts[tab]!.type === WORKSHEET || this.#canChart(tab)) : [one];
		this.#parts.forEach(({ type }, tab) => {
			if (!this.#tabs.includes(tab)) this.losses.add(ABSENT[type === CHART_SHEET ? 0 : type === WORKSHEET ? 1 : 2]!, 1, tab);
		});
		this.#readNames();
	}

	#readNames(): void {
		for (const { op, data } of this.#globals) {
			if (op !== NAME) continue;
			if (data.length < 14) refuse('malformed-records');
			const [size, tab, count] = [u16(data, 4), u16(data, 8), data[3]!];
			const tokens = data.subarray(14 + count);
			const name: Name = { flags: u16(data, 0), key: data[2]!, text: data.subarray(14, 14 + count), tab, size, tokens };
			const r = new ByteReader(tokens);
			// A name goes to the sheet that it belongs to, or whose cells it stands for.
			const token = r.u8() & 0x1f;
			if (tab) name.owner = tab - 1;
			else if ((token === 0x1a || token === 0x1b) && u16(tokens, 1) & 0x8000 && u16(tokens, 11) === u16(tokens, 13)) name.owner = u16(tokens, 11);
			if (name.owner !== undefined && !this.#tabs.includes(name.owner)) delete name.owner;
			this.names.push(name);
		}
	}

	tabOf(name: Uint8Array): number {
		return this.#parts.findIndex((part) => same(part.name, name));
	}

	/** The name of another sheet of an Excel 4 workbook. */
	linkedSheet(tab: number): Uint8Array | undefined {
		return this.#tabs.length > 1 && this.#tabs.includes(tab) ? this.#parts[tab]!.name : undefined;
	}

	/** The text of a link to a file. Files of Excel 2 and 3 have one sheet, named as the file. */
	file(data: Uint8Array): Uint8Array | undefined {
		const text = data.subarray(1, 1 + (data[0] ?? 0));
		if (text.length < 2 || (text[0]! <= 4 && text[0] !== 1)) return undefined;
		const [open, close] = [text.indexOf(0x5b), text.indexOf(0x5d)];
		if (open < 0 || close < open || this.version === 4) return text;
		const file = text.subarray(open + 1, close);
		const dot = file.lastIndexOf(0x2e);
		const lower = (bytes: Uint8Array): Uint8Array => bytes.map((value) => (value >= 0x41 && value <= 0x5a ? value + 32 : value));
		if (!same(lower(dot > 0 ? file.subarray(0, dot) : file), lower(text.subarray(close + 1)))) return undefined;
		return Uint8Array.of(...text.subarray(0, open), ...file);
	}

	nameText(name: Name): Uint8Array {
		const builtin = name.flags & 0x20 ? BUILTIN[name.text[0] ?? 255] : undefined;
		return builtin ? Uint8Array.from(builtin, (char) => char.charCodeAt(0)) : name.text;
	}

	/** Another sheet refers to a name of this one. */
	use(tab: number, index: number): void {
		this.#links.get(tab)?.own(index);
	}

	nameRecord(name: Name, target: OldTarget): XlsRec {
		const formula = name.size ? writeOldFormula(name.tokens, name.size, this.version, target, { inName: true }) : { tokens: new Uint8Array(), extra: new Uint8Array() };
		if (!formula) this.losses.add('definitions of names');
		const { tokens, extra } = formula ?? { tokens: Uint8Array.of(0x1c, 0x2a), extra: new Uint8Array() };
		const out = new ByteWriter();
		if (this.version === 2) {
			const text = this.nameText(name);
			const macro = name.flags & 0x08;
			out.u8((macro ? 0x02 : 0) | (name.flags & 0x10 ? 0x04 : 0)).u8(macro ? (name.flags & 0x02 ? 1 : 2) : 0).u8(name.key).u8(text.length).u8(tokens.length);
			// The size of the definition is repeated at its end.
			return rec(NAME, out.bytes(text).bytes(tokens).u8(tokens.length).bytes(extra).done());
		}
		return rec(0x0218, out.u16(name.flags & 0x3f).u8(name.key).u8(name.text.length).u16(tokens.length).bytes(name.text).bytes(tokens).bytes(extra).done());
	}

	run(): Uint8Array {
		for (const tab of this.#tabs) this.#links.set(tab, new SheetLinks(this, tab, this.#parts[tab]!.records));
		const shared = this.version > 2 ? new OldStyleWriter(this.version, this.#globals, new Set(this.#tabs.flatMap((tab) => [...usedFormats(this.#parts[tab]!.records)])), this.losses, this.#tabs.length > 1, this.#drawn()) : undefined;
		const first = this.#tabs.find((tab) => this.#parts[tab]!.type === WORKSHEET)!;
		// Names that no formula uses are on the sheet that they belong to.
		this.names.forEach((name, index) => {
			const links = this.#links.get(name.owner ?? first)!;
			if (name.tab && name.owner === undefined) return;
			links.own(index + 1);
		});
		const sheets = this.#tabs.map((tab) => (this.#parts[tab]!.type === WORKSHEET ? new OldSheetWriter(this, this.#parts[tab]!, tab, this.#links.get(tab)!, this.#globals, shared) : undefined));
		// The cells come first, so that the lists of links and names are complete.
		const bodies = sheets.map((sheet) => sheet?.cells());
		const streams = sheets.map((sheet, i) =>
			serialize(sheet ? [rec(BOFS[this.version], bof(this.version, OLD_KIND.sheet)), ...sheet.records(bodies[i]!), rec(EOF, [])] : this.chart(this.#parts[this.#tabs[i]!]!.records, this.#tabs[i]!, shared!)),
		);
		return streams.length > 1 ? this.#workbook(streams) : streams[0]!;
	}

	/** Whether a chart sheet has a form in Excel 4. The styles do not matter for that. */
	#canChart(tab: number): boolean {
		try {
			writeOldChart(this.#parts[tab]!.records, this.version, { font: (index) => index, format: () => 0, rgb: () => 0, link: () => 1, lose: () => undefined });
			return true;
		} catch (error) {
			if (error instanceof XlsRefusal) return false;
			throw error;
		}
	}

	/** Fonts, colours and number formats of the drawings and charts that are written. */
	#drawn(): DrawnUse {
		const [fonts, colors, codes, shades] = [new Set<number>(), new Set<number>(), new Set<number>(), new Set<string>()];
		const add = (records: readonly DrawnRecord[], chart: boolean): void => {
			const own = drawnParts(records, this.version);
			own.fonts.forEach((font) => fonts.add(font));
			// Lines and fills in a chart have their colours in full.
			if (!chart) own.colors.forEach((color) => colors.add(color));
			const parts = chart ? chartParts(records) : { fonts: [], formats: [], colors: [] };
			parts.fonts.forEach((font) => fonts.add(font));
			parts.formats.forEach((format) => codes.add(format));
			parts.colors.forEach((color) => shades.add(color));
		};
		for (const tab of this.#tabs) {
			const { records, charts, type } = this.#parts[tab]!;
			add(records, type === CHART_SHEET);
			for (const chart of charts.values()) add(chart, true);
		}
		return { fonts, colors, codes, shades };
	}

	/** A chart from `BOF` to `EOF`, with the fonts, number formats and links that it uses. */
	chart(records: readonly DrawnRecord[], tab: number, styles: OldStyleWriter): XlsRec[] {
		const links = new SheetLinks(this, tab, records, true);
		const body = writeOldChart(records, this.version, {
			font: (index) => styles.font(index),
			format: (id) => styles.code(id),
			rgb: (index) => styles.rgb(index),
			link: (index, sheet) => (index > 0 ? links.external(index) : links.sheet(sheet)),
			lose: (part) => this.losses.add(part, 1, tab),
		});
		return [
			rec(BOFS[this.version], bof(this.version, OLD_KIND.chart)),
			...oldChartPage(records, this.version),
			...styles.shared(),
			...links.records(),
			...body,
			rec(EOF, []),
		];
	}

	/** Excel 4 finds the sheets through their names, their places and the windows that show them, which count from 1. */
	#workbook(streams: readonly Uint8Array[]): Uint8Array {
		const parts = this.#tabs.map((tab) => this.#parts[tab]!);
		const pick = (...ops: number[]): XlsRec[] => ops.flatMap((op) => this.#globals.filter((record) => record.op === op).slice(0, 1));
		const window = pick(0x003d)[0]?.data ?? new Uint8Array();
		const [left, top, width, height] = [0, 2, 4, 6].map((at) => u16(window, at));
		const frame = (hidden: boolean): XlsRec => rec(0x003d, new ByteWriter().u16(left!).u16(top!).u16(width || 14940).u16(height || 9150).u8(hidden ? 1 : 0).u8(0).done());
		const active = this.#tabs.indexOf(u16(window, 10));
		const order = parts.map((_, i) => i).sort((a, b) => Number(b === active) - Number(a === active) || a - b);
		const codePage = pick(0x0042);
		const list = parts.map(({ name }) => rec(0x0085, short(name)));
		const windows = [...order.flatMap((i) => [rec(0x0038, words(i + 1, parts[i]!.type === CHART_SHEET ? OLD_KIND.chart : OLD_KIND.sheet)), frame(parts[i]!.hidden)]), rec(0x0038, words(0, OLD_KIND.workspace)), frame(false)];
		const about = [...windows, ...pick(0x0012, 0x0019, 0x0013)];
		const start = serialize([rec(BOFS[4], bof(4, OLD_KIND.workspace)), ...codePage]);
		const middle = serialize([...about, ...list]);
		const out = new ByteWriter().bytes(start).u16(0x008e).u16(4).u32(start.length + 8 + middle.length).bytes(middle);
		streams.forEach((stream, i) => {
			const title = short(parts[i]!.name);
			out.u16(0x008f).u16(4 + title.length).u32(stream.length).bytes(title).bytes(stream);
		});
		return out.u16(EOF).u16(0).done();
	}
}

const bof = (version: OldVersion, kind: number): Uint8Array => (version === 2 ? words(0, kind) : words(0, kind, 0));

/** Records of Excel 2 to 4 have up to 2080 bytes. Longer ones continue. */
function serialize(records: readonly XlsRec[]): Uint8Array {
	const out = new ByteWriter();
	for (const { op, data } of records) {
		for (let at = 0; at === 0 || at < data.length; at += 2080) {
			const part = data.subarray(at, at + 2080);
			out.u16(at ? 0x003c : op).u16(part.length).bytes(part);
		}
	}
	return out.done();
}

function usedFormats(records: readonly XlsRec[]): Set<number> {
	const used = new Set<number>([15]);
	for (const { op, data } of records) {
		if ([0x0201, 0x0203, 0x0204, 0x0205, 0x0006, 0x027e, 0x00d6].includes(op)) used.add(u16(data, 4));
		else if (op === 0x00bd) for (let at = 4; at + 6 < data.length; at += 6) used.add(u16(data, at));
		else if (op === 0x00be) for (let at = 4; at + 2 < data.length; at += 2) used.add(u16(data, at));
		else if (op === 0x0208 && data[12]! & 0x80) used.add(u16(data, 14) & 0xfff);
		else if (op === 0x007d) used.add(u16(data, 6));
	}
	return used;
}

class OldSheetWriter {
	readonly #styles: OldStyleWriter;
	readonly #version: OldVersion;
	/** Formula and first cell of the shared formulas, by that cell. */
	readonly #shared = new Map<string, { size: number; tokens: Uint8Array }>();
	/** Arrays and data tables that cannot be written, by their first cell. */
	readonly #plain = new Set<string>();
	#extended = -1;

	constructor(
		private readonly book: OldWorkbookWriter,
		private readonly part: Part,
		private readonly tab: number,
		private readonly links: SheetLinks,
		private readonly globals: readonly XlsRec[],
		styles: OldStyleWriter | undefined,
	) {
		this.#version = book.version;
		this.#styles = styles ?? new OldStyleWriter(book.version, globals, usedFormats(part.records), book.losses);
		if (book.version === 2) {
			if (part.charts.size) this.#lose('charts', part.charts.size);
			const objects = part.records.filter(({ op }) => op === OBJ).length - part.charts.size;
			if (objects > 0) this.#lose('drawings, pictures and controls', objects);
		}
		for (const { op } of part.records) if (LOST[op]) this.#lose(LOST[op]);
		if (part.hidden && book.version < 4) this.#lose('hidden sheets');
	}

	#lose(what: string, count = 1): void {
		this.book.losses.add(what, count, this.tab);
	}

	/** Position, format and, in Excel 2, the attributes of a cell. */
	#head(row: number, col: number, xf: number): { before: XlsRec[]; head: ByteWriter } {
		const head = new ByteWriter().u16(row).u16(col);
		if (this.#version > 2) return { before: [], head: head.u16(this.#styles.xf(xf)) };
		const attributes = this.#styles.attributes(xf);
		for (const value of attributes) head.u8(value);
		const place = this.#styles.xf(xf);
		// Formats past 62 are in a record before the cell.
		if ((attributes[0] & 0x3f) !== 0x3f || place === this.#extended) return { before: [], head };
		this.#extended = place;
		return { before: [rec(0x0044, words(place))], head };
	}

	#cell(kind: number, row: number, col: number, xf: number, write: (out: ByteWriter) => void): XlsRec[] {
		const { before, head } = this.#head(row, col, xf);
		write(head);
		return [...before, rec(this.#version === 2 ? kind : kind | 0x0200, head.done())];
	}

	#text(row: number, col: number, xf: number, text: Uint8Array): XlsRec[] {
		if (text.length > MAX_TEXT) this.#lose('text past 255 characters');
		const kept = text.subarray(0, MAX_TEXT);
		return this.#cell(0x04, row, col, xf, (out) => void (this.#version === 2 ? out.u8(kept.length) : out.u16(kept.length)).bytes(kept));
	}

	#number(row: number, col: number, xf: number, value: Uint8Array): XlsRec[] {
		return this.#cell(0x03, row, col, xf, (out) => void out.bytes(value));
	}

	#rk(row: number, col: number, xf: number, raw: number): XlsRec[] {
		if (this.#version > 2) return this.#cell(0x7e, row, col, xf, (out) => void out.u32(raw >>> 0));
		const value = new DataView(new ArrayBuffer(8));
		if (raw & 2) value.setFloat64(0, (raw | 0) >> 2, true);
		else value.setUint32(4, raw & 0xfffffffc, true);
		if (raw & 1) value.setFloat64(0, value.getFloat64(0, true) / 100, true);
		return this.#number(row, col, xf, new Uint8Array(value.buffer));
	}

	/** Records of the rows and cells. */
	cells(): XlsRec[] {
		const { records } = this.part;
		this.#readShared();
		const out: XlsRec[] = [];
		for (let i = 0; i < records.length; i++) {
			const { op, data } = records[i]!;
			const [row, col, xf] = [u16(data, 0), u16(data, 2), u16(data, 4)];
			if (op === 0x0208) out.push(this.#row(data));
			else if (op === 0x0201) out.push(...this.#cell(0x01, row, col, xf, () => undefined));
			else if (op === 0x0203) out.push(...this.#number(row, col, xf, data.subarray(6, 14)));
			else if (op === 0x027e) out.push(...this.#rk(row, col, xf, viewOf(data).getInt32(6, true)));
			else if (op === 0x0205) out.push(...this.#cell(0x05, row, col, xf, (head) => void head.u8(data[6]!).u8(data[7]!)));
			else if (op === 0x0204 || op === 0x00d6) {
				const count = u16(data, 6);
				if (op === 0x00d6) this.#lose('formats of parts of a text');
				out.push(...this.#text(row, col, xf, data.subarray(8, 8 + count)));
			} else if (op === 0x00be) for (let at = 4, c = col; at + 2 < data.length; at += 2) out.push(...this.#cell(0x01, row, c++, u16(data, at), () => undefined));
			else if (op === 0x00bd) for (let at = 4, c = col; at + 6 < data.length; at += 6) out.push(...this.#rk(row, c++, u16(data, at), viewOf(data).getInt32(at + 2, true)));
			else if (op === 0x0006) out.push(...this.#formula(data, records, i));
		}
		return out;
	}

	#readShared(): void {
		let owner = '';
		for (const { op, data } of this.part.records) {
			if (op === 0x0006) owner = `${u16(data, 0)},${u16(data, 2)}`;
			else if (op === 0x04bc) this.#shared.set(owner, { size: u16(data, 8), tokens: data.subarray(10) });
			else if (op === 0x0221 && !this.#arrayFormula(data)) {
				this.#lose('formulas, only their results kept');
				this.#plain.add(owner);
			}
		}
	}

	#arrayFormula(data: Uint8Array): ReturnType<typeof writeOldFormula> {
		return writeOldFormula(data.subarray(14), u16(data, 12), this.#version, this.links);
	}

	#formula(data: Uint8Array, records: readonly XlsRec[], index: number): XlsRec[] {
		if (data.length < 22) refuse('malformed-records');
		const [row, col, xf, size] = [u16(data, 0), u16(data, 2), u16(data, 4), u16(data, 20)];
		let tokens = data.subarray(22);
		let length = size;
		let at: readonly [number, number] | undefined;
		let plain = false;
		if (size >= 4 && (tokens[0] === 0x01 || tokens[0] === 0x02)) {
			const owner = `${u16(tokens, 1)},${u16(tokens, 3)}`;
			const shared = this.#shared.get(owner);
			plain = this.#plain.has(owner);
			if (shared) [tokens, length, at] = [shared.tokens, shared.size, [row, col]];
		}
		const more: XlsRec[] = [];
		let string: Uint8Array | undefined;
		for (let next = index + 1; next < records.length && [0x04bc, 0x0221, 0x0236, 0x0207].includes(records[next]!.op); next++) {
			const item = records[next]!;
			if (item.op === 0x0207) string = item.data.subarray(2, 2 + u16(item.data, 0));
			else if (item.op === 0x0221 && !plain) more.push(this.#array(item.data));
			else if (item.op === 0x0236) more.push(this.#table(item.data));
		}
		// Excel 5.0/95 had no form for the formula either.
		if (length === 2 && tokens[0] === 0x1c && tokens[1] === 0x2a) plain = true;
		const formula = plain ? undefined : writeOldFormula(tokens, length, this.#version, this.links, at ? { at } : {});
		if (!formula) {
			if (!plain) this.#lose('formulas, only their results kept');
			return this.#result(row, col, xf, data, string);
		}
		const { before, head } = this.#head(row, col, xf);
		const flags = u16(data, 14) & 3;
		head.bytes(data.subarray(6, 14));
		if (this.#version === 2) head.u8(flags).u8(formula.tokens.length);
		else head.u16(flags).u16(formula.tokens.length);
		head.bytes(formula.tokens).bytes(formula.extra);
		const op = { 2: 0x0006, 3: 0x0206, 4: 0x0406 }[this.#version];
		const kept = string?.subarray(0, MAX_TEXT);
		const text = kept && (this.#version === 2 ? rec(0x0007, short(kept)) : rec(0x0207, new ByteWriter().u16(kept.length).bytes(kept).done()));
		return [...before, rec(op, head.done()), ...more, ...(text ? [text] : [])];
	}

	/** The stored result of a formula as an ordinary cell. */
	#result(row: number, col: number, xf: number, data: Uint8Array, string: Uint8Array | undefined): XlsRec[] {
		if (data[12] !== 0xff || data[13] !== 0xff) return this.#number(row, col, xf, data.subarray(6, 14));
		if (data[6] === 1 || data[6] === 2) return this.#cell(0x05, row, col, xf, (out) => void out.u8(data[8]!).u8(data[6] === 2 ? 1 : 0));
		return this.#text(row, col, xf, data[6] === 0 && string ? string : new Uint8Array());
	}

	#array(data: Uint8Array): XlsRec {
		const { tokens, extra } = this.#arrayFormula(data)!;
		const out = new ByteWriter().bytes(data.subarray(0, 6));
		if (this.#version === 2) out.u8(u16(data, 6) & 3).u8(tokens.length);
		else out.u16(u16(data, 6) & 3).u16(tokens.length);
		return rec(this.#version === 2 ? 0x0021 : 0x0221, out.bytes(tokens).bytes(extra).done());
	}

	#table(data: Uint8Array): XlsRec {
		if (this.#version > 2) return rec(0x0236, data.slice(0, 16));
		const flags = u16(data, 6);
		const out = new ByteWriter().bytes(data.subarray(0, 6)).u8(flags & 1);
		// The table with one input cell says whether that cell takes a row.
		if (flags & 8) return rec(0x0037, out.u8(0).bytes(data.subarray(8, 16)).done());
		return rec(0x0036, out.u8(flags & 4 ? 1 : 0).bytes(data.subarray(8, 12)).done());
	}

	#row(data: Uint8Array): XlsRec {
		const [flags, xf] = [u16(data, 12), u16(data, 14)];
		const own = (flags & 0x80) !== 0;
		if (this.#version > 2) {
			const out = new ByteWriter().bytes(data.subarray(0, 8)).u32(0).u16((flags & 0xff) | 0x0100);
			return rec(0x0208, out.u16(own ? this.#styles.xf(xf & 0xfff) | (xf & 0x3000) : 15).done());
		}
		if (flags & 7) this.#lose('outlines');
		const height = flags & 0x20 ? 0 : (u16(data, 6) & 0x7fff) | (flags & 0x40 ? 0 : 0x8000);
		const out = new ByteWriter().bytes(data.subarray(0, 6)).u16(height).u16(0).u8(own ? 1 : 0).u16(0);
		if (own) {
			for (const value of this.#styles.attributes(xf & 0xfff)) out.u8(value);
			out.u16(this.#styles.xf(xf & 0xfff));
		}
		return rec(0x0008, out.done());
	}

	#columns(): XlsRec[] {
		const list = this.part.records.filter(({ op, data }) => op === 0x007d && data.length >= 10);
		if (this.#version > 2) return list.map(({ data }) => rec(0x007d, words(u16(data, 0), Math.min(255, u16(data, 2)), u16(data, 4), this.#styles.xf(u16(data, 6)), u16(data, 8), 0)));
		if (list.some(({ data }) => u16(data, 8) & 0x0700)) this.#lose('outlines');
		const widths: XlsRec[] = [];
		const formats: XlsRec[] = [];
		for (const { data } of list) {
			const [first, last] = [u16(data, 0), Math.min(255, u16(data, 2))];
			if (first > last) continue;
			widths.push(rec(0x0024, new ByteWriter().u8(first).u8(last).u16(u16(data, 8) & 1 ? 0 : u16(data, 4)).done()));
			const out = new ByteWriter().u16(first).u16(last + 1);
			for (let col = first; col <= last; col++) for (const value of this.#styles.attributes(u16(data, 6))) out.u8(value);
			formats.push(rec(0x0020, out.done()));
		}
		return [...widths, ...formats];
	}

	#pick(from: readonly XlsRec[], order: readonly number[]): XlsRec[] {
		return order.flatMap((op) => (this.#version === 2 && LATER.has(op) ? [] : from.filter((record) => record.op === op)));
	}

	#page(): XlsRec[] {
		const { records } = this.part;
		const setup = records.find(({ op }) => op === 0x00a1)?.data;
		if (!setup) return [];
		if (this.#version === 4) return [rec(0x00a1, setup.slice(0, 12))];
		const flags = u16(setup, 10);
		// Without a printer the paper, scale and orientation have no values.
		if (!(flags & 4) && (u16(setup, 0) !== 1 || u16(setup, 2) !== 100 || !(flags & 2))) this.#lose('paper, scale and orientation of the page');
		return [];
	}

	#view(): XlsRec[] {
		const out: XlsRec[] = [];
		for (const { op, data } of this.part.records) {
			if (op === 0x023e && this.#version > 2) out.push(rec(op, data.slice(0, 10)));
			else if (op === 0x023e) {
				const flags = u16(data, 0);
				const bits = [0, 1, 2, 3, 4].map((bit) => (flags >>> bit) & 1);
				out.push(rec(0x003e, new ByteWriter().bytes(Uint8Array.from(bits)).u16(u16(data, 2)).u16(u16(data, 4)).u8((flags >>> 5) & 1).bytes(data.slice(6, 10)).done()));
			} else if (op === 0x0041) out.push(rec(op, data.slice(0, this.#version === 2 ? 9 : 10)));
			else if (op === 0x001d || (op === 0x00a0 && this.#version === 4)) out.push(rec(op, data));
		}
		return out;
	}

	/** The settings of a consolidation. Its sources name the sheet of this file with a mark. */
	#consolidation(): XlsRec[] {
		return this.part.records.flatMap(({ op, data }) => {
			if (op === 0x0050) return [rec(op, data)];
			if (op !== 0x0051 && op !== 0x0052) return [];
			const at = op === 0x0051 ? 6 : 1 + data[0]!;
			const text = data.subarray(at + 1, at + 1 + (data[at] ?? 0));
			let place: Uint8Array | undefined;
			if (text[0] === 2) {
				const wanted = text.subarray(1);
				const tab = wanted.length ? this.book.tabOf(wanted) : this.tab;
				if (tab === this.tab) place = Uint8Array.of(2);
				else {
					const name = this.book.linkedSheet(tab);
					place = name && Uint8Array.of(1, 9, ...name);
				}
			} else place = this.book.file(short(text));
			if (place) return [rec(op, new ByteWriter().bytes(data.subarray(0, at)).bytes(short(place)).done())];
			this.#lose('sources of a consolidation');
			return [];
		});
	}

	/** The drawings and charts. Excel 2 has none on a sheet. */
	#objects(): XlsRec[] {
		if (this.#version === 2) return [];
		const chart = (object: XlsRec): XlsRec[] | undefined => {
			const own = this.part.charts.get(object);
			try {
				return own && this.book.chart(own, this.tab, this.#styles);
			} catch (error) {
				if (error instanceof XlsRefusal) return undefined;
				throw error;
			}
		};
		const styles = { font: (index: number) => this.#styles.font(index), color: (index: number) => this.#styles.color(index) };
		return writeOldObjects(this.part.records, this.#version, styles, chart, (part) => this.#lose(part));
	}

	/** The whole sheet between its first and last record. */
	records(cells: readonly XlsRec[]): XlsRec[] {
		const { records } = this.part;
		const { globals } = this;
		const old = this.#version === 2;
		const find = (op: number): Uint8Array | undefined => records.find((record) => record.op === op)?.data;
		const height = find(0x0225);
		const settings = find(0x0081);
		const size = find(0x0200);
		const protect = [0x0012, ...(old ? [] : [0x0063]), 0x0013];
		const window = globals.find(({ op }) => op === 0x003d)?.data;
		return [
			...globals.filter(({ op }) => op === 0x0042),
			...this.#pick(records, FIRST),
			...this.#pick(globals, GLOBAL),
			...(window ? [rec(0x003d, new ByteWriter().bytes(window.subarray(0, 8)).u8(0).u8(0).done())] : []),
			...this.#pick(records, PAGE),
			...(old ? [] : this.#pick(records, [0x0082, 0x0080])),
			...(settings && !old ? [rec(0x0081, words(u16(settings, 0) & ~0x3210))] : []),
			...this.#page(),
			...this.#styles.records(),
			...this.#pick(records, protect),
			...(height ? [old ? rec(0x0025, words((u16(height, 2) & 0x7fff) | (u16(height, 0) & 1 ? 0 : 0x8000))) : rec(0x0225, height)] : []),
			...this.#pick(records, [0x0055]),
			...this.#columns(),
			...this.links.records(),
			...(size ? [old ? rec(0x0000, size.slice(0, 8)) : rec(0x0200, size)] : []),
			...cells,
			...this.#objects(),
			...records.filter(({ op }) => op === 0x001c),
			...this.#view(),
			...(this.#version === 4 ? this.#pick(records, [0x0099]) : []),
			...this.#consolidation(),
		];
	}
}

/** The losses of both steps. Those of sheets that are not written say nothing more than that. */
export function joinLosses(first: readonly XlsBiff5Loss[], second: readonly XlsBiff5Loss[]): XlsBiff5Loss[] {
	const gone = new Set(second.filter(({ part }) => ABSENT.includes(part)).map(({ sheet }) => sheet));
	const all = new Biff5Losses();
	for (const { part, count, sheet } of first) if (sheet === undefined || !gone.has(sheet)) all.add(part, count, sheet);
	for (const { part, count, sheet } of second) all.add(part, count, sheet);
	return all.list();
}

/** `stream` is the `Book` stream of an Excel 5.0/95 workbook. */
export function writeOldWorkbook(stream: Uint8Array, version: OldVersion, sheet?: number): OldWriteResult {
	const writer = new OldWorkbookWriter(stream, version, sheet);
	return { bytes: writer.run(), lost: writer.losses.list() };
}
