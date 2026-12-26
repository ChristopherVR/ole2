/**
 * Writes an Excel 97-2003 workbook as an Excel 5.0/95 one. Every record has a known
 * form there, holds nothing that the user sees, or is reported as lost.
 *
 * @module legacy-excel-biff5-write
 */
import { Biff5Links, biff5Formula, Biff8Links, UNAVAILABLE } from './legacy-excel-biff5-formulas.js';
import { Biff5Losses, LOST_COLORS, type XlsBiff5Loss } from './legacy-excel-biff5-losses.js';
import { Biff5TextEncoder } from './legacy-excel-biff5-text.js';
import { Biff5Cells, CELL_RECORDS, type SharedText } from './legacy-excel-biff5-write-cells.js';
import { biff5Font, biff5Format, biff5NumberFormat, biff5Settings, biff5Style } from './legacy-excel-biff5-write-settings.js';
import { Biff5ChartWriter } from './legacy-excel-biff5-write-charts.js';
import { BIFF5_RECORD, type ObjectContext } from './legacy-excel-biff5-write-controls.js';
import { Biff5ObjectWriter } from './legacy-excel-biff5-write-objects.js';
import { Biff5Pivots } from './legacy-excel-biff5-write-pivots.js';
import { openChart, sheetGrid, type ShapeGrid } from './legacy-excel-chart-grid.js';
import { XlsDrawing, XlsDrawingGroup } from './legacy-excel-drawing.js';
import { workbookStream } from './legacy-excel-edit-container.js';
import { readPreservedXlsSst } from './legacy-excel-preserved-sst.js';
import {
	ByteWriter,
	joinRecord,
	parseXlsStream,
	rec,
	recordSpan,
	refuse,
	serializeXlsStream,
	viewOf,
	XlsRefusal,
	type XlsRec,
	type XlsStreamModel,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { DEFAULT_XLS_PALETTE, parsePalette } from './legacy-excel-workbook-styles.js';
import { XLS_BUILTIN_NAMES } from './legacy-excel-workbook-globals.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import type { XlsComment, XlsWorkbook } from './legacy-excel-workbook-types.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

const BOF = 0x0809;
const EOF = 0x000a;
const CONTINUE = 0x003c;
const BOUNDSHEET = 0x0085;
const NAME = 0x0018;
const VIEW_START = 0x01aa;
const VIEW_END = 0x01ab;
const CACHES = '_SX_DB_CUR';
/** Longest part of a note in one record. */
const NOTE_PART = 2048;

export interface XlsBiff5Options {
	/** Windows code page of all texts: 1250 to 1258, 866, 874, 932, 936, 949 or 950. Default 1252, Western European. */
	codePage?: number;
	/**
	 * Turns a JPEG or EMF picture into a PNG or BMP file, for example with a canvas:
	 * this version knows bitmaps and Windows metafiles only. Without it they are lost.
	 */
	convertPicture?: (picture: Uint8Array) => Uint8Array | undefined;
}

export interface XlsBiff5Result {
	/** The Excel 5.0/95 workbook. */
	bytes: Uint8Array;
	/** What it does not have. An empty list means that everything was kept. */
	lost: XlsBiff5Loss[];
}

/** `CLSID_ExcelWorkbook5`, {00020810-0000-0000-C000-000000000046}. */
const EXCEL5_CLSID = [0x10, 0x08, 0x02, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

/** Records of the globals after the names, in Excel's order. */
const GLOBALS = [0x0019, 0x0012, 0x0013, 0x003d, 0x0040, 0x008d, 0x0022, 0x000e, 0x01b7, 0x00da];
/** Records of a sheet before the list of sheets that it refers to, and after it. */
const SHEET_START = [
	0x000d, 0x000c, 0x000f, 0x0011, 0x0010, 0x005f, 0x002a, 0x002b, 0x0082, 0x0080, 0x0225, 0x0081, 0x001b, 0x001a,
	0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x004d, 0x00a1,
];
const SHEET_MIDDLE = [0x0012, 0x00dd, 0x0063, 0x0013, 0x0055, 0x007d, 0x00ae, 0x00af, 0x0090, 0x009b, 0x009d, 0x009e, 0x0200];
const CHART_START = [0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x004d, 0x00a1, 0x0033, 0x0012];
const CONSOLIDATION = [0x0050, 0x0051, 0x0052];
const SHEET_END = [0x023e, 0x00a0, 0x0041, 0x001d, 0x0099];

/** Parts without a form in this version, by their record. */
const LOST_GLOBALS: Readonly<Record<number, string>> = { 0x005b: 'write reservation', 0x01a9: 'custom views' };
const LOST_SHEET: Readonly<Record<number, string>> = {
	0x00e9: 'sheet backgrounds',
	0x01b0: 'conditional formats',
	0x087a: 'conditional formats',
	0x01b5: 'consolidation settings',
	0x01b8: 'hyperlinks',
	0x01be: 'data validation',
	0x01ad: 'query tables',
	0x0872: 'tables',
	0x0878: 'tables',
};
/** Settings that can be damaged or name rows past the last one, by what they hold. */
const SETTINGS: Readonly<Record<number, string>> = {
	0x004d: 'printer settings',
	0x0051: 'consolidation settings',
	0x0052: 'consolidation settings',
	0x0090: 'sort settings',
	0x009e: 'filters',
	0x00ae: 'scenarios',
	0x00af: 'scenarios',
};

const words = (...values: number[]): Uint8Array => values.reduce((out, value) => out.u16(value), new ByteWriter()).done();
const bof = (kind: number): XlsRec => rec(BOF, words(0x0500, kind, 0x0dbb, 0x07cc));
const emptySheet = (): XlsRec[] => [bof(0x10), rec(0x0200, new Uint8Array(10)), rec(0x023e, words(0x00b6, 0, 0, 0, 0)), rec(EOF, [])];

const split = (records: readonly XlsRec[]): XlsRec[] =>
	records.flatMap(({ op, data }) => {
		if (data.length <= BIFF5_RECORD) return [rec(op, data)];
		return Array.from({ length: Math.ceil(data.length / BIFF5_RECORD) }, (_, i) => rec(i ? CONTINUE : op, data.slice(i * BIFF5_RECORD, (i + 1) * BIFF5_RECORD)));
	});

/** Names with the characters of the code page only, each used once. */
function fitNames(names: readonly string[], text: Biff5TextEncoder, onChange: () => void): string[] {
	const used = new Set(names.filter((name) => text.has(name)).map((name) => name.toLowerCase()));
	return names.map((name) => {
		if (text.has(name)) return name;
		onChange();
		const base = [...name].map((character) => (text.has(character) ? character : '_')).join('');
		let next = base;
		for (let i = 2; used.has(next.toLowerCase()); i++) next = `${base.slice(0, 31 - String(i).length)}${i}`;
		used.add(next.toLowerCase());
		return next;
	});
}

class Biff5Writer {
	readonly losses = new Biff5Losses();
	readonly #text: Biff5TextEncoder;
	readonly #source: Biff8Links;
	readonly #stream: XlsStreamModel;
	readonly #palette: string[];
	readonly #strings: readonly SharedText[];
	readonly #pictures: XlsDrawingGroup;
	readonly #pivots: Biff5Pivots;
	/** Numbers of the storages of embedded files that are used. */
	readonly storages = new Set<number>();

	constructor(
		stream: Uint8Array,
		private readonly model: XlsWorkbook,
		private readonly options: XlsBiff5Options,
		cache: (name: string) => Uint8Array | undefined,
		private readonly macros: boolean,
	) {
		this.#text = new Biff5TextEncoder(options.codePage ?? 1252);
		this.#stream = parseXlsStream(stream);
		const { globals } = this.#stream;
		if (globals.some(({ op }) => op === 0x002f)) refuse('encrypted');
		this.#source = new Biff8Links(globals);
		const { sheets } = this.#source;
		const fitted = fitNames(sheets, this.#text, () => this.losses.add('sheet names, changed'));
		sheets.forEach((name, i) => name === fitted[i] || this.#text.renamed.set(name, fitted[i]!));
		sheets.splice(0, sheets.length, ...fitted);
		const palette = globals.find(({ op }) => op === 0x0092);
		this.#palette = palette ? parsePalette(palette.data) : [...DEFAULT_XLS_PALETTE];
		this.#strings = readStrings(globals);
		this.#pictures = new XlsDrawingGroup(globals);
		this.#pivots = new Biff5Pivots(globals, cache, this.#text, this.losses);
	}

	/** Streams of the caches of pivot tables by their names. */
	get caches(): ReadonlyMap<string, Uint8Array> {
		return this.#pivots.streams;
	}

	/** Records of the given types, in the order of the types. */
	#pick(records: readonly XlsRec[], order: readonly number[], tab?: number): XlsRec[] {
		return order.flatMap((op) =>
			records.flatMap((record, at) => {
				if (record.op !== op) return [];
				try {
					const data = biff5Settings(op, joinRecord(records, at), this.#text, this.#palette);
					if (data) return [rec(op, data)];
				} catch (error) {
					if (!SETTINGS[op] || !(error instanceof XlsRefusal)) throw error;
				}
				if (SETTINGS[op]) this.losses.add(SETTINGS[op], 1, tab);
				return [];
			}),
		);
	}

	#globals(): XlsRec[] {
		const { globals } = this.#stream;
		const links = new Biff5Links(this.#source, this.#text, -1);
		const names = this.#names(links);
		const used = usedFormats(this.#stream.substreams);
		let xf = 0;
		for (const { op, data } of globals) {
			if (LOST_GLOBALS[op]) this.losses.add(LOST_GLOBALS[op]);
			if (op === 0x087d && data.length >= 16 && used.has(viewOf(data).getUint16(14, true)) && exactColors(data)) this.losses.add(LOST_COLORS);
		}
		const styles = globals.flatMap(({ op, data }, at): XlsRec[] => {
			switch (op) {
				case 0x0031:
					return [rec(op, biff5Font(data, this.#text))];
				case 0x041e: {
					const format = biff5NumberFormat(joinRecord(globals, at), this.#text);
					if (format.lost) this.losses.add('number formats past 255 characters');
					return [rec(op, format.data)];
				}
				case 0x00e0: {
					const format = biff5Format(data);
					if (used.has(xf++) && format.lost) this.losses.add('formats with indents, shrinking, angles or diagonal lines');
					return [rec(op, format.data)];
				}
				case 0x0293:
					return [rec(op, biff5Style(data, this.#text))];
				default:
					return [];
			}
		});
		const kinds = (op: number): XlsRec[] => styles.filter((record) => record.op === op);
		const palette = new ByteWriter().u16(56);
		for (const color of this.#palette.slice(8, 64)) for (const i of [0, 2, 4, 6]) palette.u8(i < 6 ? parseInt(color.slice(i, i + 2), 16) : 0);
		return [
			bof(0x0005),
			rec(0x00e1, []),
			rec(0x00c1, words(0)),
			rec(0x00bf, []),
			rec(0x00c0, []),
			rec(0x00e2, []),
			// The user name field has a fixed size and is padded with spaces.
			rec(0x005c, new ByteWriter().u8(0).bytes(new Uint8Array(111).fill(0x20)).done()),
			rec(0x0042, words(this.#text.codePage)),
			rec(0x009c, words(17)),
			...links.records(),
			...names,
			...this.#pick(globals, GLOBALS),
			...kinds(0x0031),
			...kinds(0x041e),
			...kinds(0x00e0),
			...kinds(0x0293),
			rec(0x0092, palette.done()),
			...this.#pivots.globals,
		];
	}

	#names(links: Biff5Links): XlsRec[] {
		const { globals } = this.#stream;
		const fitted = fitNames(this.#source.names, this.#text, () => this.losses.add('defined names, changed'));
		return globals
			.flatMap(({ op }, at) => (op === NAME ? [joinRecord(globals, at)] : []))
			.map((data, index) => {
				const view = viewOf(data);
				let flags = view.getUint16(0, true);
				let name = fitted[index]!;
				const builtin = (flags & 0x20) !== 0;
				// This version knows the range of a filter by its text.
				if (builtin && XLS_BUILTIN_NAMES[name.charCodeAt(0)] === '_FilterDatabase') {
					name = '_FilterDatabase';
					flags &= ~0x20;
				}
				const count = data[3]! * (data[14]! & 1 ? 2 : 1);
				const size = view.getUint16(4, true);
				const body = size ? biff5Formula(data.subarray(15 + count), size, links, true) : { bytes: new Uint8Array(), size: 0, cut: 0 };
				if (!body || body.cut) this.losses.add('definitions of names');
				const tokens = body ?? { bytes: UNAVAILABLE, size: UNAVAILABLE.length };
				const tab = view.getUint16(8, true);
				const text = this.#text.encode(name, 255);
				return rec(
					NAME,
					new ByteWriter()
						.u16(flags)
						.u8(data[2]!)
						.u8(text.length)
						.u16(tokens.size)
						.u16(tab ? links.sheet(tab - 1) : 0)
						.u16(tab)
						.u32(0)
						.bytes(text)
						.bytes(tokens.bytes)
						.done(),
				);
			});
	}

	#notes(comments: readonly XlsComment[], tab: number): XlsRec[] {
		return comments.flatMap(({ row, col, text }) => {
			if (row >= 0x4000) {
				this.losses.add('notes', 1, tab);
				return [];
			}
			const bytes = this.#text.encode(text, 0xffff);
			const out = [rec(0x001c, new ByteWriter().u16(row).u16(col).u16(bytes.length).bytes(bytes.subarray(0, NOTE_PART)).done())];
			for (let at = NOTE_PART; at < bytes.length; at += NOTE_PART) {
				const part = bytes.subarray(at, at + NOTE_PART);
				out.push(rec(0x001c, new ByteWriter().u16(0xffff).u16(0).u16(part.length).bytes(part).done()));
			}
			return out;
		});
	}

	#objects(records: readonly XlsRec[], tab: number, links: Biff5Links, own: Pick<ObjectContext, 'shapes' | 'inChart'>, grid: () => ShapeGrid): Biff5ObjectWriter | undefined {
		const drawing = new XlsDrawing([...records]);
		if (!drawing.shapes().length) return undefined;
		return new Biff5ObjectWriter({
			links,
			drawing,
			tab,
			losses: this.losses,
			palette: this.#palette,
			pictures: this.#pictures,
			grid: grid(),
			macros: this.macros,
			...(this.options.convertPicture ? { convertPicture: this.options.convertPicture } : {}),
			chart: (chart, id) => this.#chart(chart, tab, id),
			...own,
		});
	}

	/** A chart on a sheet, or a chart sheet when `windows` is given. */
	#chart(records: readonly XlsRec[], tab: number, id: number, windows?: readonly XlsRec[]): XlsRec[] {
		const links = new Biff5Links(this.#source, this.#text, -1);
		const chart = new Biff5ChartWriter(links, this.losses, tab, new Set(this.#palette.slice(8, 64).map((color) => color.toUpperCase()))).convert(outerRecords(records).filter(({ op }) => op !== BOF && op !== EOF));
		const sheet = this.model.sheets[tab]!;
		const model = windows ? sheet.charts[0] : sheet.charts.find((item) => item.id === id);
		const shapes = model?.shapes ?? [];
		const objects = this.#objects(records, tab, links, { shapes, inChart: true }, () => openChart(this.#stream, tab, id).grid)?.records() ?? [];
		return [
			bof(0x20),
			...this.#pick(outerRecords(records), CHART_START, tab),
			...links.records(),
			...objects,
			...chart,
			...(windows ? [...windows, ...this.#pick(outerRecords(records), [0x023e, 0x00a0], tab)] : []),
			rec(EOF, []),
		];
	}

	#sheet({ kind, records: all }: XlsSubstream, tab: number, windows: readonly XlsRec[]): XlsRec[] {
		const records = outerRecords(all);
		const links = new Biff5Links(this.#source, this.#text, tab);
		const cells = new Biff5Cells(this.#strings, links, this.losses, tab).convert(records.filter(({ op }) => CELL_RECORDS.has(op) || op === CONTINUE));
		const sheet = this.model.sheets[tab]!;
		for (const { op, data } of records) {
			if (LOST_SHEET[op]) this.losses.add(LOST_SHEET[op], 1, tab);
			else if (op === 0x00e5 && data.length >= 2) this.losses.add('merged cells', viewOf(data).getUint16(0, true), tab);
			// Filters of a sheet name no list.
			else if (op === 0x087e && data.length >= 44 && viewOf(data).getUint32(40, true) === 0xffffffff) this.losses.add('filters', 1, tab);
			else if (op === 0x0862 && (data[16] ?? 0x7f) !== 0x7f) this.losses.add('tab colours', 1, tab);
		}
		const { allowed = [], ranges = [] } = sheet.protection ?? {};
		if (ranges.length) this.losses.add('editable ranges of protected sheets', ranges.length, tab);
		const settings = ['editObjects', 'editScenarios'];
		if (sheet.protection && allowed.filter((action) => !settings.includes(action)).join() !== 'selectLockedCells,selectUnlockedCells')
			this.losses.add('permissions of protected sheets', 1, tab);
		const { globals } = this.#stream;
		const writer = this.#objects(all, tab, links, { shapes: sheet.shapes }, () => sheetGrid(globals, all));
		const objects = writer?.records() ?? [];
		for (const storage of writer?.storages ?? []) this.storages.add(storage);
		return [
			bof(kind),
			...this.#pick(records, SHEET_START, tab),
			...links.records(),
			...this.#pick(records, SHEET_MIDDLE, tab),
			...cells,
			...objects,
			...this.#notes(sheet.comments, tab),
			...this.#pivots.tables(records, tab, writer?.numbers ?? new Map()),
			...windows,
			...this.#consolidation(records, tab),
			...this.#pick(records, SHEET_END, tab),
			rec(EOF, []),
		];
	}

	#chartSheet(records: readonly XlsRec[], tab: number, windows: readonly XlsRec[]): XlsRec[] | undefined {
		try {
			return this.#chart(records, tab, 0, windows);
		} catch (error) {
			if (error instanceof XlsRefusal) return undefined;
			throw error;
		}
	}

	/** The settings of a consolidation with its sources, in their order. */
	#consolidation(records: readonly XlsRec[], tab: number): XlsRec[] {
		const start = records.findIndex(({ op }) => op === 0x0050);
		if (start < 0) return [];
		return records.slice(start).flatMap((record) => (CONSOLIDATION.includes(record.op) ? this.#pick([record], [record.op], tab) : []));
	}

	run(): { stream: Uint8Array } {
		const { globals, bounds } = this.#stream;
		const out: XlsStreamModel = { globals: split(this.#globals()), substreams: [], bounds: new Map(), padding: 0 };
		const windows = this.#pick(globals, [0x003d]);
		globals
			.filter(({ op }) => op === BOUNDSHEET)
			.forEach((bound, tab) => {
				const sheet = bounds.get(bound)!;
				const name = this.#text.encode(this.#source.sheets[tab]!, 31);
				let kind = bound.data[5]!;
				let records: XlsRec[] | undefined;
				if ((sheet.kind === 0x10 && kind === 0) || (sheet.kind === 0x40 && kind === 1)) records = this.#sheet(sheet, tab, windows);
				else if (sheet.kind === 0x20 && kind === 2) records = this.#chartSheet(sheet.records, tab, windows);
				if (!records) {
					// An empty worksheet keeps the positions of the other tabs.
					this.losses.add(kind === 2 ? 'charts' : 'contents of module sheets', 1, tab);
					kind = 0;
					records = emptySheet();
				}
				const next = rec(BOUNDSHEET, new ByteWriter().u32(0).u8(bound.data[4]!).u8(kind).u8(name.length).bytes(name).done());
				const own: XlsSubstream = { kind: kind === 1 ? 0x40 : kind === 2 ? 0x20 : 0x10, records: split(records) };
				out.globals.push(next);
				out.substreams.push(own);
				out.bounds.set(next, own);
			});
		out.globals.push(rec(EOF, []));
		if (this.#text.missing) this.losses.add('characters outside the code page', this.#text.missing);
		return { stream: serializeXlsStream(out) };
	}
}

/** Whether an `XFEXT` has a colour of its own or a gradient. Theme colours have a near one in the format. */
function exactColors(data: Uint8Array): boolean {
	const r = new ByteReader(data, 18);
	for (let left = r.u16(); left > 0 && r.remaining >= 4; left--) {
		const at = r.pos;
		const [type, size] = [r.u16(), r.u16()];
		if (size < 4) return false;
		if (type === 0x06 || (type >= 0x04 && type <= 0x0d && r.u16() === 2)) return true;
		r.pos = at + size;
	}
	return false;
}

/** Formats of the cells, rows and columns of all sheets. */
function usedFormats(sheets: readonly XlsSubstream[]): Set<number> {
	const used = new Set<number>();
	for (const { op, data } of sheets.flatMap(({ records }) => records)) {
		const view = viewOf(data);
		const add = (at: number): void => void (at + 2 <= data.length && used.add(view.getUint16(at, true) & 0x0fff));
		if ([0x0201, 0x0203, 0x0204, 0x0205, 0x0006, 0x027e, 0x00d6, 0x00fd].includes(op)) add(4);
		else if (op === 0x00bd) for (let at = 4; at + 6 < data.length; at += 6) add(at);
		else if (op === 0x00be) for (let at = 4; at + 2 < data.length; at += 2) add(at);
		else if (op === 0x0208 && data[12]! & 0x80) add(14);
		else if (op === 0x007d) add(6);
	}
	return used;
}

/** The records of a sheet without those of the charts on it and of custom views, which repeat its settings. */
function outerRecords(records: readonly XlsRec[]): XlsRec[] {
	let depth = 0;
	let view = false;
	return records.filter(({ op }) => {
		if (op === BOF) depth++;
		if (op === VIEW_START) view = true;
		const outer = depth === 1 && !view;
		if (op === VIEW_END) view = false;
		if (op === EOF) depth--;
		return outer;
	});
}

function readStrings(globals: readonly XlsRec[]): readonly SharedText[] {
	const at = globals.findIndex(({ op }) => op === 0x00fc);
	if (at < 0) return [];
	const table = new ByteWriter();
	for (const { op, data } of [...globals.slice(at, at + recordSpan(globals, at)), rec(EOF, [])]) table.u16(op).u16(data.length).bytes(data);
	try {
		return readPreservedXlsSst(table.done()).entries;
	} catch {
		return refuse('malformed-records');
	}
}

/** The workbook of a compound file as an Excel 5.0/95 file. The document properties are kept. */
export function writeBiff5Workbook(input: Uint8Array, model: XlsWorkbook, options: XlsBiff5Options = {}): XlsBiff5Result {
	const { name, bytes } = workbookStream(input);
	const { nodes, warnings } = listCompoundFile(input);
	if (warnings.length) refuse('container-not-writable');
	const top = nodes.filter((node) => node.path.length === 1);
	const macros = top.some((node) => /VBA/i.test(node.path[0]!));
	const cache = (stream: string): Uint8Array | undefined =>
		nodes.find(({ path, data }) => data && path.length === 2 && path[0] === CACHES && path[1]!.toUpperCase() === stream)?.data;
	const writer = new Biff5Writer(bytes, model, options, cache, !macros);
	const { stream } = writer.run();
	if (macros) writer.losses.add('macros');
	const embedded = new Set([...writer.storages].map((number) => `MBD${number.toString(16).toUpperCase().padStart(8, '0')}`));
	const kept = nodes.filter(({ path, data }) => {
		const own = path[0]!;
		return own !== name && ((path.length === 1 && own.startsWith('\u0005') && data) || embedded.has(own) || own.startsWith('LNK'));
	});
	const caches = [...writer.caches].map(([own, data]) => ({ path: ['_SX_DB', own], data }));
	return {
		bytes: buildCompoundFile([{ path: ['Book'], data: stream }, ...(caches.length ? [{ path: ['_SX_DB'] }, ...caches] : []), ...kept], {
			rootClsid: Uint8Array.from(EXCEL5_CLSID),
		}),
		lost: writer.losses.list(),
	};
}
