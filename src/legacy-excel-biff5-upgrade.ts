/**
 * Rewrites an Excel 5.0/95 (BIFF5/7) workbook as an Excel 97-2003 one, which can be
 * edited. Cells, formulas, formatting, layout, names and notes are converted. What has
 * no conversion is left out and reported.
 *
 * @module legacy-excel-biff5-upgrade
 */
import { biff5Decoder, UNDECODED_TOKEN, upgradeBiff5Records } from './legacy-excel-biff5-records.js';
import { chartBof, chartFromBiff5, frameChart } from './legacy-excel-biff5-charts.js';
import { Biff5Drawing, readBiff5Object, type Biff5Object, type Biff5ObjectData } from './legacy-excel-biff5-objects.js';
import { convertPivotCache, convertPivotSource, convertPivotView } from './legacy-excel-biff5-pivots.js';
import { convertSettings } from './legacy-excel-biff5-settings.js';
import { ChartEditor, type ChartValues } from './legacy-excel-chart-edit.js';
import { chartRecords } from './legacy-excel-chart-records.js';
import { chartGrid, settleChart, sheetGrid } from './legacy-excel-chart-grid.js';
import type { XlsDrawingGroup } from './legacy-excel-drawing.js';
import { setComment } from './legacy-excel-comment-edit.js';
import { addDropDown } from './legacy-excel-drop-down.js';
import { objectFormula } from './legacy-excel-object-parts.js';
import { oldMacroTokens, type OldMacros } from './legacy-excel-old-macros.js';
import { workbookStream } from './legacy-excel-edit-container.js';
import { unrelatedChange } from './legacy-excel-edit-verify.js';
import { usedStorages } from './legacy-excel-ole-read.js';
import { parseFormula } from './legacy-excel-formula-parse.js';
import { readPivotView, writePivotView } from './legacy-excel-pivot-view.js';
import { emptyWorksheet } from './legacy-excel-sheet-edit.js';
import {
	ByteWriter,
	rec,
	refuse,
	serializeXlsStream,
	splitRecord,
	viewOf,
	XlsRefusal,
	type XlsRec,
	type XlsStreamModel,
	type XlsSubstream,
} from './legacy-excel-stream-model.js';
import { readXlsRecords, type XlsRecord } from './legacy-excel-workbook-records.js';
import type { XlsCell, XlsCellValue, XlsReadOptions, XlsWorkbook } from './legacy-excel-workbook-types.js';
import { DEFAULT_XLS_PALETTE, parsePalette } from './legacy-excel-workbook-styles.js';
import { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';
import { readXlsWorkbook } from './legacy-excel-workbook.js';
import { XlsSstEditor } from './legacy-excel-sst-editor.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { buildCompoundFile, listCompoundFile } from './ole2-tree-write.js';

const BOF = 0x0809;
const EOF = 0x000a;
const FORMULA = 0x0006;
const STRING = 0x0207;
const NAME = 0x0018;

/** `CLSID_ExcelWorkbook8`, {00020820-0000-0000-C000-000000000046}. */
const EXCEL_CLSID = [0x20, 0x08, 0x02, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];

/** Kept records of the globals in the order BIFF8 stores them. */
const GLOBALS = [
	0x0019, 0x0012, 0x0013, 0x003d, 0x0040, 0x008d, 0x0022, 0x000e, 0x01b7, 0x00da, 0x0031, 0x041e,
	0x00e0, 0x0293, 0x0092,
];
/** Records about the sheet before its cells, in the same way. */
const SHEET_START = [
	0x000d, 0x000c, 0x000f, 0x0011, 0x0010, 0x005f, 0x002a, 0x002b, 0x0082, 0x0080, 0x0225, 0x0081,
	0x001b, 0x001a, 0x0014, 0x0015, 0x0083, 0x0084, 0x0026, 0x0027, 0x0028, 0x0029, 0x004d, 0x00a1, 0x0012,
	0x00dd, 0x0063, 0x0013, 0x0055, 0x007d, 0x00ae, 0x00af, 0x0090, 0x009b, 0x009d, 0x009e, 0x0200,
];
const CELLS = new Set([
	0x0208, 0x0201, 0x0203, 0x0204, 0x0205, 0x0006, 0x0207, 0x0221, 0x04bc, 0x0236, 0x027e, 0x00bd,
	0x00be, 0x00d6,
]);
const SHEET_END = [0x023e, 0x00a0, 0x0041, 0x001d, 0x0099];

export interface UpgradedWorkbook {
	bytes: Uint8Array;
	model: XlsWorkbook;
	/** What the new file does not have. */
	lost: string[];
}

const words = (...values: number[]): Uint8Array => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value);
	return out.done();
};

/** `BOF` of an Excel 97 or newer build. */
const bof = (kind: number): XlsRec => rec(BOF, words(0x0600, kind, 0x4f5a, 0x07cd, 0x00c1, 0x0002, 0x0806, 0));

/** The cached result of a formula as an ordinary cell. */
function resultCell(data: Uint8Array, string: XlsRecord | undefined, sst: XlsSstEditor): XlsRec {
	const head = data.subarray(0, 6);
	if (data[12] !== 0xff || data[13] !== 0xff) return rec(0x0203, data.slice(0, 14));
	if (data[6] === 0 && string) return textCell(head, joined(string), sst);
	if (data[6] === 1 || data[6] === 2)
		return rec(0x0205, [...head, data[8]!, data[6] === 2 ? 1 : 0]);
	return rec(0x0201, head.slice());
}

const joined = (record: XlsRecord): Uint8Array => {
	const out = new ByteWriter().bytes(record.data);
	for (const part of record.continues) out.bytes(part);
	return out.done();
};

/** Text and runs after `head`, as a reference to the shared string table. */
function textCell(head: Uint8Array, body: Uint8Array, sst: XlsSstEditor, rich = false): XlsRec {
	const view = viewOf(body);
	const count = view.getUint16(0, true);
	const value = new TextDecoder('utf-16le', { ignoreBOM: true }).decode(body.subarray(3, 3 + count * 2));
	const runs: { start: number; font: number }[] = [];
	if (rich) {
		const at = 3 + count * 2;
		for (let i = 0; i < view.getUint16(at, true); i++) {
			const start = view.getUint16(at + 2 + i * 4, true);
			// A run past the end changes nothing.
			if (start < value.length) runs.push({ start, font: view.getUint16(at + 4 + i * 4, true) });
		}
	}
	return rec(0x00fd, new ByteWriter().bytes(head).u32(sst.add(value, runs)).done());
}

/** A chart sheet or the objects of a worksheet, added once the cells are in place. */
interface Later {
	objects: Biff5ObjectData[];
	views: XlsRec[][];
	chart?: NonNullable<Biff5ObjectData['chart']>;
	view?: Uint8Array;
}

class Conversion {
	readonly lost = new Set<string>();
	/** By tab. */
	readonly later = new Map<number, Later>();
	/** Cache streams of pivot tables, in the order of their definitions. */
	readonly caches = new Map<string, Uint8Array>();
	readonly #objects = new Map<number, Biff5Object | undefined>();
	readonly #broken = new Set<number>();
	/** Charts, pictures and points that follow an object. */
	readonly #attached = new Map<number, XlsRecord[]>();
	/** New positions of the pivot caches that could be converted. */
	readonly #cacheIndex = new Map<number, number>();
	/** Pivot caches with data of an external query. */
	readonly #queries = new Set<number>();
	readonly #decode = (bytes: Uint8Array): string => this.#decoder.decode(bytes);
	/** Formula cells that became plain values, as `tab,row,col`. */
	readonly values = new Set<string>();
	/** Positions of names whose definition became `#REF!`. */
	readonly names = new Set<number>();
	readonly #decoder: TextDecoder;
	readonly #groups: XlsRecord[][] = [];
	readonly #model: XlsStreamModel;
	readonly #sst: XlsSstEditor;

	constructor(
		stream: Uint8Array,
		private readonly pivots: (name: string) => Uint8Array | undefined,
	) {
		const raw = readXlsRecords(stream);
		if (raw.some((record) => record.opcode === 0x002f)) refuse('encrypted');
		this.#decoder = biff5Decoder(raw);
		const records = upgradeBiff5Records(raw, {
			object: (offset, data, text, formula, more) => {
				const object = attempt(() => readBiff5Object(data, text, formula, more));
				this.#objects.set(offset, object);
			},
			unconverted: (offset) => this.#broken.add(offset),
		});
		let depth = 0;
		let owner = -1;
		for (const record of records) {
			if (record.opcode === BOF && depth++ === 0) this.#groups.push([]);
			if (depth === 1 && record.opcode === OBJ && record.offset >= 0) owner = record.offset;
			// Charts on a sheet are a substream of their own.
			const attached = depth === 2 || (depth === 1 && [IMDATA, COORDLIST].includes(record.opcode));
			if (attached) this.#attached.set(owner, [...(this.#attached.get(owner) ?? []), record]);
			else if (depth === 1 && record.opcode !== EOF) this.#groups.at(-1)?.push(record);
			if (record.opcode === EOF && depth > 0) depth--;
		}
		if (!this.#groups.length || depth !== 0) refuse('malformed-records');
		this.#model = { globals: this.#globals(), substreams: [], bounds: new Map(), padding: 0 };
		this.#sst = new XlsSstEditor(this.#model);
	}

	#pick(records: readonly XlsRecord[], order: readonly number[]): XlsRec[] {
		return order.flatMap((op) =>
			records
				.filter((record) => record.opcode === op)
				.flatMap((record) => {
					const data = attempt(() => convertSettings(op, record.data, this.#decoder));
					if (data) return splitRecord(op, data);
					if (SETTINGS[op]) this.lost.add(SETTINGS[op]);
					return [];
				}),
		);
	}

	#globals(): XlsRec[] {
		const records = this.#groups[0]!;
		const links = records.filter(({ opcode }) => [0x01ae, 0x0023, 0x0059, 0x005a, 0x0017].includes(opcode));
		const names = records.filter(({ opcode }) => opcode === NAME);
		return [
			bof(0x0005),
			rec(0x00e1, words(1200)),
			rec(0x00c1, words(0)),
			rec(0x00e2, []),
			// The user name field has a fixed size and is padded with spaces.
			rec(0x005c, new ByteWriter().u16(1).u8(0).bytes(new Uint8Array(109).fill(0x20)).done()),
			rec(0x0042, words(1200)),
			rec(0x0161, words(0)),
			rec(0x009c, words(17)),
			...this.#pick(records, GLOBALS),
			...this.#pivotSources(records),
			...records.filter(({ opcode }) => opcode === 0x0085).map(({ data }) => rec(0x0085, data.slice())),
			rec(0x008c, words(1, 1)),
			...links.flatMap(({ opcode, data }) => splitRecord(opcode, data)),
			...names.map(({ data }, index) => this.#name(data, index)),
			// No engine of this version has calculated the file.
			rec(0x01c1, words(0x01c1, 0, 0, 0)),
			rec(0x00fc, new Uint8Array(8)),
			rec(0x00ff, words(8)),
			rec(EOF, []),
		];
	}

	#name(data: Uint8Array, index: number): XlsRec {
		const view = viewOf(data);
		const size = view.getUint16(4, true);
		const at = 15 + data[3]! * 2;
		if (size !== 1 || data[at] !== UNDECODED_TOKEN) return rec(NAME, data.slice());
		this.names.add(index);
		this.lost.add('definitions of names');
		const out = new ByteWriter().bytes(data.subarray(0, at)).bytes(Uint8Array.of(0x1c, 0x17)).done();
		viewOf(out).setUint16(4, 2, true);
		// It no longer names a macro.
		viewOf(out).setUint16(0, view.getUint16(0, true) & ~0x000e, true);
		return rec(NAME, out);
	}

	#cells(records: readonly XlsRecord[], tab: number): XlsRec[] {
		const out: XlsRec[] = [];
		const cells = records.filter((record) => CELLS.has(record.opcode));
		for (let i = 0; i < cells.length; i++) {
			const record = cells[i]!;
			const { opcode } = record;
			const data = joined(record);
			if (opcode === 0x0204 || opcode === 0x00d6) {
				if (data.length < 9) refuse('malformed-records');
				out.push(textCell(data.subarray(0, 6), data.subarray(6), this.#sst, opcode === 0x00d6));
			} else if (opcode === FORMULA && data.length >= 23 && data[22] === UNDECODED_TOKEN) {
				this.#value(data, tab);
				// Definitions that follow it belong to the formula.
				let string: XlsRecord | undefined;
				while (ATTACHED.has(cells[i + 1]?.opcode ?? 0)) {
					i++;
					if (cells[i]!.opcode === STRING) string = cells[i];
					else refuse('formula-not-convertible');
				}
				out.push(resultCell(data, string, this.#sst));
			} else {
				// An undecodable shared or array formula has no cell of its own to replace.
				const at = opcode === 0x04bc ? 10 : opcode === 0x0221 ? 14 : -1;
				if (data[at] === UNDECODED_TOKEN) refuse('formula-not-convertible');
				out.push(...splitRecord(opcode, data));
			}
		}
		return out;
	}

	#value(data: Uint8Array, tab: number): void {
		const view = viewOf(data);
		this.values.add(`${tab},${view.getUint16(0, true)},${view.getUint16(2, true)}`);
		this.lost.add('formulas, replaced by their values');
	}

	/** Convert the caches of pivot tables and what the globals say about them. */
	#pivotSources(records: readonly XlsRecord[]): XlsRec[] {
		const out: XlsRec[] = [];
		const starts = records.flatMap(({ opcode }, at) => (opcode === 0x00d5 ? [at] : []));
		starts.forEach((start, index) => {
			let end = start + 1;
			while ([0x00e3, 0x0051, 0x0052, 0x0053, 0x00cd, 0x00dc, 0x01b5].includes(records[end]?.opcode ?? 0)) end++;
			const own = records.slice(start, end).map(({ opcode, data }) => rec(opcode, data));
			attempt(() => {
				const source = convertPivotSource(own, this.#decode);
				const id = viewOf(source[0]!.data).getUint16(0, true);
				const name = id.toString(16).toUpperCase().padStart(4, '0');
				const stream = this.pivots(name) ?? refuse('pivot-cache-not-supported');
				this.caches.set(name, convertPivotCache(stream, id, this.#decode, 0));
				if (source.some(({ op }) => op === 0x00dc)) this.#queries.add(index);
				this.#cacheIndex.set(index, this.#cacheIndex.size);
				out.push(...source);
			});
		});
		return out;
	}

	/** The settings of a consolidation with its sources, in their order. */
	#consolidation(records: readonly XlsRecord[]): XlsRec[] {
		const own = records.filter(({ opcode }) => CONSOLIDATION.has(opcode));
		const out = attempt(() => own.map(({ opcode, data }) => rec(opcode, convertSettings(opcode, data, this.#decoder)!)));
		if (!out) this.lost.add('consolidation settings');
		return out ?? [];
	}

	/** Objects with the records that belong to each. */
	#objectsOf(records: readonly (readonly [XlsRecord, readonly XlsRecord[]])[]): Biff5ObjectData[] {
		return records.flatMap(([{ opcode, offset }, own]) => {
			if (opcode !== OBJ || offset < 0) return [];
			const object = this.#objects.get(offset);
			// The arrows of filters and page fields are made anew.
			if (object?.type === DROP_DOWN && object.flags & 0x8000) return [];
			const at = own.findIndex((record) => record.opcode === BOF);
			const chart = at < 0 ? undefined : this.#chart(own.slice(at));
			if (!object || (object.type === CHART) !== (chart !== undefined)) {
				this.lost.add(at < 0 ? 'drawings' : 'charts');
				return [];
			}
			const data = (op: number): Uint8Array | undefined => {
				const found = own.find((record, i) => record.opcode === op && (at < 0 || i < at));
				return found && joined(found);
			};
			const [image, points] = [data(IMDATA), data(COORDLIST)];
			return [{ object, ...(image ? { image } : {}), ...(points ? { points } : {}), ...(chart ? { chart } : {}) }];
		});
	}

	/** A chart with the objects in it, or undefined for one with records that cannot be converted. */
	#chart(records: readonly XlsRecord[]): Biff5ObjectData['chart'] {
		const own: XlsRecord[] = [];
		const objects: [XlsRecord, XlsRecord[]][] = [];
		for (const record of records) {
			if (record.opcode === OBJ) objects.push([record, [...(this.#attached.get(record.offset) ?? [])]]);
			else if (record.opcode === IMDATA || record.opcode === COORDLIST) objects.at(-1)?.[1].push(record);
			else own.push(record);
		}
		if (own.some((record) => this.#broken.has(record.offset))) return undefined;
		const converted = own.map(({ opcode, data }) => rec(opcode, HEADERS.has(opcode) ? (convertSettings(opcode, data, this.#decoder) ?? data) : data));
		return { records: converted, objects: this.#objectsOf(objects) };
	}

	#attach(records: readonly XlsRecord[], tab: number): void {
		const later: Later = { objects: [], views: [], ...this.later.get(tab) };
		later.objects.push(...this.#objectsOf(records.map((record) => [record, this.#attached.get(record.offset) ?? []])));
		for (let at = 0; at < records.length; at++) {
			if (records[at]!.opcode !== 0x00b0) continue;
			let end = at + 1;
			while (PIVOT_VIEW.has(records[end]?.opcode ?? 0)) end++;
			const view = attempt(() => {
				const own = records.slice(at, end).map(({ opcode, data }) => rec(opcode, data));
				const external = own[0]!.data.length >= 16 && this.#queries.has(viewOf(own[0]!.data).getUint16(14, true));
				const next = convertPivotView(own, this.#decode, external);
				const head = viewOf(next[0]!.data);
				head.setUint16(14, this.#cacheIndex.get(head.getUint16(14, true)) ?? refuse('pivot-cache-not-supported'), true);
				return next;
			});
			if (view) later.views.push(view);
			else this.lost.add('pivot tables');
			at = end - 1;
		}
		this.later.set(tab, later);
	}

	#sheet(records: readonly XlsRecord[], tab: number, kind = 0x10): XlsSubstream {
		this.#attach(records, tab);
		return {
			kind,
			records: [
				bof(kind),
				...this.#pick(records, SHEET_START),
				...this.#cells(records, tab),
				...this.#consolidation(records),
				...this.#pick(records, SHEET_END),
				rec(EOF, []),
			],
		};
	}

	run(): Uint8Array {
		const { globals, substreams, bounds } = this.#model;
		const byOffset = new Map(this.#groups.map((group) => [group[0]!.offset, group]));
		globals
			.filter((record) => record.op === 0x0085)
			.forEach((bound, tab) => {
				const group = byOffset.get(viewOf(bound.data).getUint32(0, true));
				if (!group || group[0]!.data.length < 4) refuse('malformed-records');
				const kind = viewOf(group[0]!.data).getUint16(2, true);
				const dialog = group.some(({ opcode, data }) => opcode === 0x0081 && (data[0]! & 0x10) !== 0);
				const chart = kind === 0x20 && bound.data[5] === 2 ? this.#chart(group) : undefined;
				let sheet: XlsSubstream;
				if (kind === 0x10 && bound.data[5] === 0) sheet = this.#sheet(group, tab);
				else if (kind === 0x40 && bound.data[5] === 1) sheet = this.#sheet(group, tab, 0x40);
				else if (chart) {
					const view = group.find(({ opcode }) => opcode === 0x023e);
					this.later.set(tab, {
						objects: [],
						views: [],
						chart,
						view: (view && convertSettings(0x023e, view.data, this.#decoder)?.subarray(0, 10)) ?? new Uint8Array(10),
					});
					// Replaced by the chart when the cells are there.
					sheet = emptyWorksheet(globals[0]!, undefined);
					bound.data[5] = 0;
				} else {
					// An empty worksheet keeps the positions of the other tabs.
					this.lost.add(kind === 0x20 ? 'charts' : 'contents of module sheets');
					sheet = emptyWorksheet(globals[0]!, undefined);
					bound.data[5] = 0;
				}
				substreams.push(sheet);
				bounds.set(bound, sheet);
			});
		if (!substreams.length) refuse('malformed-records');
		this.#sst.finish();
		return serializeXlsStream(this.#model);
	}
}

/** Names of the storages that embedded files and links to files have. */
const OBJECT_STORAGE = /^(MBD|LNK)[0-9A-F]{8}$/i;

/** Storages that the objects of the new workbook use, in upper case. */
function objectStorages({ stream }: XlsWorkbookEditor): Set<string> {
	const name = (kind: string, number: number): string => kind + number.toString(16).toUpperCase().padStart(8, '0');
	const links = stream.globals
		.filter(({ op, data }) => op === 0x0023 && data.length >= 6 && viewOf(data).getUint16(0, true) & 0x10)
		.map(({ data }) => name('LNK', viewOf(data).getUint32(2, true)));
	return new Set([...[...usedStorages(stream.substreams)].map((number) => name('MBD', number)), ...links]);
}

const OBJ = 0x005d;
const IMDATA = 0x007f;
const COORDLIST = 0x00a9;
const CHART = 5;
const DROP_DOWN = 20;
const PIVOT_VIEW = new Set([0x00b1, 0x00b2, 0x00b4, 0x00b5, 0x00b6, 0x00c5]);
/** `DCON` and its sources: ranges, names and built-in names. */
const CONSOLIDATION = new Set([0x0050, 0x0051, 0x0052, 0x01b5]);
/** Settings that can be damaged, by the name of what they hold. */
const SETTINGS: Readonly<Record<number, string>> = {
	0x004d: 'printer settings',
	0x009e: 'filters',
	0x0090: 'sort settings',
	0x00ae: 'scenarios',
	0x00af: 'scenarios',
};

function attempt<T>(run: () => T): T | undefined {
	try {
		return run();
	} catch (error) {
		if (error instanceof XlsRefusal) return undefined;
		throw error;
	}
}

/** Texts at the top and bottom of a printed chart. */
const HEADERS = new Set([0x0014, 0x0015]);
const ATTACHED = new Set([STRING, 0x04bc, 0x0221, 0x0236]);

/** Convert the workbook of a compound file. The document properties are kept. */
export function upgradeBiff5Workbook(input: Uint8Array, model: XlsWorkbook, options: XlsReadOptions = {}, macros?: OldMacros): UpgradedWorkbook {
	const stream = workbookStream(input);
	const conversion = new Conversion(stream.bytes, (name) => readCompoundFileStream(input, ['_SX_DB', name]));
	const workbook = conversion.run();
	const { nodes, warnings } = listCompoundFile(input);
	if (warnings.some(({ code }) => code !== 'size-high-bits')) refuse('container-not-writable');
	const kept = nodes.filter((node) => node.path.length === 1 && node.path[0]!.startsWith('\u0005') && node.data);
	const other = (node: (typeof nodes)[number]): boolean =>
		node.path.length === 1 &&
		!kept.includes(node) &&
		// Excel leaves the stream for ActiveX controls behind when it has none.
		!(/^Ctls$/i.test(node.path[0]!) && !node.data?.length) &&
		node.path[0]!.toLowerCase() !== stream.name.toLowerCase() &&
		!node.path[0]!.startsWith('\u0001') &&
		!/^_SX_DB$/i.test(node.path[0]!);
	const editor = new XlsWorkbookEditor(workbook);
	addLater(editor, model, conversion, macros);
	const used = objectStorages(editor);
	kept.push(...nodes.filter((node) => used.has(node.path[0]!.toUpperCase())));
	for (const node of nodes.filter(other)) {
		const name = node.path[0]!;
		conversion.lost.add(
			/VBA/i.test(name)
				? 'macros'
				: OBJECT_STORAGE.test(name)
					? 'embedded objects'
					: `"${name}" in the compound file`,
		);
	}
	model.sheets.forEach((sheet, tab) => {
		if (sheet.kind !== 'worksheet') return;
		for (const { row, col, text, visible } of sheet.comments)
			setComment(editor, tab, row, col, { text, visible });
	});
	const bytes = buildCompoundFile(
		[
			{ path: ['Workbook'], data: editor.finish() },
			...(conversion.caches.size ? [{ path: ['_SX_DB_CUR'] }] : []),
			...[...conversion.caches].map(([name, data]) => ({ path: ['_SX_DB_CUR', name], data })),
			...kept,
		],
		{ rootClsid: Uint8Array.from(EXCEL_CLSID) },
	);
	const next = readXlsWorkbook(bytes, options);
	const changed = unrelatedChange(comparable(model, conversion, next), comparable(macros?.size ? withoutMacros(next, model) : next, conversion), {
		cells: (tab, row, col) => conversion.values.has(`${tab},${row},${col}`),
	});
	if (changed !== undefined) refuse(`edit-verification-failed: ${changed}`);
	return { bytes, model: next, lost: [...conversion.lost] };
}

/** What macros of drawings add comes after what there was: names, and other workbooks with their sheets and names. */
function withoutMacros(next: XlsWorkbook, model: XlsWorkbook): XlsWorkbook {
	const books = (model.externalBooks ?? []).map(({ sheets, names }, i) => {
		const book = next.externalBooks?.[i];
		const { names: all, ...rest } = book ?? { path: '', sheets: [] };
		return { ...rest, sheets: rest.sheets.slice(0, sheets.length), ...(names ? { names: all?.slice(0, names.length) ?? [] } : {}) };
	});
	const { externalBooks: _, ...rest } = next;
	return { ...rest, names: next.names.slice(0, model.names.length), ...(model.externalBooks ? { externalBooks: books } : {}) };
}

/** Charts, objects, arrows of filters and pivot tables, which need the finished cells. */
function addLater(editor: XlsWorkbookEditor, model: XlsWorkbook, conversion: Conversion, macros?: OldMacros): void {
	const { globals, bounds } = editor.stream;
	const values: ChartValues = (tab, { firstRow, lastRow, firstCol, lastCol }) => {
		const width = lastCol - firstCol + 1;
		const out = new Array<XlsCellValue>((lastRow - firstRow + 1) * width).fill(null);
		for (const { row, col, value } of model.sheets[tab]?.cells ?? [])
			if (row >= firstRow && row <= lastRow && col >= firstCol && col <= lastCol)
				out[(row - firstRow) * width + col - firstCol] = value;
		return out;
	};
	const stored = globals.find(({ op }) => op === 0x0092);
	const palette = stored ? parsePalette(stored.data) : DEFAULT_XLS_PALETTE;
	const place = (drawing: Biff5Drawing, objects: readonly Biff5ObjectData[]): void => {
		drawing.add(objects);
		for (const item of drawing.lost) conversion.lost.add(item);
	};
	const chart = ({ records, objects }: NonNullable<Later['chart']>, view?: Uint8Array, object?: Biff5Object, group?: XlsDrawingGroup): XlsRec[] => {
		const root = chartFromBiff5(records, chartBof(globals[0]!), view);
		if (object) frameChart(root, object, palette);
		const next = new ChartEditor(editor, root, values);
		next.refresh();
		const out = chartRecords(next.finish());
		if (!objects.length) return out;
		place(new Biff5Drawing(editor, out, chartGrid(out, !object), undefined, group), objects);
		return settleChart(out, globals, !object);
	};
	for (const [tab, later] of conversion.later) {
		const bound = editor.bounds()[tab]!;
		if (later.chart) {
			const records = attempt(() => chart(later.chart!, later.view));
			if (!records) conversion.lost.add('charts');
			else {
				const sheet = bounds.get(bound)!;
				sheet.kind = 0x20;
				sheet.records = records;
				delete sheet.index;
				bound.data = new Uint8Array(bound.data);
				bound.data[5] = 2;
			}
			continue;
		}
		if (editor.stream.bounds.get(bound)?.kind !== 0x10) {
			// Drawings of macro sheets are not placed.
			if (later.objects.length) conversion.lost.add('drawings');
			continue;
		}
		if (later.objects.length) {
			for (const { object } of later.objects) {
				const text = macros?.get(tab)?.get(object.id);
				const macro = text === undefined ? undefined : attempt(() => oldMacroTokens(editor, text));
				if (macro) object.parts = new ByteWriter().u16(0x04).bytes(objectFormula(macro));
				else if (text !== undefined) conversion.lost.add('macros assigned to drawings');
			}
			const { records } = editor.sheet(tab);
			place(new Biff5Drawing(editor, records, sheetGrid(globals, records), (own, object, group) => chart(own, undefined, object, group)), later.objects);
		}
		const { records } = editor.sheet(tab);
		addFilterArrows(editor, model, tab, conversion.lost);
		for (const view of later.views) {
			const at = records.findIndex(({ op }) => op === 0x0050 || op === 0x023e);
			records.splice(at, 0, ...view);
			const table = readPivotView(view);
			table.pages.forEach((page, i) => {
				const [row, col] = [table.row - 1 - table.pages.length + i, table.col + 1];
				if (row >= 0) page.object = addDropDown(editor, tab, row, col, { kind: 1 });
			});
			if (table.pages.length) records.splice(records.indexOf(view[0]!), view.length, ...writePivotView(table));
		}
	}
}

/** A filter has an arrow over each of its columns. Its range is a hidden name. */
function addFilterArrows(editor: XlsWorkbookEditor, model: XlsWorkbook, tab: number, lost: Set<string>): void {
	const { records } = editor.sheet(tab);
	const count = records.find(({ op }) => op === 0x009d);
	if (!count) return;
	const known = model.names.find(({ localSheet, name }) => localSheet === tab && /_FilterDatabase$/i.test(name));
	const range = known && attempt(() => parseFormula(known.formula ?? ''));
	if (range?.type !== 'ref') {
		for (const op of [0x009b, 0x009d, 0x009e])
			for (let at = records.length - 1; at >= 0; at--) if (records[at]!.op === op) records.splice(at, 1);
		lost.add('filters');
		return;
	}
	const active = new Set(records.filter(({ op }) => op === 0x009e).map(({ data }) => viewOf(data).getUint16(0, true)));
	for (let i = 0; i < Math.min(256 - range.first.col, viewOf(count.data).getUint16(0, true)); i++)
		addDropDown(editor, tab, range.first.row, range.first.col + i, { kind: 3, filtered: active.has(i) });
}

/** Fonts that start at or after the end of the text show nowhere, and the new file has none. */
function withoutLateRuns(cell: XlsCell): XlsCell {
	if (!cell.richText || typeof cell.value !== 'string') return cell;
	const { length } = cell.value;
	const { richText, ...rest } = cell;
	const runs = richText.filter(({ start }) => start < length);
	return runs.length ? { ...rest, richText: runs } : rest;
}

/** The parts of a workbook that a conversion must keep. Other tab kinds are taken from `next`. */
function comparable(
	workbook: XlsWorkbook,
	{ names }: Conversion,
	next: XlsWorkbook = workbook,
): XlsWorkbook {
	return {
		...workbook,
		names: workbook.names.filter((_, index) => !names.has(index)),
		sheets: workbook.sheets.map((own, tab) => {
			const sheet = own.kind === 'worksheet' ? own : next.sheets[tab]!;
			return {
				...sheet,
				cells: sheet.cells.map(withoutLateRuns),
				comments: sheet.comments.map(({ row, col, text, visible }) => ({ row, col, author: '', text, visible })),
				// The reader of the old format does not know these.
				pictures: [],
				charts: [],
				shapes: [],
				controls: [],
				oleObjects: [],
				pivotTables: [],
				unsupported: [],
			};
		}),
	};
}
