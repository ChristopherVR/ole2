/**
 * The BIFF8 workbook globals substream: sheet directory (`BOUNDSHEET`),
 * shared strings, formatting tables, `DATEMODE`, `WINDOW1`, `PROTECT`,
 * `CODEPAGE`, defined names (`NAME`) and the external reference tables
 * (`SUPBOOK`, `EXTERNNAME`, `EXTERNSHEET`) that 3-D formula tokens index.
 *
 * @module legacy-excel-workbook-globals
 */
import { quoteBookSheet } from './legacy-excel-sheet-quote.js';
import { decodeFormula, quoteSheetName, type PtgContext } from './legacy-excel-workbook-ptg.js';
import { themeColors } from './legacy-excel-theme.js';
import { bookName, decodeBookPath, readExternalBooks } from './legacy-excel-external-books.js';
import { ByteReader, joinedData, type XlsRecord } from './legacy-excel-workbook-records.js';
import type { XlsPhonetic } from './legacy-excel-phonetic.js';
import { parseSharedStrings } from './legacy-excel-workbook-sst.js';
import {
	applyXfExt,
	DEFAULT_XLS_PALETTE,
	parseFont,
	parseFormat,
	parsePalette,
	parseXf,
	XLS_BUILTIN_FORMATS,
} from './legacy-excel-workbook-styles.js';
import {
	XlsReadError,
	type XlsExternalBook,
	type XlsFont,
	type XlsName,
	type XlsReadOptions,
	type XlsSheetKind,
	type XlsSheetState,
	type XlsTextRun,
	type XlsXf,
} from './legacy-excel-workbook-types.js';

export const RT = {
	BOF: 0x0809,
	EOF: 0x000a,
	FILEPASS: 0x002f,
	CODEPAGE: 0x0042,
	DATEMODE: 0x0022,
	PROTECT: 0x0012,
	WINDOW1: 0x003d,
	FONT: 0x0031,
	FORMAT: 0x041e,
	XF: 0x00e0,
	XFEXT: 0x087d,
	PALETTE: 0x0092,
	BOUNDSHEET: 0x0085,
	SUPBOOK: 0x01ae,
	XCT: 0x0059,
	CRN: 0x005a,
	EXTERNNAME: 0x0023,
	EXTERNSHEET: 0x0017,
	NAME: 0x0018,
	SST: 0x00fc,
	OBPROJ: 0x00d3,
	SXSTREAMID: 0x00d5,
	MSODRAWINGGROUP: 0x00eb,
} as const;

export interface XlsBoundSheet {
	name: string;
	state: XlsSheetState;
	kind: XlsSheetKind;
	/** Stream offset of the sheet's `BOF`. */
	offset: number;
}

/** Read option for the calculator, with `FormulaTextOptions`. */
export const FORMULA_TEXT = Symbol('formula text');

/** How formula text is written for `FORMULATEXT`. */
export interface FormulaTextOptions {
	/** Folder that a path of another workbook shows, with the separator at its end. */
	folder: (path: string) => string;
	marks: true;
}

interface SupBook {
	/** What formulas show before the file name. */
	folder: string;
	kind: 'self' | 'addin' | 'external';
	sheets: string[];
	path: string;
	externNames: string[];
}

export interface XlsGlobals {
	sheets: XlsBoundSheet[];
	sst: string[];
	/** Formatting runs of rich shared strings, by string index. */
	sstRuns: Map<number, XlsTextRun[]>;
	sstPhonetics: Map<number, XlsPhonetic>;
	fonts: XlsFont[];
	xfs: XlsXf[];
	numberFormats: Map<number, string>;
	palette: string[];
	/** Colours of the theme; missing in files of Excel 2003 and before. */
	theme?: readonly string[];
	names: XlsName[];
	externalBooks: XlsExternalBook[];
	date1904: boolean;
	activeSheet: number;
	codepage?: number;
	structureLocked: boolean;
	unsupported: string[];
	context: PtgContext;
	/** Formula text gets the marks of Excel 365. */
	marks?: boolean;
	/** Decoded-formula characters left for the whole workbook (shared-formula fan-out guard). */
	formulaBudget?: { remaining: number; retained?: number };
}

/** A long theme goes on in records with a header of their own. */
function readTheme(records: readonly XlsRecord[], at: number): readonly string[] {
	let end = at + 1;
	while (records[end]?.opcode === 0x087f) end++;
	return themeColors(records.slice(at, end).map((record) => joinedData(record).subarray(12)));
}

const STATES: readonly XlsSheetState[] = ['visible', 'hidden', 'veryHidden'];
const KINDS: Readonly<Record<number, XlsSheetKind>> = {
	0: 'worksheet',
	1: 'macro',
	2: 'chart',
	6: 'vba',
};

export const XLS_BUILTIN_NAMES: readonly string[] = [
	'Consolidate_Area',
	'Auto_Open',
	'Auto_Close',
	'Extract',
	'Database',
	'Criteria',
	'Print_Area',
	'Print_Titles',
	'Recorder',
	'Data_Form',
	'Auto_Activate',
	'Auto_Deactivate',
	'Sheet_Title',
	'_FilterDatabase',
];

interface RawName {
	name: XlsName;
	rgce: Uint8Array;
	extra: Uint8Array;
}

function parseName(data: Uint8Array): RawName {
	const r = new ByteReader(data);
	const flags = r.u16();
	r.skip(1);
	const length = r.u8();
	const cce = r.u16();
	r.skip(2);
	const itab = r.u16();
	r.skip(4);
	const wide = (r.u8() & 1) !== 0;
	const builtin = (flags & 0x20) !== 0;
	let text = r.chars(length, wide);
	if (builtin && text.length === 1) text = XLS_BUILTIN_NAMES[text.charCodeAt(0)] ?? text;
	const rgce = data.subarray(r.pos, r.pos + cce);
	const name: XlsName = {
		name: text,
		hidden: (flags & 0x01) !== 0,
		builtin,
		isFunction: (flags & 0x02) !== 0,
	};
	if (itab > 0) name.localSheet = itab - 1;
	return { name, rgce, extra: data.subarray(r.pos + cce) };
}

function parseSupBook(data: Uint8Array, paths: XlsReadOptions['externalPaths'], text?: FormulaTextOptions): SupBook {
	const r = new ByteReader(data);
	const count = r.u16();
	const marker = r.u16();
	if (marker === 0x0401) return { kind: 'self', sheets: [], path: '', folder: '', externNames: [] };
	if (marker === 0x3a01) return { kind: 'addin', sheets: [], path: '', folder: '', externNames: [] };
	r.pos = 2;
	const rawPath = r.xlString();
	const sheets: string[] = [];
	for (let i = 0; i < count && r.remaining > 0; i++) sheets.push(r.xlString());
	// VirtualPath encodes path separators as control characters; keep the file name.
	const path = rawPath.split(/[\u0001-\u0008\\/]/).pop() ?? rawPath;
	const full = paths || text ? decodeBookPath(rawPath) : undefined;
	const folder = full === undefined ? '' : text ? text.folder(full) : folderOf(full, paths);
	return { kind: 'external', sheets, path, folder, externNames: [] };
}

/** Folder of another workbook, with the separator at its end, as Excel shows it while that workbook is closed. */
export function folderOf(path: string, own: XlsReadOptions['externalPaths']): string {
	const folder = path.slice(0, path.length - bookName(path).length);
	if (typeof own !== 'string' || !own || /^(?:[a-z][a-z\d+.-]*:|\\\\)/i.test(folder)) return folder;
	const base = own.replace(/[\\/]$/, '');
	const separator = base.includes('/') ? '/' : '\\';
	// A path from the root is on the drive or share of this workbook.
	if (folder.startsWith('\\')) return (/^(?:[a-z]:|\\\\[^\\]+\\[^\\]+)/i.exec(base)?.[0] ?? '') + folder;
	return `${base}${separator}${separator === '/' ? folder.replaceAll('\\', '/') : folder}`;
}

function sheetRange(first: string, last: string): string {
	if (first === last) return quoteSheetName(first);
	const plain = quoteSheetName(first) === first && quoteSheetName(last) === last;
	return plain ? `${first}:${last}` : `'${`${first}:${last}`.replace(/'/g, "''")}'`;
}

function* externalRecords(records: readonly XlsRecord[]): Generator<{ op: number; data: Uint8Array }> {
	for (const record of records)
		if ([RT.SUPBOOK, RT.EXTERNNAME, RT.XCT, RT.CRN].includes(record.opcode as typeof RT.SUPBOOK))
			yield { op: record.opcode, data: joinedData(record) };
}

/** Parse the globals substream records (from its `BOF` to its `EOF`). */
export function parseGlobals(records: XlsRecord[], options: XlsReadOptions & { [FORMULA_TEXT]?: FormulaTextOptions } = {}): XlsGlobals {
	const text = options[FORMULA_TEXT];
	const first = records[0];
	if (!first || first.opcode !== RT.BOF) throw new XlsReadError('corrupt', 'Missing BOF record.');
	const version = first.data[0]! | (first.data[1]! << 8);
	const end = records.findIndex((record) => record.opcode === RT.EOF);
	const globals = end >= 0 ? records.slice(0, end) : records;
	if ([0x0500, 0x0600].includes(version) && globals.some((record) => record.opcode === RT.FILEPASS))
		throw new XlsReadError('encrypted', 'The workbook is password protected (encrypted).');
	if (version !== 0x0600)
		throw new XlsReadError(
			'unsupported-version',
			'Only workbooks of Excel 5.0 and later are supported; this file uses an older Excel format.',
		);

	const paletteRecord = globals.find((record) => record.opcode === RT.PALETTE);
	const palette = paletteRecord ? parsePalette(paletteRecord.data) : [...DEFAULT_XLS_PALETTE];
	const numberFormats = new Map<number, string>();
	for (const record of globals) {
		if (record.opcode !== RT.FORMAT) continue;
		const format = parseFormat(joinedData(record));
		numberFormats.set(format.id, format.code);
	}
	const themeAt = globals.findIndex((record) => record.opcode === 0x0896);
	const formatCode = (id: number): string =>
		numberFormats.get(id) ?? XLS_BUILTIN_FORMATS[id] ?? 'General';

	const out: XlsGlobals = {
		sheets: [],
		sst: [],
		sstRuns: new Map(),
		sstPhonetics: new Map(),
		fonts: [],
		xfs: [],
		numberFormats,
		palette,
		...(themeAt < 0 ? {} : { theme: readTheme(globals, themeAt) }),
		names: [],
		externalBooks: readExternalBooks(externalRecords(globals)).map(({ book }) => book),
		date1904: false,
		activeSheet: 0,
		structureLocked: false,
		unsupported: [],
		context: { sheetPrefix: () => undefined, name: () => undefined, externName: () => undefined },
	};
	const supbooks: SupBook[] = [];
	const xtis: { book: number; first: number; last: number }[] = [];
	const rawNames: RawName[] = [];
	for (const record of globals) {
		const r = new ByteReader(record.data);
		switch (record.opcode) {
			case RT.FONT:
				out.fonts.push(parseFont(record.data, palette));
				break;
			case RT.XF:
				out.xfs.push(parseXf(record.data, palette, formatCode));
				break;
			case RT.XFEXT:
				applyXfExt(record.data, out.xfs, palette);
				break;
			case RT.DATEMODE:
				out.date1904 = r.u16() === 1;
				break;
			case RT.CODEPAGE:
				out.codepage = r.u16();
				break;
			case RT.PROTECT:
				out.structureLocked = r.u16() === 1;
				break;
			case RT.WINDOW1:
				r.skip(10);
				out.activeSheet = r.u16();
				break;
			case RT.BOUNDSHEET: {
				const offset = r.u32();
				const state = STATES[r.u8() & 0x03] ?? 'visible';
				const kind = KINDS[r.u8()] ?? 'unknown';
				out.sheets.push({ offset, state, kind, name: r.shortXlString() });
				break;
			}
			case RT.SST:
				out.sst = parseSharedStrings(record, out.sstRuns, out.sstPhonetics);
				break;
			case RT.SUPBOOK:
				supbooks.push(parseSupBook(joinedData(record), options.externalPaths, text));
				break;
			case RT.EXTERNNAME: {
				const book = supbooks[supbooks.length - 1];
				const nr = new ByteReader(joinedData(record), 6);
				nr.pos = 2;
				const scope = nr.u16();
				nr.skip(2);
				const name = nr.shortXlString();
				if (!book) break;
				const { kind, path, folder, sheets } = book;
				// A name of a sheet carries that sheet; a DDE link has no sheets and stays bare.
				const owner = scope ? sheets[scope - 1] : undefined;
				const prefix =
					kind !== 'external' || !sheets.length
						? undefined
						: owner === undefined
							? quoteSheetName(folder + path)
							: quoteBookSheet(folder, path, owner);
				book.externNames.push(prefix === undefined ? name : `${prefix}!${name}`);
				break;
			}
			case RT.EXTERNSHEET: {
				const xr = new ByteReader(joinedData(record));
				const count = xr.u16();
				for (let i = 0; i < count; i++)
					xtis.push({ book: xr.u16(), first: xr.i16(), last: xr.i16() });
				break;
			}
			case RT.NAME:
				rawNames.push(parseName(joinedData(record)));
				break;
			case RT.OBPROJ:
				out.unsupported.push('VBA macros');
				break;
			case RT.SXSTREAMID:
				if (!out.unsupported.includes('pivot caches')) out.unsupported.push('pivot caches');
				break;
		}
	}

	const sheetNames = out.sheets.map((sheet) => sheet.name);
	// Prefixes are pure in the index, and an external sheet name can be tens of thousands of characters.
	const prefixes = new Map<number, string | undefined>();
	out.context = {
		sheetPrefix(ixti) {
			if (prefixes.has(ixti)) return prefixes.get(ixti);
			const prefix = sheetPrefixOf(ixti);
			prefixes.set(ixti, prefix);
			return prefix;
		},
		sheetSpans(ixti) {
			const xti = xtis[ixti];
			return xti !== undefined && xti.first !== xti.last;
		},
		nameSpans(index) {
			const raw = rawNames[index - 1];
			if (!raw?.rgce.length) return false;
			// One cell, here or on another sheet, or one constant.
			const [first] = raw.rgce as unknown as [number];
			const size = first === 0x17 ? 3 + raw.rgce[1]! * (raw.rgce[2]! & 1 ? 2 : 1) : (({ 0x1c: 2, 0x1d: 2, 0x1e: 3, 0x1f: 9 } as Record<number, number>)[first] ?? ({ 0x04: 5, 0x1a: 7 } as Record<number, number>)[first >= 0x20 ? first & 0x1f : 0]);
			return raw.rgce.length !== size;
		},
		name(index) {
			return rawNames[index - 1]?.name.name;
		},
		externNameSpans(ixti, index) {
			const xti = xtis[ixti];
			const book = xti ? supbooks[xti.book] : undefined;
			if (book?.kind === 'self') return this.nameSpans!(index);
			// Excel does not look at what a name of another workbook stands for, even while that is open.
			return book?.kind === 'external' && book.sheets.length > 0;
		},
		externName(ixti, index) {
			const xti = xtis[ixti];
			const book = xti ? supbooks[xti.book] : undefined;
			if (!book) return undefined;
			if (book.kind === 'self') {
				// A name that belongs to another sheet is written with that sheet.
				const name = rawNames[index - 1]?.name;
				const owner = name?.localSheet === undefined ? undefined : sheetNames[name.localSheet];
				return owner === undefined ? name?.name : `${quoteSheetName(owner)}!${name!.name}`;
			}
			return book.externNames[index - 1];
		},
	};
	function sheetPrefixOf(ixti: number): string | undefined {
		const xti = xtis[ixti];
		const book = xti ? supbooks[xti.book] : undefined;
		if (!xti || !book) return undefined;
		if (xti.first === -1) return '#REF';
		if (xti.first < 0) return undefined;
		if (book.kind === 'self') {
			const a = sheetNames[xti.first];
			const b = sheetNames[xti.last] ?? a;
			return a === undefined || b === undefined ? undefined : sheetRange(a, b);
		}
		if (book.kind === 'external') {
			const sheet = book.sheets[xti.first] ?? '';
			return quoteBookSheet(book.folder, book.path, sheet);
		}
		return undefined;
	}
	if (text) out.marks = true;
	for (const raw of rawNames) {
		const formula = decodeFormula(raw.rgce, raw.extra, out.context, { row: 0, col: 0 });
		if (formula !== undefined) raw.name.formula = formula;
		out.names.push(raw.name);
	}
	return out;
}
