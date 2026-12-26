/**
 * Creates an empty BIFF8 workbook: the globals substream Excel needs (default
 * font, the built-in cell styles, one window) and one empty worksheet. Every
 * further change goes through `XlsDocument`.
 *
 * @module xls-create
 */
import { checkSheetName, emptyWorksheet } from './legacy-excel-sheet-edit.js';
import {
	ByteWriter,
	needsWide,
	rec,
	serializeXlsStream,
	viewOf,
	XlsRefusal,
	type XlsRec,
} from './legacy-excel-stream-model.js';
import { DEFAULT_XLS_PALETTE, XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';
import { UnsupportedOle2EditError } from './ole2-document-base.js';
import { buildCompoundFile } from './ole2-tree-write.js';
import { XlsDocument } from './xls-document.js';

export interface XlsCreateOptions {
	/** Names of the worksheets, in tab order. Default: one sheet named `Sheet1`. */
	sheets?: readonly string[];
	/** Count dates from 1904-01-01, as old Excel for Mac did. Default: false (1900). */
	date1904?: boolean;
	/** Font of the Normal style, in which column widths count characters. Default: Arial, 10 points. */
	defaultFont?: { name?: string; size?: number };
	/**
	 * Up to 56 colours as `RRGGBB` for the entries that a workbook can change, those of `Colors(1)` to
	 * `Colors(56)` in Excel or 8 to 63 as `index` here. Entries left out keep the standard colour.
	 */
	palette?: readonly (string | undefined)[];
}

/** `CLSID_ExcelWorkbook8`, {00020820-0000-0000-C000-000000000046}. */
const EXCEL_CLSID = [0x20, 0x08, 0x02, 0, 0, 0, 0, 0, 0xc0, 0, 0, 0, 0, 0, 0, 0x46];
const NORMAL_FONTS = 4;
const STYLE_XFS = 15;
/** Style formats after the default cell format: font, number format, built-in style id. */
const NUMBER_STYLES: readonly [font: number, format: number, style: number][] = [
	[1, 43, 3],
	[1, 41, 6],
	[1, 44, 4],
	[1, 42, 7],
	[1, 9, 5],
];

const words = (...values: number[]): Uint8Array => {
	const out = new ByteWriter();
	for (const value of values) out.u16(value);
	return out.done();
};

/** `XF` without borders or fill. `parent` 0xfff marks a style format; `used` its valid parts. */
function xf(font: number, format: number, parent: number, used: number): XlsRec {
	const style = parent === 0xfff;
	return rec(
		0x00e0,
		new ByteWriter()
			.u16(font)
			.u16(format)
			.u16((parent << 4) | (style ? 0x05 : 0x01))
			.u8(0x20)
			.u8(0)
			.u8(0)
			.u8(used)
			.u32(0)
			.u32(0)
			.u16(0x20c0)
			.done(),
	);
}

interface DefaultFont {
	name: string;
	/** In twentieths of a point. */
	height: number;
}

function defaultFont(input: XlsCreateOptions['defaultFont']): DefaultFont {
	if (input === undefined) return { name: 'Arial', height: 200 };
	const { name = 'Arial', size = 10 } = input ?? { name: '' };
	const valid =
		typeof name === 'string' &&
		name.trim() !== '' &&
		name.length <= 31 &&
		!/[\u0000-\u001f]/.test(name) &&
		typeof size === 'number' &&
		size >= 1 &&
		size <= 409;
	if (!valid) throw new UnsupportedOle2EditError('invalid-default-font');
	return { name, height: Math.round(size * 20) };
}

/** Rows as high as Excel makes them for a font at 96 dpi, as a multiple of the font size; it measures them again itself. */
const ROW_HEIGHTS: Readonly<Record<string, number>> = { arial: 1.275, calibri: 1.36, verdana: 1.31, 'times new roman': 1.31 };
function lineHeight({ name, height }: DefaultFont): number {
	return Math.min(8190, Math.round((height / 15) * (ROW_HEIGHTS[name.toLowerCase()] ?? 1.3)) * 15);
}

/** The first entries of the palette are fixed. */
const FIXED_COLORS = 8;

function paletteRecords(colors: XlsCreateOptions['palette']): XlsRec[] {
	if (colors === undefined) return [];
	const standard = DEFAULT_XLS_PALETTE.slice(FIXED_COLORS);
	if (!Array.isArray(colors) || colors.length > standard.length) throw new UnsupportedOle2EditError('invalid-palette');
	const data = new ByteWriter().u16(standard.length);
	for (const [i, usual] of standard.entries()) {
		const color: unknown = colors[i] ?? usual;
		if (typeof color !== 'string' || !/^[\da-f]{6}$/i.test(color)) throw new UnsupportedOle2EditError('invalid-palette');
		const value = Number.parseInt(color, 16);
		data.u8(value >> 16).u8((value >> 8) & 0xff).u8(value & 0xff).u8(0);
	}
	return [rec(0x0092, data.done())];
}

function globalRecords(name: string, date1904: boolean, normal: DefaultFont, palette: readonly XlsRec[]): { records: XlsRec[]; bound: XlsRec } {
	const wideFont = needsWide(normal.name);
	const font = new ByteWriter().u16(normal.height).u16(0).u16(0x7fff).u16(400).u16(0).u8(0)
		// The font family; 0 lets Excel look the name up.
		.u8(normal.name === 'Arial' ? 2 : 0)
		.u8(0)
		.u8(0);
	const fontData = font
		.u8(normal.name.length)
		.u8(wideFont ? 1 : 0)
		.chars(normal.name, wideFont)
		.done();
	const wide = needsWide(name);
	const bound = rec(
		0x0085,
		new ByteWriter().u32(0).u16(0).u8(name.length).u8(wide ? 1 : 0).chars(name, wide).done(),
	);
	const records = [
		// Workbook globals, written by a build that supports every BIFF8 record.
		rec(0x0809, words(0x0600, 0x0005, 0x4f5a, 0x07cd, 0x00c1, 0x0002, 0x0806, 0)),
		rec(0x00e1, words(1200)),
		rec(0x00c1, words(0)),
		rec(0x00e2, []),
		// The user name field has a fixed size and is padded with spaces.
		rec(0x005c, new ByteWriter().u16(1).u8(0).bytes(new Uint8Array(109).fill(0x20)).done()),
		rec(0x0042, words(1200)),
		rec(0x0161, words(0)),
		rec(0x013d, words(1)),
		rec(0x009c, words(17)),
		rec(0x0019, words(0)),
		rec(0x0012, words(0)),
		rec(0x0013, words(0)),
		rec(0x01af, words(0)),
		rec(0x01bc, words(0)),
		rec(0x003d, words(0, 0, 0x4000, 0x2000, 0x0038, 0, 0, 1, 600)),
		rec(0x0040, words(0)),
		rec(0x008d, words(0)),
		rec(0x0022, words(date1904 ? 1 : 0)),
		rec(0x000e, words(1)),
		rec(0x01b7, words(0)),
		rec(0x00da, words(0)),
		...Array.from({ length: NORMAL_FONTS }, () => rec(0x0031, fontData.slice())),
	];
	for (const id of [5, 6, 7, 8, 42, 41, 44, 43]) {
		const code = XLS_BUILTIN_FORMATS[id]!;
		records.push(
			rec(0x041e, new ByteWriter().u16(id).u16(code.length).u8(0).chars(code, false).done()),
		);
	}
	records.push(xf(0, 0, 0xfff, 0));
	// Two outline styles for each of the first fonts, then unused style formats.
	for (let i = 1; i < STYLE_XFS; i++) records.push(xf(i < 3 ? 1 : i < 5 ? 2 : 0, 0, 0xfff, 0xf4));
	records.push(xf(0, 0, 0, 0));
	for (const [index, format] of NUMBER_STYLES) records.push(xf(index, format, 0xfff, 0xf8));
	NUMBER_STYLES.forEach(([, , style], i) => {
		records.push(rec(0x0293, new ByteWriter().u16(0x8000 | (STYLE_XFS + 1 + i)).u8(style).u8(0xff).done()));
	});
	records.push(
		rec(0x0293, [0x00, 0x80, 0x00, 0xff]),
		rec(0x0160, words(0)),
		...palette,
		bound,
		rec(0x008c, words(1, 1)),
		// No calculation engine has seen the file, so Excel calculates it when it opens.
		rec(0x01c1, words(0x01c1, 0, 0, 0)),
		rec(0x00fc, new Uint8Array(8)),
		rec(0x00ff, words(8)),
		rec(0x000a, []),
	);
	return { records, bound };
}

/**
 * A new workbook with empty worksheets, Arial 10 as its default font unless
 * the options name another, and the standard palette unless they have colours. Refuses names Excel does not accept.
 */
export function createXls(options: XlsCreateOptions = {}): XlsDocument {
	const names = options.sheets === undefined ? ['Sheet1'] : [...options.sheets];
	const [first, ...rest] = names;
	if (first === undefined) throw new UnsupportedOle2EditError('sheet-required');
	try {
		checkSheetName(first, []);
	} catch (error) {
		if (error instanceof XlsRefusal) throw new UnsupportedOle2EditError(error.reason);
		throw error;
	}
	const normal = defaultFont(options.defaultFont);
	const { records, bound } = globalRecords(first, options.date1904 === true, normal, paletteRecords(options.palette));
	const sheet = emptyWorksheet(records[0]!, undefined);
	const rows = sheet.records.find((record) => record.op === 0x0225)!;
	viewOf(rows.data).setUint16(2, lineHeight(normal), true);
	const window = sheet.records.find((record) => record.op === 0x023e)!;
	// The first tab is selected and active.
	viewOf(window.data).setUint16(0, 0x06b6, true);
	const stream = serializeXlsStream({
		globals: records,
		substreams: [sheet],
		bounds: new Map([[bound, sheet]]),
		padding: 0,
	});
	const bytes = buildCompoundFile([{ path: ['Workbook'], data: stream }], {
		rootClsid: Uint8Array.from(EXCEL_CLSID),
	});
	const document = new XlsDocument(bytes);
	if (!rest.length) return document;
	for (const name of rest) document.addSheet(name);
	// A new document starts unchanged, however many sheets it has.
	return new XlsDocument(document.serialize());
}
