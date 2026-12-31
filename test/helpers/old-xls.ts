/**
 * Builds small files of Excel 2, 3 and 4 record by record, after the layouts in OpenOffice's
 * documentation of the Excel file format. No current program writes these versions.
 */
import { ByteWriter } from '../../src/legacy-excel-stream-model.js';

export type Version = 2 | 3 | 4;
export type Bytes = readonly number[] | Uint8Array;

export const u16 = (...values: number[]): number[] => values.flatMap((value) => [value & 0xff, (value >>> 8) & 0xff]);
export const f64 = (value: number): number[] => [...new ByteWriter().f64(value).done()];
export const ascii = (text: string): number[] => Array.from(text, (char) => char.charCodeAt(0));
export const text8 = (text: string): number[] => [text.length, ...ascii(text)];
export const rec = (op: number, ...data: Bytes[]): number[] => {
	const bytes = data.flatMap((part) => [...part]);
	return [...u16(op, bytes.length), ...bytes];
};
export const bof = (version: Version, kind = 0x10): number[] =>
	version === 2 ? rec(0x0009, u16(2, kind)) : rec(version === 3 ? 0x0209 : 0x0409, u16(version << 8, kind, 0));
export const EOF = rec(0x000a);

/** A cell reference with relative row and column, or with neither. */
export const cell = (row: number, col: number, relative = true): number[] => [...u16(row | (relative ? 0xc000 : 0)), col];
export const area = (r1: number, r2: number, c1: number, c2: number, relative = true): number[] => {
	const flags = relative ? 0xc000 : 0;
	return [...u16(r1 | flags, r2 | flags), c1, c2];
};

/** Tokens whose layout differs between the versions. */
export function tokens(version: Version) {
	const old = version === 2;
	const size = (value: number): number[] => (old ? [value] : u16(value));
	const id = (value: number): number[] => (version === 4 ? u16(value) : [value]);
	return {
		int: (value: number) => [0x1e, ...u16(value)],
		str: (text: string) => [0x17, ...text8(text)],
		ref: (row: number, col: number, relative = true) => [0x44, ...cell(row, col, relative)],
		area: (r1: number, r2: number, c1: number, c2: number, relative = true) => [0x25, ...area(r1, r2, c1, c2, relative)],
		func: (value: number) => [0x41, ...id(value)],
		funcVar: (count: number, value: number) => [0x42, count, ...id(value)],
		name: (index: number) => [0x43, ...u16(index), ...new Array<number>(old ? 5 : 8).fill(0)],
		sum: [0x19, 0x10, ...size(0)],
		jumpIfFalse: (distance: number) => [0x19, 0x02, ...size(distance)],
		jump: (distance: number) => [0x19, 0x08, ...size(distance)],
		choose: (...distances: number[]) => [0x19, 0x04, ...size(distances.length - 1), ...distances.flatMap(size)],
		array: [0x60, ...new Array<number>(old ? 6 : 7).fill(0)],
		memFunc: (length: number) => [0x29, ...size(length)],
		sheet: (link: number) => [0x1a, ...new Array<number>(old ? 4 : 6).fill(0), ...u16(link), ...size(0)],
		endSheet: [0x1b, ...new Array<number>(old ? 3 : 4).fill(0)],
		exp: (row: number, col: number) => [0x01, ...u16(row), ...size(col)],
		table: (row: number, col: number) => [0x02, ...u16(row), ...size(col)],
		size,
	};
}

/** Records of a sheet, with one number for each cell format. */
export function records(version: Version) {
	const old = version === 2;
	const t = tokens(version);
	const head = (row: number, col: number, xf: number): number[] => [...u16(row, col), ...(old ? [xf, 0, 0] : u16(xf))];
	const op = (value: number): number => (old ? value : value | 0x0200);
	return {
		number: (row: number, col: number, value: number, xf = 0) => rec(op(3), head(row, col, xf), f64(value)),
		/** `INTEGER` of Excel 2 or an `RK` number. */
		integer: (row: number, col: number, value: number, xf = 0) =>
			old ? rec(2, head(row, col, xf), u16(value)) : rec(0x027e, head(row, col, xf), u16(((value << 2) | 2) & 0xffff, value >>> 14)),
		label: (row: number, col: number, text: string, xf = 0) =>
			rec(op(4), head(row, col, xf), old ? text8(text) : [...u16(text.length), ...ascii(text)]),
		boolErr: (row: number, col: number, value: number, error: number, xf = 0) => rec(op(5), head(row, col, xf), [value, error]),
		blank: (row: number, col: number, xf: number) => rec(op(1), head(row, col, xf)),
		formula: (row: number, col: number, result: number | string, code: readonly number[], extra: readonly number[] = [], xf = 0) => [
			...rec(old ? 6 : version === 3 ? 0x0206 : 0x0406,
				head(row, col, xf), typeof result === 'number' ? f64(result) : [0, 0, 0, 0, 0, 0, 0xff, 0xff], old ? [0] : u16(0), t.size(code.length), code, extra),
			...(typeof result === 'string' ? rec(op(7), old ? text8(result) : [...u16(result.length), ...ascii(result)]) : []),
		],
		array: (r1: number, r2: number, c1: number, c2: number, code: readonly number[], extra: readonly number[] = []) =>
			rec(op(0x21), u16(r1, r2), [c1, c2], old ? [0] : u16(0), t.size(code.length), code, extra),
		name: (name: string | number, code: readonly number[], flags = 0) => {
			const text = typeof name === 'number' ? [name] : ascii(name);
			return old
				? rec(0x18, [0, 0, 0, text.length, code.length], text, code, [code.length])
				: rec(0x0218, u16(flags | (typeof name === 'number' ? 0x20 : 0)), [0, text.length], u16(code.length), text, code);
		},
		link: (text: string) => rec(0x17, text8(text)),
		externalName: (name: string, code: readonly number[]) =>
			old ? rec(0x23, text8(name), t.size(code.length), code) : rec(0x0223, u16(0), text8(name), t.size(code.length), code),
		note: (row: number, col: number, text: string) => rec(0x1c, u16(row, col, text.length), ascii(text)),
		row: (row: number, height: number) =>
			old ? rec(8, u16(row, 0, 0, height), u16(0), [0], u16(0)) : rec(0x0208, u16(row, 0, 0, height, 0, 0, 0x0140, 0)),
	};
}

/** Fonts, formats and cell formats: standard, 0.00 in bold red, a date, and shaded with borders at the centre. */
export function styles(version: Version): number[] {
	const formats = ['General', '0', '0.00', '#,##0', '#,##0.00', '0.000"kg"', 'm/d/yy'];
	if (version === 2) {
		const font = (height: number, flags: number, name: string, color: number) =>
			[...rec(0x31, u16(height, flags), text8(name)), ...rec(0x45, u16(color))];
		const xf = (index: number, format: number, look: number) => rec(0x43, [index, 0, format | 0x40, look]);
		return [
			...font(200, 0, 'Arial', 0x7fff), ...font(200, 1, 'Arial', 2), ...font(200, 0, 'Arial', 0x7fff), ...font(200, 0, 'Arial', 0x7fff),
			...rec(0x1f, u16(formats.length)), ...formats.flatMap((format) => rec(0x1e, text8(format))),
			...xf(0, 0, 0), ...xf(1, 2, 0), ...xf(0, 6, 0), ...xf(0, 0, 0x80 | 0x78 | 2), ...xf(0, 5, 0),
		];
	}
	const font = (height: number, flags: number, name: string, color: number) => rec(0x0231, u16(height, flags, color), text8(name));
	const xf = (index: number, format: number, options: { style?: boolean; align?: number; area?: number; line?: number }) => {
		const { style = false, align = 0, area = 0xce00, line = 0 } = options;
		const type = 1 | (style ? 4 : 0);
		const parent = style ? 0xfff : 0;
		const head = version === 3
			? [index, format, type, 0xfc, ...u16(align | (parent << 4))]
			: [index, format, ...u16(type | (parent << 4)), align | 0x20, 0xfc];
		return rec(version === 3 ? 0x0243 : 0x0443, head, u16(area, line | (line << 8), line | (line << 8)));
	};
	return [
		...font(200, 0, 'Arial', 0x7fff), ...font(200, 1, 'Arial', 10), ...font(200, 0, 'Arial', 0x7fff), ...font(200, 0, 'Arial', 0x7fff),
		...formats.flatMap((format) => (version === 3 ? rec(0x1e, text8(format)) : rec(0x041e, u16(0), text8(format)))),
		...Array.from({ length: 15 }, () => xf(0, 0, { style: true })).flat(),
		...xf(0, 0, {}), ...xf(1, 2, {}), ...xf(0, 6, {}),
		// Yellow on black in a pattern of dots, and medium blue lines.
		...xf(0, 0, { align: 2, area: 17 | (8 << 6) | (13 << 11), line: 2 | (12 << 3) }),
		...xf(0, 5, {}),
		...rec(0x0293, u16(0x8000), [0, 0xff]),
	];
}

export interface SheetParts {
	/** Replaces the links, names and cells. */
	content?: readonly number[];
	kind?: number;
	/** Records after the cells. */
	end?: readonly number[];
}

/** A whole file with everything the tests look at. */
export function oldSheet(version: Version, { content, kind = 0x10, end = [] }: SheetParts = {}): number[] {
	const old = version === 2;
	const panes = old
		? [...rec(0x3e, [0, 1, 1, 1, 1], u16(1, 1), [1], [0, 0, 0, 0]), ...rec(0x41, u16(1, 1, 1, 1), [0])]
		: [...rec(0x023e, u16(0x00be, 1, 1), [0, 0, 0, 0]), ...rec(0x41, u16(1, 1, 1, 1), [0])];
	return [
		...bof(version, kind),
		...rec(0x42, u16(0x04e4)),
		...rec(0x3d, u16(300, 200, 9000, 6000), [0, 0]),
		...rec(0x14, text8('&LOld &P')), ...rec(0x26, f64(0.5)), ...rec(0x2b, u16(1)),
		...styles(version),
		...(old ? rec(0x25, u16(255)) : rec(0x0225, u16(0, 255))),
		...rec(0x55, u16(9)),
		...(old ? [...rec(0x24, [1, 1], u16(20 * 256)), ...rec(0x24, [8, 8], u16(0))] : [...rec(0x7d, u16(1, 1, 20 * 256, 15, 0, 0)), ...rec(0x7d, u16(8, 8, 9 * 256, 15, 1, 0))]),
		...(content ?? body(version)),
		...panes,
		...rec(0x1d, [3], u16(2, 1, 0, 1, 2, 2), [1, 1]),
		...end,
		...EOF,
	];
}

/** Results that Excel gives for the formulas of `body`. */
export const RESULTS: readonly (readonly [row: number, col: number, formula: string, value: number | string])[] = [
	[0, 1, 'SUM(A2:A5)', 100],
	[1, 1, 'IF(A2>15,"big","small")', 'small'],
	[2, 1, 'CHOOSE(2,A2,A3,A4)', 20],
	[3, 1, 'VLOOKUP(20,A2:A5,1)', 20],
	[4, 1, 'TRUNC(A2/4)', 2],
	[0, 2, 'TOTAL*2', 200],
	[1, 2, 'SUM({1,2;3,4})', 10],
	[4, 2, '"x"&"y"', 'xy'],
	[5, 2, 'SUM((A2:A3,A5))', 70],
	[6, 2, 'ABOVE', 70],
	[7, 2, "SUM([OTHER.XLS]OTHER!$A$1:$A$2)", 3],
];

function body(version: Version): number[] {
	const r = records(version), t = tokens(version);
	const [standard, bold, date, shaded, weight] = version === 2 ? [0, 1, 2, 3, 4] : [15, 16, 17, 18, 19];
	const branches = [t.ref(1, 0), t.ref(2, 0), t.ref(3, 0)];
	const jumps = 3 * t.jump(0).length;
	const table = 4 * t.size(0).length;
	const covered = [...t.area(1, 2, 0, 0), 0x24, ...cell(4, 0), 0x10];
	const code: Record<string, readonly number[]> = {
		'0,1': [...t.area(1, 4, 0, 0), ...t.sum],
		'1,1': [
			...t.ref(1, 0), ...t.int(15), 0x0d, ...t.jumpIfFalse(t.str('big').length + t.jump(0).length), ...t.str('big'),
			...t.jump(t.str('small').length + t.jump(0).length + t.funcVar(3, 1).length - 1), ...t.str('small'),
			...t.jump(t.funcVar(3, 1).length - 1), ...t.funcVar(3, 1),
		],
		'2,1': [
			...t.int(2), ...t.choose(table, table + 4 + jumps / 3, table + 8 + (jumps * 2) / 3, table + 12 + jumps),
			...branches[0]!, ...t.jump(8 + jumps / 1.5 + t.funcVar(4, 100).length - 1),
			...branches[1]!, ...t.jump(4 + jumps / 3 + t.funcVar(4, 100).length - 1),
			...branches[2]!, ...t.jump(t.funcVar(4, 100).length - 1), ...t.funcVar(4, 100),
		],
		'3,1': [...t.int(20), ...t.area(1, 4, 0, 0), ...t.int(1), ...(version < 4 ? t.func(102) : t.funcVar(3, 102))],
		'4,1': [...t.ref(1, 0), ...t.int(4), 0x06, ...t.func(197)],
		'0,2': [...t.name(1), ...t.int(2), 0x05],
		'1,2': [...t.array, ...t.funcVar(1, 4)],
		'4,2': [...t.str('x'), ...t.str('y'), 0x08],
		'5,2': [...t.memFunc(covered.length), ...covered, 0x15, ...t.funcVar(1, 4)],
		'6,2': t.name(2),
		'7,2': [...t.sheet(1), ...t.area(0, 1, 0, 0, false), ...t.endSheet, ...t.funcVar(1, 4)],
	};
	const constant = [2, ...u16(2), 1, ...f64(1), 1, ...f64(2), 1, ...f64(3), 1, ...f64(4)];
	const values = (row: number): number[] => RESULTS.filter(([at]) => at === row)
		.flatMap(([, col, , result]) => r.formula(row, col, result, code[`${row},${col}`]!, row === 1 && col === 2 ? constant : [], standard));
	return [
		...r.link('\x01OTHER.XLS'),
		...(version === 2 ? [] : [...rec(0x59, u16(2)), ...[1, 2].flatMap((value) => rec(0x5a, [0, 0], u16(value - 1), [1], f64(value)))]),
		...r.name('TOTAL', [0x44, ...cell(0, 1, false)]),
		// The cell above, wherever the name is used.
		...r.name('ABOVE', [0x4c, ...u16(0xc000 | 0x3fff), 0]),
		...(version === 2 ? r.name('Print_Area', [0x25, ...area(0, 7, 0, 3, false)]) : r.name(6, [0x25, ...area(0, 7, 0, 3, false)])),
		...r.row(0, 600),
		...r.label(0, 0, 'Old \xe9t\xe9', shaded), ...values(0), ...r.boolErr(0, 3, 1, 0, standard),
		...r.integer(1, 0, 10, standard), ...values(1), ...r.boolErr(1, 3, 0x2a, 1, standard),
		...r.integer(2, 0, 20, standard), ...values(2),
		...r.formula(2, 2, 20, t.exp(2, 2), [], standard), ...r.array(2, 3, 2, 2, [0x45, ...area(1, 2, 0, 0), ...t.int(2), 0x05]),
		...r.number(2, 3, 1.5, bold),
		...r.integer(3, 0, 30, standard), ...values(3), ...r.formula(3, 2, 40, t.exp(2, 2), [], standard), ...r.number(3, 3, 32000, date),
		...r.integer(4, 0, 40, standard), ...values(4), ...r.number(4, 3, 2.5, weight),
		...values(5), ...values(6), ...values(7), ...r.blank(7, 3, shaded),
		// A table of A2/2 for the values 4 and 6 in A2.
		...r.formula(0, 6, 5, [...t.ref(1, 0), ...t.int(2), 0x06], [], standard),
		...r.number(1, 5, 4, standard), ...r.formula(1, 6, 2, t.table(1, 6), [], standard),
		...(version === 2 ? rec(0x36, u16(1, 2), [6, 6, 0, 0], u16(1, 0)) : rec(0x0236, u16(1, 2), [6, 6], u16(0, 1, 0, 0, 0))),
		...r.number(2, 5, 6, standard), ...r.formula(2, 6, 3, t.table(1, 6), [], standard),
		...r.note(0, 0, 'A note'),
	];
}

/** A drawing of Excel 3 or 4 over the cells from `row` and `col`, with an optional text whose characters from `bold` on use font 1. */
export function drawing(version: Version, id: number, type: number, row: number, col: number, text?: string, bold = 0, macro: readonly number[] = []): number[] {
	const pad = (bytes: readonly number[]): number[] => [...bytes, ...new Array<number>(bytes.length & 1).fill(0)];
	const look = [...[9, 13, 1, 0], ...[12, 0, 1, 0], ...u16(0)];
	const runs = text === undefined ? [] : [...u16(0, 0, 0, 0), ...u16(bold, 1, 0, 0), ...u16(text.length, 0, 0, 0)];
	const common = [...u16(id, 0, type, id, 0x6011), ...u16(col, 0, row, 0, col + 2, 0, row + 3, 0), ...u16(macro.length, 0xff)];
	const body = text === undefined ? (type === 1 ? [12, 0, 1, 0, 0, 0, 0, 0] : look)
		: [...look, ...u16(text.length, 0, runs.length, 0, 0, 0x0212, 0), 0, 0, 0, 0, 0, 0, 0, 0];
	return rec(0x5d, common, body, pad(macro), text === undefined ? [] : [...pad(ascii(text)), ...runs]);
}

/** An Excel 4 workbook with a sheet, a macro sheet, a chart and references between them. */
export function oldWorkbookOfAll(): number[] {
	const r = records(4), t = tokens(4);
	const code = (...parts: (readonly number[])[]): number[] => parts.flatMap((part) => [...part]);
	return oldWorkbook([
		{ name: 'First', stream: oldSheet(4, { end: code(drawing(4, 1, 2, 10, 0), drawing(4, 2, 6, 10, 4, 'Box text', 4), drawing(4, 3, 1, 15, 0)) }) },
		{
			name: 'Second one',
			stream: oldSheet(4, {
				content: code(
					r.link('\x01\x09First'),
					r.name('LOCAL', [0x44, ...cell(1, 0, false)]),
					// A name of another sheet stands for the reference to it.
					r.name('\x01A', code(t.sheet(1), t.area(1, 4, 0, 0, false), t.endSheet), 1),
					r.formula(0, 0, 10, code(t.sheet(1), t.ref(1, 0), t.endSheet), [], 15),
					r.formula(1, 0, 11, code(t.ref(0, 0), t.int(1), [0x03]), [], 16),
					r.formula(2, 0, 100, code([0x23, ...t.name(2).slice(1)], t.funcVar(1, 4)), [], 15),
					r.formula(3, 0, 22, code(t.name(1), t.int(2), [0x05]), [], 15),
				),
			}),
		},
		{ name: 'Orders', stream: oldSheet(4, { kind: 0x40, content: r.formula(0, 0, 0, code(t.funcVar(0, 55)), [], 15) }) },
		{ name: 'Picture', stream: [...bof(4, 0x20), ...EOF] },
	], code(rec(0x12, u16(1)), r.name('RATE', t.int(7))));
}

/** An Excel 4 workbook: global records and named sheets, each with a kind and its records. */
export function oldWorkbook(sheets: readonly { name: string; stream: readonly number[] }[], globals: readonly number[] = []): number[] {
	// Excel 16 finds a sheet through the window that shows it. They count from 1.
	const windows = sheets.flatMap((_, i) => [...rec(0x38, u16(i + 1, 0x10)), ...rec(0x3d, u16(300, 200, 9000, 6000), [0, 0])]);
	const about = [...rec(0x42, u16(0x04e4)), ...windows, ...rec(0x38, u16(0, 0x100)), ...rec(0x3d, u16(300, 200, 9000, 6000), [0, 0]), ...globals];
	const list = sheets.flatMap(({ name }) => rec(0x85, text8(name)));
	return [
		...bof(4, 0x100), ...about,
		// The place of the first sheet, and the names, without which Excel 16 finds none.
		...rec(0x8e, u16(bof(4).length + about.length + 8 + list.length, 0)), ...list,
		...sheets.flatMap(({ name, stream }) => [...rec(0x8f, u16(stream.length & 0xffff, stream.length >>> 16), text8(name)), ...stream]),
		...EOF,
	];
}

export interface OldChartParts {
	/** An own sheet has no drawing around it. */
	alone?: boolean;
	/** Files only: a chart next to its data has references to that sheet. */
	source?: string;
	/** Shows a cell in the title and in the text at a place of its own: its row and column. */
	linked?: [number, number];
}
/**
 * Two series over B1:C3 with categories in A1:A3, the second one as a line of an overlay, with a
 * title, a legend, a text and an arrow. With an overlay
 * Excel 2 keeps the values behind room for more points.
 */
export function chart(version: Version, { alone = false, source = '\x02', linked }: OldChartParts = {}): number[] {
	const none = u16(0, 0);
	const group = (parts: readonly number[][]): number[] => [...rec(0x1033), ...parts.flat(), ...rec(0x1034)];
	const line = (color: number[], style = 0, automatic = 0): number[] => rec(0x1007, [...color, 0], u16(style, 0xffff, automatic));
	const fill = (color: number[]): number[] => rec(0x100a, [...color, 0, 255, 255, 255, 0], u16(1, 0));
	const no = rec(0x1004, [0, 1, 0, 0, 0, 0, 0, 0]);
	const cells = (id: number, col: number, r1 = 0, r2 = 2): number[] => rec(0x1004, [id, 2, 0, 0, 0, 1, 0, 0], u16(r1, r2), [col, col]);
	const literal = (text: string): number[] => rec(0x100d, [0, 0], text8(text));
	const place = (x: number, y: number, w: number, h: number): number[] => u16(x, 0, y, 0, w, 0, h, 0);
	const text = (flags: number, at: number[], color = [0, 0, 0]): number[] => rec(0x1025, [2, 2], u16(1), [...color, 0], at, u16(flags));
	const series = (at: number, name: string): number[] => [
		...rec(0x1003, u16(1, 1, 3, 3)),
		...group([
			no, literal(name), cells(1, at + 1), cells(2, 0), rec(0x1006, u16(0xffff, at)),
			group([line([255, 0, 0]), fill(at ? [0, 0, 255] : [0, 128, 0]), rec(0x100b, u16(0)), rec(0x1009, [0, 0, 0, 0, 0, 0, 0, 0], u16(2, 1))]),
		]),
	];
	const axis = (id: number, parts: number[][]): number[] => [...rec(0x101d, u16(id), id ? place(0, 300, 6000, 3000) : place(400, 0, 6000, 3000)), ...group(parts)];
	const format = (type: number[], parts: number[][]): number[] => [
		...rec(0x1014, place(0, 0, 8000, 5000), u16(0)), ...group([type, rec(0x1022, none, none, u16(0x0f)), ...parts]),
	];
	const row = version === 2 ? 6 : 3;
	const number = (r: number, col: number, value: number): number[] =>
		version === 2 ? rec(3, u16(r, col), [0, 0, 0], f64(value)) : rec(0x203, u16(r, col, 0), f64(value));
	const points = [
		...[0, 1, 2].flatMap((r) => number(r, 0, r + 1)), ...[0, 1, 2].flatMap((r) => number(r, 1, r + 1)),
		...[0, 1, 2].flatMap((r) => number(r + row, 0, (r + 1) * 10)), ...[0, 1, 2].flatMap((r) => number(r + row, 1, (r + 1) * 5)),
	];
	const frame = group([line([0, 0, 0]), fill([255, 255, 0])]);
	const body = [
		...bof(version, 0x20), ...rec(0x14, text8('&f')), ...rec(0x26, f64(0.75)), ...rec(0x16, u16(1)), ...rec(0x17, text8(source)),
		...rec(0x1001, u16(0)), ...rec(0x1002, place(0, 0, 8000, 5000)),
		...group([
			series(0, 'Tall'), series(1, 'Flat'),
			format(rec(0x1017, u16(0, 50, 0)), [
				rec(0x1015, place(6500, 300, 1200, 800), [3, 1], u16(3)), group([text(0xb1, place(0, 0, 0, 0)), group([no])]),
				axis(0, [rec(0x1020, u16(1, 1, 1, 1))]), axis(1, [rec(0x1021, u16(1)), line([128, 128, 128], 1)]),
			]),
			format(rec(0x1018, u16(0)), [rec(0x1016, u16(1, 1)), axis(0, []), axis(1, [])]),
			text(0x80, place(2000, 4500, 1500, 400)), group([linked ? cells(0, linked[1], linked[0], linked[0]) : no, literal('Heading'), rec(0x1027, u16(1, 0, 0))]),
			text(0x80, place(1000, 3500, 1500, 400), [255, 0, 0]), group([linked ? cells(0, linked[1], linked[0], linked[0]) : no, literal('A remark'), rec(0x1032, u16(0, 0)), frame, rec(0x1037, u16(100, 1067, 0))]),
			rec(0x102d, u16(1000, 0, 3000, 0, 2500, 0, 2000, 0), u16(0)), group([line([0, 0, 255]), rec(0x102f, [1, 1, 1, 0]), rec(0x1037, u16(100, 900, 0)), rec(0x1038, u16(350, 567, 0))]),
		]),
		...(version === 2 ? rec(0, u16(0, 12, 0, 2)) : rec(0x200, u16(0, 6, 0, 2, 0))), ...points, ...EOF,
	];
	if (alone) return body;
	const common = [...u16(1, 0, 5, 1, 0x2616), ...u16(4, 0, 2, 0, 10, 0, 20, 0), ...u16(0, 0)];
	return [...rec(0x5d, common, [0x18, 0x19, 1, 1], [0x18, 0, 0, 1], u16(0), new Array<number>(18).fill(0)), ...body];
}
