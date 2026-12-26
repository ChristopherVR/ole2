/**
 * Positions of drawing objects on a worksheet. BIFF8 stores no size: an object
 * reaches from a point inside one cell to a point inside another
 * (`OfficeArtClientAnchorSheet`, MS-XLS 2.5.193). `SheetGrid` converts between
 * those points and lengths, using the column widths and row heights Excel has at
 * 96 dpi. On a screen with another resolution Excel rounds columns differently,
 * so lengths can deviate by a few percent, cells never.
 *
 * @module legacy-excel-anchor
 */
import { fontLine } from './legacy-excel-font-heights.js';
import { refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** A point inside a cell; `x` and `y` are fractions of its width and height. */
export interface XlsCellPoint {
	row: number;
	col: number;
	x: number;
	y: number;
}

/** What happens to an object when Excel resizes or moves the cells under it. */
export type XlsObjectPlacement = 'moveAndSize' | 'move' | 'free';

export interface XlsAnchor {
	from: XlsCellPoint;
	to: XlsCellPoint;
	placement: XlsObjectPlacement;
}

/** A rectangle in points from the top left corner of the sheet. */
export interface XlsBounds {
	left: number;
	top: number;
	width: number;
	height: number;
}

/**
 * Where to put an object. The top left corner is a cell with an optional offset
 * in points; the size is `width` and `height` in points, or the cell `to` whose
 * top left corner (plus offset) is the bottom right corner of the object.
 */
export interface XlsPlacementInput {
	row?: number;
	col?: number;
	offsetX?: number;
	offsetY?: number;
	width?: number;
	height?: number;
	to?: { row: number; col: number; offsetX?: number; offsetY?: number };
	placement?: XlsObjectPlacement;
}

const PLACEMENTS: readonly XlsObjectPlacement[] = ['moveAndSize', 'free', 'move', 'free'];
const ROWS = 65536;
const COLS = 256;
const X_UNITS = 1024;
const Y_UNITS = 256;
const MAX_LENGTH = 1e6;
/** Width of a digit, as a fraction of the font size. */
const DIGIT_WIDTHS: Readonly<Record<string, number>> = {
	'aptos narrow': 0.49,
	arial: 0.556,
	calibri: 0.507,
	cambria: 0.554,
	'courier new': 0.6,
	helvetica: 0.556,
	'segoe ui': 0.539,
	tahoma: 0.546,
	'times new roman': 0.5,
	verdana: 0.636,
};

/** Decode an anchor payload; undefined when it is not a sheet anchor. */
export function readAnchor(data: Uint8Array | undefined): XlsAnchor | undefined {
	if (!data || data.length < 18) return undefined;
	const view = viewOf(data);
	const u16 = (at: number): number => view.getUint16(at, true);
	const point = (at: number): XlsCellPoint => ({
		row: u16(at + 4),
		col: u16(at),
		x: Math.min(u16(at + 2) / X_UNITS, 1),
		y: Math.min(u16(at + 6) / Y_UNITS, 1),
	});
	return { from: point(2), to: point(10), placement: PLACEMENTS[u16(0) & 3]! };
}

export function writeAnchor({ from, to, placement }: XlsAnchor): Uint8Array {
	const flags = PLACEMENTS.indexOf(placement);
	if (flags < 0) refuse('invalid-placement');
	const data = new Uint8Array(18);
	const view = viewOf(data);
	view.setUint16(0, flags === 1 ? 3 : flags, true);
	[from, to].forEach(({ row, col, x, y }, i) => {
		view.setUint16(2 + i * 8, col, true);
		view.setUint16(4 + i * 8, Math.min(X_UNITS - 1, Math.round(x * X_UNITS)), true);
		view.setUint16(6 + i * 8, row, true);
		view.setUint16(8 + i * 8, Math.min(Y_UNITS - 1, Math.round(y * Y_UNITS)), true);
	});
	return data;
}

const length = (value: number | undefined, fallback: number): number => {
	const result = value ?? fallback;
	if (typeof result !== 'number' || !(result >= 0 && result <= MAX_LENGTH))
		refuse('invalid-placement');
	return result;
};

/** Column widths and row heights of one sheet, in points. */
export class SheetGrid {
	readonly #cols: number[] = [];
	readonly #rows = new Map<number, number>();
	#defaultRow = 12.75;

	/** Columns are whole pixels wide, so their width in points depends on the resolution of the screen. */
	constructor(globals: readonly XlsRec[], sheet: readonly XlsRec[], dpi = 96) {
		const px = 72 / dpi;
		const font = globals.find((record) => record.op === 0x0031)?.data;
		const digit = digitWidth(font, dpi);
		// Excel fits rows without a height of their own to the screen as well.
		const fitted = dpi === 96 ? undefined : usualRow(font, dpi);
		let stored: number | undefined;
		let chars = 8;
		let standard: number | undefined;
		const spans: { first: number; last: number; width: number }[] = [];
		let depth = 0;
		for (const { op, data } of sheet) {
			if (op === 0x0809) depth++;
			if (op === 0x000a) depth--;
			if (depth !== 1 || data.length < 2) continue;
			const view = viewOf(data);
			if (op === 0x0055) chars = view.getUint16(0, true);
			else if (op === 0x0099) standard = view.getUint16(0, true) / 256;
			else if (op === 0x0225 && data.length >= 4) {
				const flags = view.getUint16(0, true);
				stored = view.getUint16(2, true);
				this.#defaultRow = flags & 2 ? 0 : flags & 1 ? stored / 20 : (fitted ?? stored / 20);
			} else if (op === 0x007d && data.length >= 10) {
				const hidden = (view.getUint16(8, true) & 1) !== 0;
				const width = hidden ? 0 : columnPixels(view.getUint16(4, true), digit) * px;
				spans.push({ first: view.getUint16(0, true), last: view.getUint16(2, true), width });
			} else if (op === 0x0208 && data.length >= 14) {
				const flags = view.getUint16(12, true);
				const height = view.getUint16(6, true) & 0x7fff;
				const usual = !(flags & 0x40) && height === stored ? fitted : undefined;
				this.#rows.set(view.getUint16(0, true), flags & 0x20 ? 0 : (usual ?? height / 20));
			}
		}
		// Excel rounds the default width up to a multiple of 8 pixels.
		const usual =
			standard === undefined
				? Math.ceil((chars * digit + 2 * Math.ceil(digit / 4) + 1) / 8) * 8
				: columnPixels(standard * 256, digit);
		for (let col = 0; col < COLS; col++) this.#cols.push(usual * px);
		for (const { first, last, width } of spans)
			for (let col = first; col <= Math.min(last, COLS - 1); col++) this.#cols[col] = width;
	}

	width(col: number): number {
		return this.#width(col);
	}
	height(row: number): number {
		return this.#height(row);
	}
	#width = (col: number): number => this.#cols[col] ?? 0;
	#height = (row: number): number => this.#rows.get(row) ?? this.#defaultRow;

	/** Distance of a point from the top left corner of the sheet. */
	#position({ row, col, x, y }: XlsCellPoint): { left: number; top: number } {
		let left = 0;
		let top = 0;
		for (let c = 0; c < Math.min(col, COLS); c++) left += this.#width(c);
		for (let r = 0; r < Math.min(row, ROWS); r++) top += this.#height(r);
		return { left: left + x * this.#width(col), top: top + y * this.#height(row) };
	}

	bounds({ from, to }: XlsAnchor): XlsBounds {
		const a = this.#position(from);
		const b = this.#position(to);
		return {
			left: a.left,
			top: a.top,
			width: Math.max(0, b.left - a.left),
			height: Math.max(0, b.top - a.top),
		};
	}

	/** The point at a distance to the right of and below a cell's corner. */
	#point(row: number, col: number, dx: number, dy: number): XlsCellPoint {
		const walk = (index: number, count: number, rest: number, size: (i: number) => number) => {
			for (let i = index; i < count; i++) {
				const own = size(i);
				if (rest < own || (rest === 0 && i + 1 === count))
					return { index: i, fraction: own ? rest / own : 0 };
				rest -= own;
			}
			// Up to a point of rounding still ends at the edge of the sheet.
			return rest < 1 ? { index: count - 1, fraction: 1 } : refuse('object-outside-sheet');
		};
		const across = walk(col, COLS, dx, this.#width);
		const down = walk(row, ROWS, dy, this.#height);
		return { row: down.index, col: across.index, x: across.fraction, y: down.fraction };
	}

	/** The anchor of a rectangle on the sheet. A corner outside the sheet moves to its edge. */
	locate({ left, top, width, height }: XlsBounds, placement: XlsObjectPlacement): XlsAnchor {
		const at = (x: number, y: number): XlsCellPoint => this.#point(0, 0, Math.max(0, x), Math.max(0, y));
		if (![left, top, width, height].every((value) => Number.isFinite(value) && Math.abs(value) <= MAX_LENGTH))
			refuse('invalid-placement');
		return { from: at(left, top), to: at(left + width, top + height), placement };
	}

	/** Apply a placement to a new object of a natural size, or to the current anchor. */
	place(
		input: XlsPlacementInput,
		current: XlsAnchor | undefined,
		natural: { width: number; height: number },
	): XlsAnchor {
		const moved = input.row !== undefined || input.col !== undefined;
		if (!current && !moved) refuse('invalid-placement');
		const placement = input.placement ?? current?.placement ?? 'move';
		if (!PLACEMENTS.includes(placement)) refuse('invalid-placement');
		const row = cellIndex(input.row ?? current?.from.row ?? 0, ROWS);
		const col = cellIndex(input.col ?? current?.from.col ?? 0, COLS);
		// Without a new cell or offset the corner stays exactly where it is.
		const shifted = moved || input.offsetX !== undefined || input.offsetY !== undefined;
		const from =
			current && !shifted
				? current.from
				: this.#point(row, col, length(input.offsetX, 0), length(input.offsetY, 0));
		const size = current ? this.bounds(current) : natural;
		let to: XlsCellPoint;
		if (input.to) {
			if (input.width !== undefined || input.height !== undefined) refuse('invalid-placement');
			to = this.#point(
				cellIndex(input.to.row, ROWS),
				cellIndex(input.to.col, COLS),
				length(input.to.offsetX, 0),
				length(input.to.offsetY, 0),
			);
			const area = this.bounds({ from, to, placement });
			if (area.width <= 0 || area.height <= 0) refuse('invalid-placement');
		} else if (current && !shifted && input.width === undefined && input.height === undefined) {
			to = current.to;
		} else {
			const width = length(input.width, size.width);
			const height = length(input.height, size.height);
			if ((input.width === 0 || input.height === 0) && !current) refuse('invalid-placement');
			const corner = { dx: from.x * this.#width(from.col), dy: from.y * this.#height(from.row) };
			to = this.#point(from.row, from.col, corner.dx + width, corner.dy + height);
		}
		return { from, to, placement };
	}
}

function cellIndex(value: number, limit: number): number {
	if (!Number.isInteger(value) || value < 0 || value >= limit) refuse('invalid-cell-coordinate');
	return value;
}

/** Pixels of the widest digit of the default font; column widths count in them. */
function digitWidth(font: Uint8Array | undefined, dpi: number): number {
	if (!font || font.length < 16) return Math.round((7 * dpi) / 96);
	const { name, points } = fontName(font);
	return Math.max(1, Math.round(((points * dpi) / 72) * (DIGIT_WIDTHS[name.toLowerCase()] ?? 0.51)));
}

/** Pixels of a column whose width is stored in parts of 256 of a digit, as Excel rounds them. */
export function columnPixels(width: number, digit: number): number {
	return Math.trunc(((width + Math.trunc(128 / digit)) / 256) * digit);
}

/** Height of a row of the default font in points; undefined for a font that is not known. */
function usualRow(font: Uint8Array | undefined, dpi: number): number | undefined {
	if (!font || font.length < 16) return undefined;
	const { name, points } = fontName(font);
	const pixels = Math.round((points * dpi) / 72);
	const line = fontLine(name, pixels, viewOf(font).getUint16(6, true) > 500, (font[2]! & 2) !== 0);
	if (!line) return undefined;
	return ((line.up + line.down) * 72) / dpi;
}

function fontName(font: Uint8Array): { name: string; points: number } {
	const wide = (font[15]! & 1) !== 0;
	let name = '';
	for (let i = 0; i < font[14]!; i++)
		name += String.fromCharCode(
			wide ? (font[16 + i * 2] ?? 0) | ((font[17 + i * 2] ?? 0) << 8) : (font[16 + i] ?? 0),
		);
	return { name, points: viewOf(font).getUint16(0, true) / 20 };
}
