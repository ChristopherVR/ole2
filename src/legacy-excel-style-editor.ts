/**
 * Creates and reuses the BIFF8 formatting records a changed cell style needs:
 * `FONT`, `FORMAT`, `XF`, `XFEXT` (exact colours) and `XFCRC`.
 *
 * Existing records are never changed, so other cells keep their formatting. An
 * `XF` stores palette indices only; a colour outside the palette is written as
 * the nearest entry plus an `XFEXT` full colour, which is what Excel 2007 and
 * later write. `XFCRC` (MS-XLS 2.4.354) covers every `XF`; without a matching
 * checksum Excel ignores all `XFEXT` records, so it is recomputed.
 *
 * @module legacy-excel-style-editor
 */
import type { PivotLook } from './legacy-excel-pivot-newer-cells.js';
import { RT } from './legacy-excel-workbook-globals.js';
import {
	ByteWriter,
	needsWide,
	rec,
	recordSpan,
	refuse,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
} from './legacy-excel-stream-model.js';
import {
	DEFAULT_XLS_PALETTE,
	parseFont,
	parseFormat,
	parsePalette,
	XLS_BORDER_STYLES,
	XLS_BUILTIN_FORMATS,
	XLS_FILL_PATTERNS,
	XLS_HORIZONTAL_ALIGNMENTS,
	XLS_VERTICAL_ALIGNMENTS,
} from './legacy-excel-workbook-styles.js';
import type {
	XlsAlignment,
	XlsBorders,
	XlsBorderStyle,
	XlsColor,
	XlsFillPattern,
	XlsFont,
	XlsUnderline,
} from './legacy-excel-workbook-types.js';

/** A colour to write: `RRGGBB`, a palette index, a theme slot with tint, or automatic. */
export type XlsColorInput = Pick<XlsColor, 'rgb' | 'index' | 'theme' | 'tint' | 'auto'>;

export type XlsFontPatch = Partial<Omit<XlsFont, 'color'>> & { color?: XlsColorInput };

export interface XlsBorderEdgeInput {
	style: XlsBorderStyle;
	color?: XlsColorInput;
}

export interface XlsFillInput {
	pattern: XlsFillPattern;
	fg?: XlsColorInput;
	bg?: XlsColorInput;
}

/** Formatting to change; everything left out keeps the cell's current value. */
export interface XlsStylePatch {
	font?: XlsFontPatch;
	/** Number format code, e.g. `0.00%`. */
	numFmt?: string;
	alignment?: Partial<XlsAlignment>;
	/** Edges to set; `null` removes one. */
	border?: Partial<
		Record<Exclude<keyof XlsBorders, 'diagonalUp' | 'diagonalDown'>, XlsBorderEdgeInput | null>
	> & { diagonalUp?: boolean; diagonalDown?: boolean };
	/** `null` removes the fill. */
	fill?: XlsFillInput | null;
	locked?: boolean;
	hidden?: boolean;
}

const MAX_XFS = 4000;
const MAX_FONTS = 512;
const MAX_FORMATS = 250;
const EXT = { fg: 4, bg: 5, gradient: 6, top: 7, bottom: 8, left: 9, right: 10, diagonal: 11 };
const EXT_TEXT = 13;
const EXT_FONT_SCHEME = 14;
const UNDERLINES: Readonly<Record<XlsUnderline, number>> = {
	none: 0,
	single: 0x01,
	double: 0x02,
	singleAccounting: 0x21,
	doubleAccounting: 0x22,
};

const CRC_TABLE = Array.from({ length: 256 }, (_, i) => {
	let value = (i << 24) >>> 0;
	for (let bit = 0; bit < 8; bit++)
		value = (value & 0x80000000 ? (value << 1) ^ 0xaf : value << 1) >>> 0;
	return value;
});

/** `MsoCrc32Compute` (MS-OSHARED 2.4.3) over consecutive parts. */
export function msoCrc32(parts: Iterable<Uint8Array>): number {
	let crc = 0;
	for (const part of parts) {
		for (const byte of part) crc = ((crc << 8) ^ CRC_TABLE[((crc >>> 24) ^ byte) & 0xff]!) >>> 0;
	}
	return crc;
}

/** Checksum over the payload of every `XF`. */
export function xfChecksum(records: readonly XlsRec[]): number {
	return msoCrc32(records.map((record) => record.data));
}

export interface EncodedColor {
	index: number;
	/** `FullColorExt` payload when the palette cannot hold the colour. */
	full?: Uint8Array;
}

function check(valid: boolean): void {
	if (!valid) refuse('invalid-style');
}

function flag(value: unknown): boolean {
	check(typeof value === 'boolean');
	return value as boolean;
}

function indexOf<T>(list: readonly T[], value: T): number {
	const at = list.indexOf(value);
	check(at >= 0);
	return at;
}

export class XlsStyleEditor {
	readonly #palette: readonly string[];

	constructor(private readonly stream: XlsStreamModel) {
		const palette = stream.globals.find((record) => record.op === RT.PALETTE);
		this.#palette = palette ? parsePalette(palette.data) : DEFAULT_XLS_PALETTE;
	}

	#all(op: number): XlsRec[] {
		return this.stream.globals.filter((record) => record.op === op);
	}

	#insertAfterLast(ops: readonly number[], record: XlsRec): void {
		const { globals } = this.stream;
		for (let at = globals.length - 1; at > 0; at--) {
			if (!ops.includes(globals[at]!.op)) continue;
			globals.splice(at + recordSpan(globals, at), 0, record);
			return;
		}
		refuse('malformed-records');
	}

	/** Whether an index is an existing cell format (not a style format). */
	isCellFormat(index: number): boolean {
		const data = this.#all(RT.XF)[index]?.data;
		return data?.length === 20 && (viewOf(data).getUint16(4, true) & 4) === 0;
	}

	/** The font of a cell format, as BIFF counts fonts. */
	baseFont(xf: number): number {
		return viewOf((this.#all(RT.XF)[xf] ?? refuse('cell-format-not-found')).data).getUint16(0, true);
	}

	/** A font by its place among those of the workbook. */
	readFont(at: number): XlsFont | undefined {
		const record = this.#all(RT.FONT)[at];
		return record && parseFont(record.data, this.#palette);
	}

	/** Size of a font in points. */
	fontSize(font: number): number {
		return viewOf((this.#all(RT.FONT)[font > 4 ? font - 1 : font] ?? refuse('malformed-records')).data).getUint16(0, true) / 20;
	}

	/** The index new cells use when neither the row nor the column has a format. */
	defaultFormat(): number {
		if (this.isCellFormat(15)) return 15;
		const at = this.#all(RT.XF).findIndex((_, index) => this.isCellFormat(index));
		return at < 0 ? refuse('cell-format-not-found') : at;
	}

	/** `RRGGBB` of a palette entry. */
	paletteColor(index: number): string | undefined {
		return this.#palette[index];
	}

	/** A colour as palette index, plus the exact value when the palette lacks it. */
	color(input: XlsColorInput, automatic: number): EncodedColor {
		if (input.theme !== undefined) {
			check(Number.isInteger(input.theme) && input.theme >= 0 && input.theme <= 11);
			const index = input.rgb ? this.#nearest(input.rgb) : automatic;
			return { index, full: this.#full(3, input.theme, input.tint) };
		}
		if (input.index !== undefined && !(input.rgb && this.#palette[input.index] !== input.rgb)) {
			check(Number.isInteger(input.index) && input.index >= 0);
			// 81 is the system tooltip text, which comments use.
			check([81, 0x7fff].includes(input.index) || input.index <= 65);
			if (!input.tint) return { index: input.index };
			return { index: input.index, full: this.#full(1, input.index, input.tint) };
		}
		if (input.rgb === undefined) {
			check(input.auto === true);
			return { index: automatic };
		}
		const rgb = this.#rgb(input.rgb);
		// Entries 0-7 duplicate 8-15; Excel writes the latter.
		const exact = this.#palette.indexOf(rgb, 8);
		if (exact >= 0 && !input.tint) return { index: exact };
		const [r, g, b] = [0, 2, 4].map((at) => parseInt(rgb.slice(at, at + 2), 16)) as [
			number,
			number,
			number,
		];
		const value = (r | (g << 8) | (b << 16) | (0xff << 24)) >>> 0;
		return { index: this.#nearest(rgb), full: this.#full(2, value, input.tint) };
	}

	#rgb(text: string): string {
		check(typeof text === 'string' && /^#?[0-9A-Fa-f]{6}$/.test(text));
		return text.replace('#', '').toUpperCase();
	}

	#nearest(text: string): number {
		const rgb = this.#rgb(text);
		const parts = (value: string) => [0, 2, 4].map((at) => parseInt(value.slice(at, at + 2), 16));
		const wanted = parts(rgb);
		let best = 8;
		let distance = Infinity;
		for (let index = 8; index < this.#palette.length; index++) {
			const d = parts(this.#palette[index]!).reduce((sum, v, i) => sum + (v - wanted[i]!) ** 2, 0);
			if (d < distance) [best, distance] = [index, d];
		}
		return best;
	}

	/** `FullColorExt` (MS-XLS 2.5.155). */
	#full(type: number, value: number, tint = 0): Uint8Array {
		check(typeof tint === 'number' && tint >= -1 && tint <= 1);
		return new ByteWriter()
			.u16(type)
			.u16(Math.round(tint * 32767) & 0xffff)
			.u32(value)
			.u32(0)
			.u32(0)
			.done();
	}

	/** Raw `FONT` index (the unused index 4 included) for a changed copy of a font. */
	font(base: number, patch: XlsFontPatch): { index: number; color?: EncodedColor } {
		const fonts = this.#all(RT.FONT);
		const source = fonts[base > 4 ? base - 1 : base];
		if (!source || source.data.length < 16) refuse('malformed-records');
		const head = source.data.slice(0, 14);
		const view = viewOf(head);
		if (patch.size !== undefined) {
			check(typeof patch.size === 'number' && patch.size >= 1 && patch.size <= 409);
			view.setUint16(0, Math.round(patch.size * 20), true);
		}
		const bits = { italic: 0x02, strike: 0x08, outline: 0x10, shadow: 0x20 } as const;
		for (const key of Object.keys(bits) as (keyof typeof bits)[]) {
			const value = patch[key];
			if (value === undefined) continue;
			const flags = view.getUint16(2, true) & ~bits[key];
			view.setUint16(2, flags | (flag(value) ? bits[key] : 0), true);
		}
		let color: EncodedColor | undefined;
		if (patch.color) {
			color = this.color(patch.color, 0x7fff);
			view.setUint16(4, color.index, true);
		}
		if (patch.weight !== undefined) {
			check(Number.isInteger(patch.weight) && patch.weight >= 100 && patch.weight <= 1000);
			view.setUint16(6, patch.weight, true);
		} else if (patch.bold !== undefined) view.setUint16(6, flag(patch.bold) ? 700 : 400, true);
		if (patch.script !== undefined)
			view.setUint16(8, indexOf(['none', 'superscript', 'subscript'], patch.script), true);
		if (patch.underline !== undefined) {
			check(patch.underline in UNDERLINES);
			head[10] = UNDERLINES[patch.underline];
		}
		for (const [key, at] of [
			['family', 11],
			['charset', 12],
		] as const) {
			const value = patch[key];
			if (value === undefined) continue;
			check(Number.isInteger(value) && value >= 0 && value <= 255);
			head[at] = value;
		}
		let name = source.data.subarray(14);
		if (patch.name !== undefined) {
			check(typeof patch.name === 'string' && patch.name.length >= 1 && patch.name.length <= 31);
			const wide = needsWide(patch.name);
			name = new ByteWriter()
				.u8(patch.name.length)
				.u8(wide ? 1 : 0)
				.chars(patch.name, wide)
				.done();
		}
		const data = new ByteWriter().bytes(head).bytes(name).done();
		// Comparing the unused byte 13 would hide otherwise identical fonts.
		const same = (record: XlsRec): boolean =>
			record.data.length === data.length &&
			record.data.every((byte, at) => at === 13 || byte === data[at]);
		let index = fonts.findIndex(same);
		if (index < 0) {
			if (fonts.length >= MAX_FONTS) refuse('font-limit');
			this.#insertAfterLast([RT.FONT], rec(RT.FONT, data));
			index = fonts.length;
		}
		return { index: index >= 4 ? index + 1 : index, ...(color ? { color } : {}) };
	}

	/** Number format id for a code: built-in, existing or new. */
	numberFormat(code: string): number {
		check(typeof code === 'string' && code.length >= 1 && code.length <= 255);
		const formats = this.#all(RT.FORMAT).map((record) => parseFormat(record.data));
		const existing = formats.find((format) => format.code === code);
		if (existing) return existing.id;
		const overridden = new Set(formats.map((format) => format.id));
		for (const [id, builtin] of Object.entries(XLS_BUILTIN_FORMATS))
			if (builtin === code && !overridden.has(Number(id))) return Number(id);
		if (formats.length >= MAX_FORMATS) refuse('number-format-limit');
		const id = Math.max(163, ...overridden) + 1;
		const wide = needsWide(code);
		const data = new ByteWriter()
			.u16(id)
			.u16(code.length)
			.u8(wide ? 1 : 0)
			.chars(code, wide)
			.done();
		this.#insertAfterLast([RT.FONT, RT.FORMAT], rec(RT.FORMAT, data));
		return id;
	}

	/** Properties of the `XFEXT` record of one format, by type. */
	#extensions(index: number): Map<number, Uint8Array> {
		const out = new Map<number, Uint8Array>();
		for (const { data } of this.#all(RT.XFEXT)) {
			const view = viewOf(data);
			if (data.length < 20 || view.getUint16(14, true) !== index) continue;
			let at = 20;
			for (let i = view.getUint16(18, true); i > 0 && at + 4 <= data.length; i--) {
				const size = view.getUint16(at + 2, true);
				if (size < 4 || at + size > data.length) refuse('malformed-records');
				out.set(view.getUint16(at, true), data.slice(at + 4, at + size));
				at += size;
			}
		}
		return out;
	}

	/** Index of a cell format equal to `base` with the patch applied. */
	format(base: number, patch: XlsStylePatch): number {
		const xfs = this.#all(RT.XF);
		const source = xfs[base]?.data;
		if (!source || source.length !== 20) refuse('cell-format-not-found');
		const data = source.slice();
		const view = viewOf(data);
		const ext = this.#extensions(base);
		const uses = (bit: number): void => {
			data[9] = data[9]! | bit;
		};
		const setColor = (type: number, color: EncodedColor | undefined): void => {
			if (color?.full) ext.set(type, color.full);
			else ext.delete(type);
		};
		if (patch.font) {
			const font = this.font(view.getUint16(0, true), patch.font);
			view.setUint16(0, font.index, true);
			if (font.color) setColor(EXT_TEXT, font.color);
			// A theme font scheme would override the new name.
			if (patch.font.name !== undefined) ext.delete(EXT_FONT_SCHEME);
			uses(0x08);
		}
		if (patch.numFmt !== undefined) {
			view.setUint16(2, this.numberFormat(patch.numFmt), true);
			uses(0x04);
		}
		for (const [key, bit] of [
			['locked', 0x01],
			['hidden', 0x02],
		] as const) {
			const value = patch[key];
			if (value === undefined) continue;
			view.setUint16(4, (view.getUint16(4, true) & ~bit) | (flag(value) ? bit : 0), true);
			uses(0x80);
		}
		if (patch.alignment) {
			this.#alignment(data, patch.alignment);
			uses(0x10);
		}
		if (patch.border) {
			this.#border(view, patch.border, setColor);
			uses(0x20);
		}
		if (patch.fill !== undefined) {
			ext.delete(EXT.gradient);
			const { pattern, fg, bg } = patch.fill ?? { pattern: 'none' as const };
			const front = fg && pattern !== 'none' ? this.color(fg, 64) : { index: 64 };
			const back = bg && pattern !== 'none' ? this.color(bg, 65) : { index: 65 };
			setColor(EXT.fg, front);
			setColor(EXT.bg, back);
			const border = view.getUint32(14, true) & 0x03ffffff;
			view.setUint32(14, (border | (indexOf(XLS_FILL_PATTERNS, pattern) << 26)) >>> 0, true);
			view.setUint16(18, (front.index & 0x7f) | ((back.index & 0x7f) << 7), true);
			uses(0x40);
		}
		const flags = view.getUint32(14, true) & ~0x02000000;
		view.setUint32(14, (flags | (ext.size ? 0x02000000 : 0)) >>> 0, true);
		return this.#addFormat(xfs, data, ext);
	}

	/** A format with another number format id and, for field captions of pivot tables, a drop-down. */
	pivotFormat(base: number, numberFormat: number | undefined, button: boolean): number {
		const xfs = this.#all(RT.XF);
		const data = (xfs[base]?.data ?? refuse('cell-format-not-found')).slice();
		const view = viewOf(data);
		if (numberFormat !== undefined) {
			view.setUint16(2, numberFormat, true);
			data[9] = data[9]! | 0x04;
		}
		if (button) view.setUint16(18, view.getUint16(18, true) | 0x4000, true);
		return this.#addFormat(xfs, data, this.#extensions(base));
	}

	/** Format of a cell in a pivot table of Excel 2007 or later. */
	pivotLook(base: number, { align, middle, indent = 0, numFmt, button = false }: PivotLook): number {
		if (!align && numFmt === undefined && !button) return base;
		const format = this.pivotFormat(base, numFmt, button);
		if (!align) return format;
		// Read after the new format was added.
		const xfs = this.#all(RT.XF);
		const data = xfs[format]?.data.slice() ?? refuse('cell-format-not-found');
		this.#alignment(data, { horizontal: align, vertical: middle ? 'center' : 'bottom', wrap: middle === true, indent });
		data[9] = data[9]! | 0x10;
		return this.#addFormat(xfs, data, this.#extensions(base));
	}

	#alignment(data: Uint8Array, patch: Partial<XlsAlignment>): void {
		if (patch.horizontal !== undefined)
			data[6] = (data[6]! & ~0x07) | indexOf(XLS_HORIZONTAL_ALIGNMENTS, patch.horizontal);
		if (patch.vertical !== undefined)
			data[6] = (data[6]! & ~0x70) | (indexOf(XLS_VERTICAL_ALIGNMENTS, patch.vertical) << 4);
		if (patch.wrap !== undefined) data[6] = (data[6]! & ~0x08) | (flag(patch.wrap) ? 0x08 : 0);
		if (patch.rotation !== undefined) {
			const value = patch.rotation;
			check(Number.isInteger(value) && ((value >= 0 && value <= 180) || value === 255));
			data[7] = value;
		}
		if (patch.indent !== undefined) {
			check(Number.isInteger(patch.indent) && patch.indent >= 0 && patch.indent <= 15);
			data[8] = (data[8]! & ~0x0f) | patch.indent;
		}
		if (patch.shrinkToFit !== undefined)
			data[8] = (data[8]! & ~0x10) | (flag(patch.shrinkToFit) ? 0x10 : 0);
		if (patch.readingOrder !== undefined)
			data[8] = (data[8]! & ~0xc0) | (indexOf([0, 1, 2], patch.readingOrder) << 6);
	}

	#border(
		view: DataView,
		patch: NonNullable<XlsStylePatch['border']>,
		setColor: (type: number, color: EncodedColor | undefined) => void,
	): void {
		let first = view.getUint32(10, true);
		let second = view.getUint32(14, true);
		const put = (word: number, shift: number, mask: number, value: number): number =>
			((word & ~(mask << shift)) | ((value & mask) << shift)) >>> 0;
		/** Style and colour positions: [word, shift] in the two border fields. */
		const layout = {
			left: [0, 0, 0, 16],
			right: [0, 4, 0, 23],
			top: [0, 8, 1, 0],
			bottom: [0, 12, 1, 7],
			diagonal: [1, 21, 1, 14],
		} as const;
		for (const key of Object.keys(layout) as (keyof typeof layout)[]) {
			const edge = patch[key];
			if (edge === undefined) continue;
			const [styleWord, styleShift, colorWord, colorShift] = layout[key];
			const style = edge ? indexOf(XLS_BORDER_STYLES, edge.style) : 0;
			const color = edge ? this.color(edge.color ?? { auto: true }, 64) : { index: 0 };
			if (styleWord === 0) first = put(first, styleShift, 0x0f, style);
			else second = put(second, styleShift, 0x0f, style);
			if (colorWord === 0) first = put(first, colorShift, 0x7f, color.index);
			else second = put(second, colorShift, 0x7f, color.index);
			setColor(EXT[key], color);
			if (key === 'diagonal') {
				if (!edge) first = put(first, 30, 0x03, 0);
				else if (first >>> 30 === 0 && !patch.diagonalUp && !patch.diagonalDown)
					first = put(first, 30, 0x03, 0x03);
			}
		}
		if (patch.diagonalDown !== undefined)
			first = put(first, 30, 0x01, flag(patch.diagonalDown) ? 1 : 0);
		if (patch.diagonalUp !== undefined) first = put(first, 31, 0x01, flag(patch.diagonalUp) ? 1 : 0);
		view.setUint32(10, first, true);
		view.setUint32(14, second, true);
	}

	#addFormat(xfs: readonly XlsRec[], data: Uint8Array, ext: Map<number, Uint8Array>): number {
		const key = (map: Map<number, Uint8Array>): string =>
			[...map]
				.sort((a, b) => a[0] - b[0])
				.map(([type, value]) => `${type}:${value.join(',')}`)
				.join(';');
		const wanted = key(ext);
		const same = xfs.findIndex(
			(record, index) =>
				record.data.length === 20 &&
				record.data.every((byte, at) => byte === data[at]) &&
				key(this.#extensions(index)) === wanted,
		);
		if (same >= 0) return same;
		if (xfs.length >= MAX_XFS) refuse('cell-format-limit');
		const index = xfs.length;
		this.#insertAfterLast([RT.XF], rec(RT.XF, data));
		if (ext.size) {
			const out = new ByteWriter().u16(RT.XFEXT).bytes(new Uint8Array(12)).u16(index).u16(0);
			out.u16(ext.size);
			for (const [type, value] of ext)
				out
					.u16(type)
					.u16(value.length + 4)
					.bytes(value);
			if (!this.#all(0x087c).length)
				this.#insertAfterLast([RT.XF], rec(0x087c, new ByteWriter().u16(0x087c).bytes(new Uint8Array(18)).done()));
			this.#insertAfterLast([0x087c, RT.XFEXT], rec(RT.XFEXT, out.done()));
		}
		this.#checksum();
		return index;
	}

	#checksum(): void {
		const record = this.#all(0x087c)[0];
		if (!record) return;
		if (record.data.length !== 20) refuse('malformed-records');
		const xfs = this.#all(RT.XF);
		const data = record.data.slice();
		viewOf(data).setUint16(14, xfs.length, true);
		viewOf(data).setUint32(16, xfChecksum(xfs), true);
		record.data = data;
	}
}
