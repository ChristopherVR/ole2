/**
 * Fonts, number formats, cell formats and colours of Excel 5.0 in the layout of Excel 2, 3
 * and 4: the reverse of `legacy-excel-old-styles`.
 *
 * @module legacy-excel-old-write-styles
 */
import { type Biff5Losses, LOST_COLORS } from './legacy-excel-biff5-losses.js';
import type { OldVersion } from './legacy-excel-old-records.js';
import { FORMAT_ORDER } from './legacy-excel-old-styles.js';
import { ByteWriter, rec, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { DEFAULT_XLS_PALETTE, parsePalette, XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';

/** A cell format of Excel 5.0. */
interface Format {
	font: number;
	format: number;
	/** Locked 1, hidden 2, style 4. */
	type: number;
	parent: number;
	align: number;
	orientation: number;
	used: number;
	pattern: number;
	fore: number;
	back: number;
	/** Style and colour of the top, left, bottom and right line. */
	lines: readonly (readonly [style: number, color: number])[];
}

interface Font {
	height: number;
	/** Bold 1, italic 2, underlined 4, struck out 8, outline 16, shadow 32. */
	flags: number;
	color: number;
	name: Uint8Array;
}

/** Numbers in Excel 5.0 of what drawings and charts use. */
export interface DrawnUse {
	fonts: ReadonlySet<number>;
	colors: ReadonlySet<number>;
	codes: ReadonlySet<number>;
	/** Colours of charts, as `RRGGBB`. */
	shades: ReadonlySet<string>;
}

const FIRST_COLOR = 8;
const COLORS = 16;
const OLD_COLORS = 8;
const SYSTEM: Readonly<Record<number, number>> = { 0x40: 0x18, 0x41: 0x19 };
const AUTOMATIC = 0x7fff;
/** Excel 2 has room for these in the attributes of a cell. */
const OLD_FONTS = 4;
const OLD_FORMATS = 63;
const MAX_BYTE = 0xff;
const ascii = (text: string): Uint8Array => Uint8Array.from(text, (char) => char.charCodeAt(0));

export class OldStyleWriter {
	readonly #formats: Format[] = [];
	readonly #fonts: Font[] = [];
	/** Position of a colour of the 56 in the 16 of this version. */
	readonly #colors = new Map<number, number>();
	readonly #palette: string[] = [];
	/** The palette of Excel 5.0. */
	readonly #source: string[] = [];
	readonly #codes: Uint8Array[] = [];
	readonly #codeOf = new Map<number, number>();
	/** Position by that in Excel 5.0. Excel 2 has four fonts only. */
	readonly #fontOf = new Map<number, number>();
	readonly #fontList: number[] = [];
	/** Cell formats by their bytes, for Excel 2, which has none for styles. */
	readonly #short: number[][] = [];
	readonly #shortOf = new Map<number, number>();

	/** `used` are the cell formats that the cells, rows and columns have. */
	constructor(
		private readonly version: OldVersion,
		private readonly source: readonly XlsRec[],
		used: ReadonlySet<number>,
		private readonly losses: Biff5Losses,
		/** Excel 16 takes no palette from an Excel 4 workbook: its sheets have the standard colours. */
		private readonly standard = false,
		private readonly drawn: DrawnUse = { fonts: new Set(), colors: new Set(), codes: new Set(), shades: new Set() },
	) {
		for (const { op, data } of source) {
			if (op === 0x00e0 && data.length >= 16) this.#formats.push(parseFormat(data));
			else if (op === 0x0031 && data.length >= 15) this.#fonts.push(this.#font(data));
		}
		const formats = this.#formats.filter((_, index) => used.has(index));
		this.#chooseColors(formats);
		this.#chooseFonts(formats);
		this.#chooseCodes(formats);
		if (version === 2) for (const index of [...used].sort((a, b) => a - b)) this.#oldFormat(index);
		else if (version === 3 && formats.some(({ orientation, align }) => orientation || (align & 0x70) !== 0x20)) losses.add('vertical alignment and turned text');
	}

	#font(data: Uint8Array): Font {
		const r = new ByteReader(data);
		const [height, flags, color, weight, position, underline] = [r.u16(), r.u16(), r.u16(), r.u16(), r.u16(), r.u8()];
		if (position || underline > 1) this.losses.add('raised and lowered text and other underlines than one line');
		const name = data.subarray(15, 15 + data[14]!);
		return { height, flags: (flags & 0x3a) | (weight > 500 ? 1 : 0) | (underline ? 4 : 0), color, name };
	}

	/** The colours that are used get a place each while there is one. The others become the next one to them. */
	#chooseColors(formats: readonly Format[]): void {
		const stored = this.source.find(({ op }) => op === 0x0092);
		const colors = stored ? parsePalette(stored.data) : [...DEFAULT_XLS_PALETTE];
		this.#source.push(...colors);
		const used = new Set<number>();
		const add = (index: number): void => void (index >= FIRST_COLOR && index < 64 && used.add(index));
		for (const { font } of formats) add(this.#fontAt(font)?.color ?? 0);
		for (const font of this.drawn.fonts) add(this.#fontAt(font)?.color ?? 0);
		this.drawn.colors.forEach(add);
		// Excel 2 has eight fixed colours, for text only.
		const old = this.version === 2;
		for (const { pattern, fore, back, lines } of old ? [] : formats) {
			if (pattern) [fore, pattern > 1 ? back : 0].forEach(add);
			for (const [style, color] of lines) if (style) add(color);
		}
		const list = [...new Set([...[...used].map((index) => colors[index]!), ...this.drawn.shades])];
		const places = DEFAULT_XLS_PALETTE.slice(FIRST_COLOR, FIRST_COLOR + (old ? OLD_COLORS : COLORS));
		const palette: (string | undefined)[] = places.map((color) => (old || this.standard || list.includes(color) ? color : undefined));
		for (const color of list) {
			const free = palette.indexOf(undefined);
			if (!palette.includes(color) && free >= 0) palette[free] = color;
		}
		this.#palette.push(...palette.map((color, i) => color ?? DEFAULT_XLS_PALETTE[FIRST_COLOR + i]!));
		const part = (color: string, at: number): number => parseInt(color.slice(at, at + 2), 16);
		const distance = (left: string, right: string): number => [0, 2, 4].reduce((sum, at) => sum + (part(left, at) - part(right, at)) ** 2, 0);
		colors.forEach((color, index) => {
			if (index < FIRST_COLOR) return;
			const nearest = this.#palette.reduce((best, item, i) => (distance(item, color) < distance(this.#palette[best]!, color) ? i : best), 0);
			this.#colors.set(index, FIRST_COLOR + nearest);
			if (used.has(index) && this.#palette[nearest] !== color) this.losses.add(LOST_COLORS);
		});
		for (const color of this.drawn.shades) if (!this.#palette.includes(color)) this.losses.add(LOST_COLORS);
	}

	/** Position of a colour. */
	color(index: number): number {
		return this.#color(index);
	}

	/** The colour at a place of the palette of Excel 5.0, with red in its lowest byte. */
	rgb(index: number): number {
		const color = this.#source[index] ?? '000000';
		return [0, 2, 4].reduce((sum, at) => sum + (parseInt(color.slice(at, at + 2), 16) << (at * 4)), 0);
	}

	/** Position of a font. */
	font(index: number): number {
		return index < MAX_BYTE && this.#fontAt(index) ? index : 0;
	}

	/** Position of a number format. */
	code(id: number): number {
		return this.#codeOf.get(id) ?? 0;
	}

	#color(index: number): number {
		return SYSTEM[index] ?? this.#colors.get(index) ?? (index < FIRST_COLOR ? index : 0x18);
	}

	/** `FONT` skips number 4. */
	#fontAt(index: number): Font | undefined {
		return this.#fonts[index > 4 ? index - 1 : index];
	}

	#chooseFonts(formats: readonly Format[]): void {
		if (this.version > 2) {
			this.#fonts.forEach((_, i) => i <= MAX_BYTE - 1 && this.#fontList.push(i));
			return;
		}
		// The first font is that of the headings, and the others are those of most formats.
		const count = new Map<number, number>([[0, Infinity]]);
		const place = (index: number): number => (index > 4 ? index - 1 : index);
		for (const { font } of formats) count.set(place(font), (count.get(place(font)) ?? 0) + 1);
		const order = [...count].sort((a, b) => b[1] - a[1]).map(([index]) => index);
		this.#fontList.push(...order.slice(0, OLD_FONTS));
		for (const index of order) {
			const own = this.#fontList.indexOf(index);
			if (own < 0) this.losses.add('fonts past the fourth');
			this.#fontOf.set(index, own >= 0 ? own : this.#nearFont(index));
		}
		while (this.#fontList.length < OLD_FONTS) this.#fontList.push(0);
	}

	#nearFont(index: number): number {
		const wanted = this.#fonts[index];
		if (!wanted) return 0;
		const score = (font: Font | undefined): number =>
			font ? (font.flags === wanted.flags ? 4 : 0) + (font.color === wanted.color ? 2 : 0) + (font.height === wanted.height ? 1 : 0) : -1;
		return this.#fontList.reduce((best, item, i) => (score(this.#fonts[item]) > score(this.#fonts[this.#fontList[best]!]) ? i : best), 0);
	}

	#chooseCodes(formats: readonly Format[]): void {
		const own = new Map(this.source.flatMap(({ op, data }) => (op === 0x041e && data.length > 3 ? [[viewOf(data).getUint16(0, true), data.subarray(3, 3 + data[2]!)] as const] : [])));
		const add = (id: number, code: Uint8Array): number => this.#codeOf.set(id, this.#codes.push(code) - 1).size;
		for (const id of FORMAT_ORDER[this.version]) add(id, own.get(id) ?? ascii(XLS_BUILTIN_FORMATS[id] ?? 'General'));
		const limit = this.version === 2 ? OLD_FORMATS : MAX_BYTE;
		for (const format of [...formats.map((item) => item.format), ...this.drawn.codes]) {
			if (this.#codeOf.has(format)) continue;
			const code = own.get(format) ?? (XLS_BUILTIN_FORMATS[format] === undefined ? undefined : ascii(XLS_BUILTIN_FORMATS[format]!));
			if (code && this.#codes.length < limit) add(format, code);
			else {
				if (code) this.losses.add('number formats');
				this.#codeOf.set(format, 0);
			}
		}
	}

	/** Position of a cell format. */
	xf(index: number): number {
		return this.version === 2 ? (this.#shortOf.get(index) ?? 0) : index < this.#formats.length ? index : 0;
	}

	/** The three attribute bytes that a cell of Excel 2 has instead. Formats past 62 follow in `IXFE`. */
	attributes(index: number): readonly [first: number, second: number, third: number] {
		const place = this.xf(index);
		const [font = 0, , format = 0, look = 0] = this.#short[place] ?? [];
		return [Math.min(place, 0x3f) | (format & 0xc0), (font << 6) | (format & 0x3f), look];
	}

	/** A format of Excel 2: a font, a number format and a byte for the rest. */
	#oldFormat(index: number): void {
		const item = this.#formats[index];
		if (!item) return;
		const { pattern, lines, align, orientation } = item;
		if (pattern && pattern !== 17) this.losses.add('cell colours and patterns');
		if (lines.some(([style, color]) => style > 1 || (style && ![0x40, 8, 0].includes(color)))) this.losses.add('colours and styles of cell borders');
		const horizontal = align & 7;
		if (align & 0x08 || horizontal > 4 || orientation || (align & 0x70) !== 0x20) this.losses.add('wrapped, turned and vertically aligned text');
		const line = (at: number, bit: number): number => (lines[at]![0] ? bit : 0);
		const look = (horizontal > 4 ? 0 : horizontal) | line(1, 0x08) | line(3, 0x10) | line(0, 0x20) | line(2, 0x40) | (pattern ? 0x80 : 0);
		const font = item.font > 4 ? item.font - 1 : item.font;
		const bytes = [this.#fontOf.get(font) ?? 0, 0, (this.#codeOf.get(item.format) ?? 0) | ((item.type & 3) << 6), look];
		const known = this.#short.findIndex((other) => other.join() === bytes.join());
		this.#shortOf.set(index, known < 0 ? this.#short.push(bytes) - 1 : known);
	}

	/** Records of the fonts, number formats and colours, which a chart repeats. */
	shared(): XlsRec[] {
		return this.records().filter(({ op }) => [0x0231, 0x0056, 0x001e, 0x041e, 0x0092].includes(op));
	}

	/** Font, format, cell format, style and palette records. */
	records(): XlsRec[] {
		const { version } = this;
		const fonts = this.#fontList.flatMap((index) => {
			const { height, flags, color, name } = this.#fonts[index] ?? { height: 200, flags: 0, color: AUTOMATIC, name: ascii('Arial') };
			const own = color === AUTOMATIC ? color : this.#color(color);
			const head = new ByteWriter().u16(height).u16(flags);
			if (version > 2) return [rec(0x0231, head.u16(own).u8(name.length).bytes(name).done())];
			return [rec(0x0031, head.u8(name.length).bytes(name).done()), rec(0x0045, new ByteWriter().u16(own < COLORS ? own - FIRST_COLOR : AUTOMATIC).done())];
		});
		const codes = this.#codes.map((code) => {
			const out = new ByteWriter();
			if (version === 4) out.u16(0);
			return rec(version === 4 ? 0x041e : 0x001e, out.u8(code.length).bytes(code).done());
		});
		const count = rec(version === 2 ? 0x001f : 0x0056, new ByteWriter().u16(FORMAT_ORDER[version].length).done());
		const palette = new ByteWriter().u16(COLORS);
		for (const color of this.#palette) palette.u32((parseInt(color.slice(4, 6), 16) << 16) | (parseInt(color.slice(2, 4), 16) << 8) | parseInt(color.slice(0, 2), 16));
		if (version === 2) return [...fonts, count, ...codes, ...(this.#short.length ? this.#short : [[0, 0, 0x40, 0]]).map((bytes) => rec(0x0043, bytes))];
		return [
			...fonts, count, ...codes, ...this.#formats.map((item) => this.#format(item)),
			...this.source.filter(({ op }) => op === 0x0293),
			...(this.standard ? [] : [rec(0x0092, palette.done())]),
		];
	}

	#format(item: Format): XlsRec {
		const out = new ByteWriter();
		const font = item.font > MAX_BYTE ? 0 : item.font;
		out.u8(font).u8(this.#codeOf.get(item.format) ?? 0);
		const [style, used] = [(item.type & 7), item.used & 0xfc];
		if (this.version === 3) out.u8(style).u8(used).u16((item.align & 0x0f) | (item.parent << 4));
		else out.u16(style | (item.parent << 4)).u8((item.align & 0x3f) | (item.orientation << 6)).u8(used);
		const area = item.pattern | (this.#color(item.fore) << 6) | (this.#color(item.back) << 11);
		const [top, left, bottom, right] = item.lines.map(([kind, color]) => kind | (this.#color(kind ? color : 0x40) << 3));
		return rec(this.version === 3 ? 0x0243 : 0x0443, out.u16(area).u8(top!).u8(left!).u8(bottom!).u8(right!).done());
	}
}

function parseFormat(data: Uint8Array): Format {
	const r = new ByteReader(data);
	const [font, format, type, align, more, area, bottom, top, sides] = [r.u16(), r.u16(), r.u16(), r.u8(), r.u8(), r.u16(), r.u16(), r.u16(), r.u16()];
	return {
		font, format, type: type & 7, parent: type >>> 4, align: align & 0x7f, orientation: more & 3, used: more & 0xfc,
		pattern: bottom & 0x3f, fore: area & 0x7f, back: (area >>> 7) & 0x7f,
		lines: [
			[top & 7, (top >>> 9) & 0x7f],
			[(top >>> 3) & 7, sides & 0x7f],
			[(bottom >>> 6) & 7, (bottom >>> 9) & 0x7f],
			[(top >>> 6) & 7, (sides >>> 7) & 0x7f],
		],
	};
}
