/**
 * Fonts, number formats, cell formats and colours of Excel 2, 3 and 4 in the layout of
 * Excel 5.0. Each sheet of an Excel 4 workbook has tables of its own; they become one.
 *
 * @module legacy-excel-old-styles
 */
import type { OldRecord, OldVersion } from './legacy-excel-old-records.js';
import { ByteWriter } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';
import { DEFAULT_XLS_PALETTE, XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';

/** Built-in formats by position, for files without `FORMAT` records. */
export const FORMAT_ORDER: Readonly<Record<OldVersion, readonly number[]>> = {
	2: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 14, 15, 16, 17, 18, 19, 20, 21, 22],
	3: [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22],
	4: [
		0, 1, 2, 3, 4, 37, 38, 39, 40, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 48, 45, 49,
		42, 41, 44, 43,
	],
};
/** Built-in dates follow the settings of the system, so files have them in different forms. */
const SYSTEM_DATE = /^[dmy/. -]+(?:h+:mm)?$/i;
const US_DATES: Readonly<Record<string, number>> = { 'm/d/yy': 14, 'm/d/yy h:mm': 22 };
const FIRST_OWN_FORMAT = 164;
/** `charset` of a font by code page. */
const CHARSETS: Readonly<Record<number, number>> = {
	932: 128, 936: 134, 949: 129, 950: 136, 874: 222, 1250: 238, 1251: 204, 1253: 161, 1254: 162, 1255: 177,
	1256: 178, 1257: 186, 1258: 163, 10000: 77, 0x8000: 77,
};
const SYMBOLS = /^(?:symbol|wingdings|monotype sorts|zapf dingbats)/i;
/** System text and background colour, here and in Excel 5.0. */
const SYSTEM_COLORS: Readonly<Record<number, number>> = { 0x18: 0x40, 0x19: 0x41 };
const DEFAULT_XF = 15;
const NO_PARENT = 0xfff;
const STYLE_XF = 4;
/** `STYLE` names that became built-in styles in Excel 4. */
const LATER_BUILTINS: Readonly<Record<string, number>> = { 'Comma [0]': 6, 'Currency [0]': 7 };

interface Xf {
	font: number;
	format: number;
	/** Locked 1, hidden 2, style 4. */
	type: number;
	parent: number;
	/** Horizontal alignment, wrap, and vertical alignment from bit 4. */
	align: number;
	orientation: number;
	/** Attributes that are not those of the style, from bit 2. */
	used: number;
	pattern: number;
	fore: number;
	back: number;
	/** Style and colour of the top, left, bottom and right line. */
	lines: readonly (readonly [number, number])[];
}

/** Positions in the converted tables by those in the tables of one sheet. */
export interface OldStyleMap {
	font(index: number): number;
	/** Position of a number format. */
	format(index: number): number;
	/** Position of a cell format. */
	xf(index: number): number;
	/** Cell format for the three attribute bytes of Excel 2. */
	attributes(first: number, second: number, third: number, extended: number): number;
}

const NO_LINES = [0, 0, 0, 0].map(() => [0, 0x40] as const);
const bytesOf = (text: string): Uint8Array => Uint8Array.from(text, (char) => char.charCodeAt(0) & 0xff);
/** `FONT` skips number 4. */
const fontNumber = (position: number): number => (position < 4 ? position : position + 1);

export class OldStyles {
	readonly #version: OldVersion;
	readonly #charset: number;
	readonly #fonts: Uint8Array[] = [];
	readonly #formats: Uint8Array[] = [];
	readonly #formatIds = new Map<string, number>();
	readonly #xfs: Uint8Array[] = [];
	readonly #xfKeys = new Map<string, number>();
	readonly #styles: Uint8Array[] = [];
	readonly #palette = [...DEFAULT_XLS_PALETTE];
	#paletteStored = false;
	#freeColor = 24;
	/** Named cell styles of a later sheet were left out. */
	stylesLost = false;

	constructor(version: OldVersion, codePage: number) {
		this.#version = version;
		this.#charset = CHARSETS[codePage] ?? 0;
	}

	get count(): number {
		return this.#xfs.length;
	}

	/** Add the tables of a sheet; `shared` are those of the workbook, for a sheet without its own. */
	add(records: readonly OldRecord[], shared: readonly OldRecord[] = []): OldStyleMap {
		const first = this.#xfs.length === 0;
		const list = (...ops: number[]): OldRecord[] => {
			const own = records.filter(({ op }) => ops.includes(op));
			return own.length ? own : shared.filter(({ op }) => ops.includes(op));
		};
		const color = this.#colors(list(0x0092)[0]?.data, first);
		const fonts = this.#addFonts(list(0x0031, 0x0231, 0x0045), color, first);
		const formats = this.#addFormats(list(0x001e, 0x041e));
		const parsed = list(0x0043, 0x0243, 0x0443).map(({ data }) => parseXf(data, this.#version));
		const convert = (xf: Xf): Xf => ({
			...xf,
			font: fonts[xf.font < 4 ? xf.font : xf.font - 1] ?? 0,
			format: formats[xf.format] ?? 0,
			fore: color(xf.fore),
			back: color(xf.back),
			lines: xf.lines.map(([style, index]) => [style, color(index)] as const),
		});
		const standard = this.#version > 2 && parsed.length > DEFAULT_XF &&
			parsed.slice(0, DEFAULT_XF).every(({ type }) => type & STYLE_XF) && !(parsed[DEFAULT_XF]!.type & STYLE_XF);
		let positions: number[];
		if (first) {
			const base = standard ? 0 : DEFAULT_XF + 1;
			if (!standard) {
				const plain: Xf = {
					font: fonts[0] ?? 0, format: 0, type: 1 | STYLE_XF, parent: NO_PARENT, align: 0x20, orientation: 0, used: 0,
					pattern: 0, fore: 0x40, back: 0x41, lines: NO_LINES,
				};
				for (let i = 0; i < DEFAULT_XF; i++) this.#push({ ...plain, used: i ? 0xf4 : 0 });
				this.#push({ ...plain, type: 1, parent: 0 });
			}
			positions = parsed.map((xf) => {
				const next = convert(xf);
				if (!(next.type & STYLE_XF)) {
					const style = parsed[xf.parent];
					next.parent = style && style.type & STYLE_XF ? base + xf.parent : 0;
				}
				return this.#push(next);
			});
			this.#addStyles(list(0x0293), base);
		} else {
			// Formats of later sheets do not depend on a style, so that only their cells need them.
			positions = parsed.map((xf) => (xf.type & STYLE_XF ? DEFAULT_XF : this.#find({ ...convert(xf), parent: 0, used: 0xfc })));
			if (list(0x0293).some(({ data }) => !((data[1] ?? 0) & 0x80))) this.stylesLost = true;
		}
		const cell = (index: number): number =>
			parsed[index] && !(parsed[index]!.type & STYLE_XF) ? positions[index]! : DEFAULT_XF;
		return {
			font: (index) => fonts[index < 4 ? index : index - 1] ?? 0,
			format: (index) => formats[index] ?? 0,
			xf: cell,
			attributes: (one, two, three, extended) => {
				const index = one & 0x3f;
				if (parsed.length) return cell(index === 0x3f ? extended : index);
				// A file without formats has them in the cells.
				return this.#find(convert(oldXf((two >>> 6) & 3, (one & 0xc0) | (two & 0x3f), three)));
			},
		};
	}

	/** Place in the palette of the colour next to one with red in its lowest byte. */
	colorIndex(rgb: number): number {
		const distance = (color: string): number =>
			[0, 1, 2].reduce((sum, i) => sum + (parseInt(color.slice(i * 2, i * 2 + 2), 16) - ((rgb >>> (i * 8)) & 0xff)) ** 2, 0);
		let best = 8;
		for (let i = 9; i < 64; i++) if (distance(this.#palette[i]!) < distance(this.#palette[best]!)) best = i;
		return best;
	}

	/** The same font in another colour. */
	coloredFont(number: number, rgb: number): number {
		const font = this.#fonts[number > 4 ? number - 1 : number]?.slice();
		if (!font) return number;
		new DataView(font.buffer).setUint16(4, this.colorIndex(rgb), true);
		const known = this.#fonts.findIndex((item) => same(item, font));
		return fontNumber(known < 0 ? this.#fonts.push(font) - 1 : known);
	}

	/** `FONT`, `FORMAT`, `XF`, `STYLE` and `PALETTE` records of Excel 5.0. */
	records(): { op: number; data: Uint8Array }[] {
		const palette = new ByteWriter().u16(56);
		for (const color of this.#palette.slice(8))
			for (const at of [0, 2, 4, -1]) palette.u8(at < 0 ? 0 : parseInt(color.slice(at, at + 2), 16));
		return [
			...this.#fonts.map((data) => ({ op: 0x0031, data })),
			...this.#formats.map((data) => ({ op: 0x041e, data })),
			...this.#xfs.map((data) => ({ op: 0x00e0, data })),
			...this.#styles.map((data) => ({ op: 0x0293, data })),
			...(this.#paletteStored ? [{ op: 0x0092, data: palette.done() }] : []),
		];
	}

	/** Colours have 16 places of their own here and 56 in Excel 5.0. */
	#colors(data: Uint8Array | undefined, first: boolean): (index: number) => number {
		const stored = data ? Math.min(16, data[0] ?? 0, Math.floor((data.length - 2) / 4)) : 0;
		const places = new Map<number, number>();
		for (let i = 0; i < 16; i++) {
			const at = 2 + i * 4;
			const rgb = i < stored
				? [...data!.subarray(at, at + 3)].map((value) => value.toString(16).padStart(2, '0')).join('').toUpperCase()
				: DEFAULT_XLS_PALETTE[8 + i]!;
			if (first) this.#palette[8 + i] = rgb;
			else if (this.#palette[8 + i] !== rgb) {
				let place = this.#palette.indexOf(rgb, 8);
				if (place < 0 && this.#freeColor < 64) {
					place = this.#freeColor++;
					this.#palette[place] = rgb;
				}
				if (place >= 0) places.set(8 + i, place);
				this.#paletteStored = true;
			}
		}
		if (first && stored) this.#paletteStored = true;
		return (index) => SYSTEM_COLORS[index] ?? places.get(index) ?? index;
	}

	#addFonts(records: readonly OldRecord[], color: (index: number) => number, first: boolean): number[] {
		const list: Uint8Array[] = [];
		records.forEach(({ op, data }, i) => {
			if (op === 0x0045) return;
			const r = new ByteReader(data);
			const [height, flags] = [r.u16(), r.u16()];
			const next = records[i + 1];
			// Excel 2 has the colour in a record of its own, and counts without the eight of the system.
			const old = op === 0x0031;
			const own = !old ? r.u16() : next?.op === 0x0045 ? new ByteReader(next.data).u16() : 0x7fff;
			const count = r.u8();
			list.push(this.#font(height, flags, own === 0x7fff ? own : color(old ? own + 8 : own), data.subarray(r.pos, r.pos + count)));
		});
		if (!list.length) list.push(this.#font(200, 0, 0x7fff, bytesOf('Arial')));
		return list.map((font) => {
			if (first) return fontNumber(this.#fonts.push(font) - 1);
			const known = this.#fonts.findIndex((item) => same(item, font));
			return fontNumber(known < 0 ? this.#fonts.push(font) - 1 : known);
		}).concat(first ? this.#fillFonts(list[0]!) : []);
	}

	/** The first four fonts are always there. */
	#fillFonts(font: Uint8Array): number[] {
		while (this.#fonts.length < 4) this.#fonts.push(font);
		return [];
	}

	#font(height: number, flags: number, color: number, name: Uint8Array): Uint8Array {
		const symbol = SYMBOLS.test(String.fromCharCode(...name));
		return new ByteWriter()
			.u16(height)
			.u16(flags & 0xfa)
			.u16(color)
			.u16(flags & 1 ? 700 : 400)
			.u16(0)
			.u8(flags & 4 ? 1 : 0)
			.u8(0)
			.u8(symbol ? 2 : this.#charset)
			.u8(0)
			.u8(name.length)
			.bytes(name)
			.done();
	}

	#addFormats(records: readonly OldRecord[]): number[] {
		if (!records.length) return [...FORMAT_ORDER[this.#version]];
		return records.map(({ op, data }, i) => {
			const at = op === 0x041e ? 2 : 0;
			const bytes = data.subarray(at + 1, at + 1 + (data[at] ?? 0));
			// The first one is General, which has another name in some languages.
			return i === 0 ? 0 : this.#format(bytes, FORMAT_ORDER[this.#version][i]);
		});
	}

	#format(bytes: Uint8Array, builtin: number | undefined): number {
		const text = String.fromCharCode(...bytes);
		const plain = text.replace(/\\([ -])/g, '$1').toLowerCase();
		let id = this.#formatIds.get(text);
		if (id !== undefined) return id;
		if (text === '') return 0;
		const known = Object.entries(XLS_BUILTIN_FORMATS).find(([, code]) => code.toLowerCase() === plain);
		if (known) id = Number(known[0]);
		else {
			const date = (builtin === 14 || builtin === 22) && SYSTEM_DATE.test(plain) ? builtin : US_DATES[plain];
			const free = date !== undefined && ![...this.#formatIds.values()].includes(date);
			id = free ? date : FIRST_OWN_FORMAT + this.#formats.length;
			this.#formats.push(new ByteWriter().u16(id).u8(bytes.length).bytes(bytes).done());
		}
		this.#formatIds.set(text, id);
		return id;
	}

	#push(xf: Xf): number {
		const data = serializeXf(xf);
		const position = this.#xfs.push(data) - 1;
		if (!(xf.type & STYLE_XF) && !this.#xfKeys.has(data.join())) this.#xfKeys.set(data.join(), position);
		return position;
	}

	#find(xf: Xf): number {
		return this.#xfKeys.get(serializeXf(xf).join()) ?? this.#push(xf);
	}

	#addStyles(records: readonly OldRecord[], base: number): void {
		const known = new Set<string>();
		const add = (position: number, builtin: number | undefined, name: Uint8Array, level = 0xff): void => {
			const key = builtin === undefined ? String.fromCharCode(...name).toLowerCase() : `${builtin},${level}`;
			if (known.has(key)) return;
			known.add(key);
			const out = new ByteWriter().u16(position | (builtin === undefined ? 0 : 0x8000));
			this.#styles.push((builtin === undefined ? out.u8(name.length).bytes(name) : out.u8(builtin).u8(level)).done());
		};
		for (const { data } of records) {
			if (data.length < 4) continue;
			const index = new ByteReader(data).u16();
			const position = base + (index & 0xfff);
			const xf = this.#xfs[position];
			if (!xf || !(xf[4]! & STYLE_XF)) continue;
			if (index & 0x8000) add(position, data[2]!, new Uint8Array(), data[3]!);
			else {
				const name = data.subarray(3, 3 + data[2]!);
				add(position, LATER_BUILTINS[String.fromCharCode(...name)], name);
			}
		}
		add(0, 0, new Uint8Array());
	}
}

const same = (left: Uint8Array, right: Uint8Array): boolean =>
	left.length === right.length && left.every((value, i) => value === right[i]);

/** The format of Excel 2: font, number format with protection, and a byte for the rest. */
function oldXf(font: number, format: number, rest: number): Xf {
	const line = (bit: number): readonly [number, number] => [rest & bit ? 1 : 0, 0x40];
	const shaded = (rest & 0x80) !== 0;
	return {
		font, format: format & 0x3f, type: (format >>> 6) & 3, parent: 0,
		// Text is at the bottom of a cell before Excel 4.
		align: (rest & 7) | 0x20, orientation: 0, used: 0xfc,
		// A shaded cell has a fine pattern of dots.
		pattern: shaded ? 17 : 0, fore: 0x40, back: 0x41,
		lines: [line(0x20), line(0x08), line(0x40), line(0x10)],
	};
}

function parseXf(data: Uint8Array, version: OldVersion): Xf {
	const r = new ByteReader(data);
	if (version === 2) {
		const font = r.u8();
		r.skip(1);
		return oldXf(font, r.u8(), r.u8());
	}
	const [font, format] = [r.u8(), r.u8()];
	let head: Pick<Xf, 'type' | 'parent' | 'align' | 'orientation' | 'used'>;
	if (version === 3) {
		const [type, used, align] = [r.u8(), r.u8(), r.u16()];
		head = { type: type & 7, used: used & 0xfc, parent: align >>> 4, align: (align & 0x0f) | 0x20, orientation: 0 };
	} else {
		const [type, align, used] = [r.u16(), r.u8(), r.u8()];
		head = { type: type & 7, used: used & 0xfc, parent: type >>> 4, align: align & 0x3f, orientation: align >>> 6 };
	}
	const [area, one, two] = [r.u16(), r.u16(), r.u16()];
	const line = (value: number): readonly [number, number] => [value & 7, (value >>> 3) & 0x1f];
	return {
		font, format, ...head,
		pattern: area & 0x3f, fore: (area >>> 6) & 0x1f, back: (area >>> 11) & 0x1f,
		lines: [line(one), line(one >>> 8), line(two), line(two >>> 8)],
	};
}

/** `XF` of Excel 5.0, 16 bytes. */
function serializeXf(xf: Xf): Uint8Array {
	const [top, left, bottom, right] = xf.lines as [Xf['lines'][number], Xf['lines'][number], Xf['lines'][number], Xf['lines'][number]];
	return new ByteWriter()
		.u16(xf.font)
		.u16(xf.format)
		.u16((xf.type & 7) | (((xf.type & STYLE_XF ? NO_PARENT : xf.parent) & 0xfff) << 4))
		.u8(xf.align)
		.u8(xf.orientation | xf.used)
		.u16((xf.fore & 0x7f) | ((xf.back & 0x7f) << 7))
		.u16((xf.pattern & 0x3f) | (bottom[0] << 6) | ((bottom[1] & 0x7f) << 9))
		.u16(top[0] | (left[0] << 3) | (right[0] << 6) | ((top[1] & 0x7f) << 9))
		.u16((left[1] & 0x7f) | ((right[1] & 0x7f) << 7))
		.done();
}
