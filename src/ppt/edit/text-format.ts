/**
 * Public text formatting values and their conversion to and from the raw
 * paragraph and character exceptions in `text-props.ts`.
 *
 * @module ppt/edit/text-format
 */

import { ByteWriter } from '../writer/byte-writer.js';
import type { PptNode } from './record-node.js';
import { atom } from './record-node.js';
import { refuse } from './text-body.js';
import {
	autoNumberOf,
	CF_STYLE_BITS,
	PropReader,
	type AutoNumber,
	type CfProps,
	type PfProps,
} from './text-props.js';
import { rgbOf, type StyleChain } from './text-styles.js';

/** A literal colour or one of the eight scheme slots; `scheme` wins when both are given. */
export interface PptColor {
	/** RRGGBB. When read together with `scheme`, the colour that slot resolves to. */
	readonly rgb?: string;
	/** 0 background, 1 text, 2 shadow, 3 title, 4 fill, 5 accent, 6 hyperlink, 7 followed hyperlink. */
	readonly scheme?: number;
}
export interface PptCharacterFormat {
	readonly bold?: boolean;
	readonly italic?: boolean;
	readonly underline?: boolean;
	readonly shadow?: boolean;
	readonly emboss?: boolean;
	readonly fontSizePoints?: number;
	readonly fontName?: string;
	readonly eastAsianFontName?: string;
	readonly symbolFontName?: string;
	readonly color?: PptColor;
	/** Superscript (positive) or subscript (negative) offset, -100 to 100. */
	readonly baselinePercent?: number;
}
export type PptAlignment =
	| 'left'
	| 'center'
	| 'right'
	| 'justify'
	| 'distributed'
	| 'thaiDistributed'
	| 'justifyLow';
/** Relative to the line height, or an absolute distance. */
export type PptSpacing = { readonly percent: number } | { readonly points: number };
export interface PptBulletFormat {
	readonly visible?: boolean;
	readonly character?: string;
	readonly fontName?: string;
	/** Relative to the text size, or absolute. */
	readonly size?: PptSpacing;
	readonly color?: PptColor;
	/** Automatic numbering; `scheme` is a TextAutoNumberSchemeEnum value. */
	readonly numbering?: AutoNumber;
}
export interface PptParagraphFormat {
	/** Outline level, 0 to 4. */
	readonly level?: number;
	readonly alignment?: PptAlignment;
	readonly bullet?: PptBulletFormat;
	readonly lineSpacing?: PptSpacing;
	readonly spaceBefore?: PptSpacing;
	readonly spaceAfter?: PptSpacing;
	/** Left edge of the text in points, shared by all paragraphs of this level. */
	readonly leftMarginPoints?: number;
	/** Left edge of the first line in points, shared by all paragraphs of this level. */
	readonly firstLinePoints?: number;
}
type Change<T> = { readonly [K in keyof T]?: T[K] | null };
/** `null` removes a direct value, so that the inherited one applies again. */
export type PptCharacterChange = Change<PptCharacterFormat>;
export type PptBulletChange = Change<PptBulletFormat>;
export type PptParagraphChange = Change<Omit<PptParagraphFormat, 'bullet' | 'level'>> & {
	readonly level?: number;
	readonly bullet?: PptBulletChange | null;
};

export interface FormatContext {
	fonts: ReadonlyMap<number, string>;
	/** RRGGBB of the eight scheme colours of the sheet. */
	scheme?: readonly string[];
	/** Index of a font, adding it to the presentation when needed. */
	fontIndex?: (name: string) => number;
}

const ALIGNMENTS: readonly PptAlignment[] = [
	'left',
	'center',
	'right',
	'justify',
	'distributed',
	'thaiDistributed',
	'justifyLow',
];
const STYLE_BITS = { bold: 1, italic: 2, underline: 4, shadow: 0x10, emboss: 0x200 } as const;
const STYLE_NAMES = Object.keys(STYLE_BITS) as Array<keyof typeof STYLE_BITS>;
const FONT_FIELDS = [
	['fontName', 'font', 0x10000],
	['eastAsianFontName', 'eastAsianFont', 0x200000],
	['symbolFontName', 'symbolFont', 0x800000],
] as const;

export function readTextColor(value: number, scheme?: readonly string[]): PptColor | undefined {
	const index = value >>> 24;
	if (index === 0xfe) return { rgb: rgbOf(value) };
	if (index > 7) return undefined;
	const rgb = scheme?.[index];
	return rgb ? { scheme: index, rgb } : { scheme: index };
}
/** Bytes R, G, B in the low three bytes, plus the validated scheme slot. */
export function checkColor(color: PptColor): { scheme?: number; bgr: number } {
	if (typeof color !== 'object' || color === null) refuse('Colour must be an object');
	const { rgb, scheme } = color;
	const literal = typeof rgb === 'string' && /^[0-9a-f]{6}$/iu.test(rgb) ? parseInt(rgb, 16) : undefined;
	const bgr =
		literal === undefined
			? 0
			: ((literal & 0xff) << 16) | (literal & 0xff00) | (literal >>> 16);
	if (scheme !== undefined) {
		if (!Number.isInteger(scheme) || scheme < 0 || scheme > 7) refuse('Scheme colour must be 0 to 7');
		return { scheme, bgr };
	}
	if (literal === undefined) refuse('Colour must be six hexadecimal digits');
	return { bgr };
}
function textColor(color: PptColor): number {
	const { scheme, bgr } = checkColor(color);
	return (scheme === undefined ? 0xfe000000 | bgr : (scheme << 24) | bgr) >>> 0;
}

const spacing = (value: number): PptSpacing =>
	value >= 0 ? { percent: value } : { points: -value / 8 };
function spacingValue(value: PptSpacing, what: string, maximum = 13200): number {
	const relative = 'percent' in value;
	const number = relative ? value.percent : value.points * 8;
	if (!Number.isFinite(number) || number < 0 || number > maximum)
		refuse(`${what} is outside the supported range`);
	const rounded = Math.round(number);
	// Zero has no sign, so an absolute zero is the same as zero percent.
	return relative ? rounded : -rounded || 0;
}
/** Bullet sizes store points directly, unlike paragraph spacing. */
function bulletSize(value: PptSpacing): number {
	const relative = 'percent' in value;
	const number = Math.round(relative ? value.percent : value.points);
	if (!(relative ? number >= 25 && number <= 400 : number >= 1 && number <= 4000))
		refuse('Bullet size must be 25 to 400 percent or 1 to 4000 points');
	return relative ? number : -number;
}

/** Drop undefined entries so that absent properties are simply missing. */
function compact<T extends object>(value: T): T {
	const result: Record<string, unknown> = {};
	for (const [key, item] of Object.entries(value)) if (item !== undefined) result[key] = item;
	return Object.freeze(result) as T;
}

/** First value along the chain; a single exception is a chain of one. */
export function characterFormat(chain: readonly CfProps[], context: FormatContext): PptCharacterFormat {
	const pick = (bit: number): CfProps | undefined => chain.find((cf) => cf.mask & bit);
	const flag = (bit: number): boolean | undefined => {
		const cf = pick(bit);
		return cf && ((cf.style ?? 0) & bit) !== 0;
	};
	const font = (field: 'font' | 'eastAsianFont' | 'symbolFont', bit: number): string | undefined => {
		const index = pick(bit)?.[field];
		return index === undefined ? undefined : context.fonts.get(index);
	};
	const color = pick(0x40000)?.color;
	return compact({
		bold: flag(STYLE_BITS.bold),
		italic: flag(STYLE_BITS.italic),
		underline: flag(STYLE_BITS.underline),
		shadow: flag(STYLE_BITS.shadow),
		emboss: flag(STYLE_BITS.emboss),
		fontSizePoints: pick(0x20000)?.size,
		fontName: font('font', 0x10000),
		eastAsianFontName: font('eastAsianFont', 0x200000),
		symbolFontName: font('symbolFont', 0x800000),
		color: color === undefined ? undefined : readTextColor(color, context.scheme),
		baselinePercent: pick(0x80000)?.position,
	});
}

export function paragraphFormat(
	chain: readonly PfProps[],
	level: number,
	numbering: AutoNumber | undefined,
	context: FormatContext,
): PptParagraphFormat {
	const pick = (bit: number): PfProps | undefined => chain.find((pf) => pf.mask & bit);
	// A bullet font, colour or size only applies while its flag is set.
	const enabled = (bit: number): boolean => {
		const pf = pick(bit);
		return !pf || ((pf.bulletFlags ?? 0) & bit) !== 0;
	};
	const visible = pick(1);
	const character = pick(0x80)?.bulletChar;
	const font = enabled(2) ? pick(0x10)?.bulletFont : undefined;
	const size = enabled(8) ? pick(0x40)?.bulletSize : undefined;
	const color = enabled(4) ? pick(0x20)?.bulletColor : undefined;
	const bullet = compact({
		visible: visible && ((visible.bulletFlags ?? 0) & 1) !== 0,
		character: character === undefined ? undefined : String.fromCharCode(character),
		fontName: font === undefined ? undefined : context.fonts.get(font),
		size: size === undefined ? undefined : size >= 0 ? { percent: size } : { points: -size },
		color: color === undefined ? undefined : readTextColor(color, context.scheme),
		numbering,
	});
	const align = pick(0x800)?.align;
	const line = pick(0x1000)?.lineSpacing;
	const before = pick(0x2000)?.spaceBefore;
	const after = pick(0x4000)?.spaceAfter;
	const margin = pick(0x100)?.leftMargin;
	const indent = pick(0x400)?.indent;
	return compact({
		level,
		alignment: align === undefined ? undefined : ALIGNMENTS[align],
		bullet: Object.keys(bullet).length ? bullet : undefined,
		lineSpacing: line === undefined ? undefined : spacing(line),
		spaceBefore: before === undefined ? undefined : spacing(before),
		spaceAfter: after === undefined ? undefined : spacing(after),
		leftMarginPoints: margin === undefined ? undefined : margin / 8,
		firstLinePoints: indent === undefined ? undefined : indent / 8,
	});
}

const flagValue = (value: unknown, what: string): boolean => {
	if (typeof value !== 'boolean') refuse(`${what} must be true, false or null`);
	return value;
};
const fontRef = (name: unknown, context: FormatContext): number => {
	if (typeof name !== 'string' || !context.fontIndex) refuse('Font name must be a string');
	return context.fontIndex(name);
};
const CHARACTER_KEYS = new Set([
	...STYLE_NAMES,
	...FONT_FIELDS.map((field) => field[0]),
	'fontSizePoints',
	'color',
	'baselinePercent',
]);
const PARAGRAPH_KEYS = new Set([
	'level',
	'alignment',
	'bullet',
	'lineSpacing',
	'spaceBefore',
	'spaceAfter',
	'leftMarginPoints',
	'firstLinePoints',
]);
const BULLET_KEYS = new Set(['visible', 'character', 'fontName', 'size', 'color', 'numbering']);
/** Copy caller values once, so accessors cannot change them between checks. */
function snapshot<T extends object>(change: T, known: ReadonlySet<string>, what: string): T {
	if (typeof change !== 'object' || change === null) refuse(`${what} change must be an object`);
	const copy = { ...change };
	for (const key of Object.keys(copy)) if (!known.has(key)) refuse(`Unknown ${what} property ${key}`);
	return copy;
}

/** Turn a requested change into a function over raw character exceptions. */
export function characterChange(
	requested: PptCharacterChange,
	context: FormatContext,
): (cf: CfProps) => CfProps {
	const change = snapshot(requested, CHARACTER_KEYS, 'character format');
	const steps: Array<(cf: CfProps) => void> = [];
	for (const name of STYLE_NAMES) {
		const value = change[name];
		if (value === undefined) continue;
		const bit = STYLE_BITS[name];
		const on = value === null ? false : flagValue(value, name);
		steps.push((cf) => {
			cf.style = ((cf.style ?? 0) & ~bit) | (on ? bit : 0);
			cf.mask = value === null ? cf.mask & ~bit : cf.mask | bit;
			if (!(cf.mask & CF_STYLE_BITS)) delete cf.style;
		});
	}
	const put = (field: Exclude<keyof CfProps, 'mask'>, bit: number, value: number | null): void => {
		steps.push((cf) => {
			if (value === null) {
				cf.mask &= ~bit;
				delete cf[field];
			} else {
				cf.mask |= bit;
				cf[field] = value;
			}
		});
	};
	for (const [name, field, bit] of FONT_FIELDS) {
		const value = change[name];
		if (value === undefined) continue;
		const index = value === null ? null : fontRef(value, context);
		put(field, bit, index);
		// ansiFont overrides the main font for Latin text when both exist.
		if (field === 'font')
			steps.push((cf) => {
				if (!(cf.mask & 0x400000)) return;
				if (index === null) {
					cf.mask &= ~0x400000;
					delete cf.ansiFont;
				} else cf.ansiFont = index;
			});
	}
	if (change.fontSizePoints !== undefined) {
		const size = change.fontSizePoints;
		if (size !== null && (!Number.isSafeInteger(size) || size < 1 || size > 4000))
			refuse('Literal font size must be an integer from 1 to 4000 points');
		put('size', 0x20000, size);
	}
	if (change.color !== undefined)
		put('color', 0x40000, change.color === null ? null : textColor(change.color));
	if (change.baselinePercent !== undefined) {
		const position = change.baselinePercent;
		if (position !== null && (!Number.isInteger(position) || Math.abs(position) > 100))
			refuse('Baseline offset must be an integer from -100 to 100');
		put('position', 0x80000, position);
	}
	return (cf) => {
		for (const step of steps) step(cf);
		return cf;
	};
}

export interface ParagraphEdit {
	level?: number;
	apply: (pf: PfProps) => PfProps;
	/** undefined leaves numbering alone, null removes it. */
	numbering?: AutoNumber | null;
	margins?: { leftMargin?: number | null; indent?: number | null };
}
export function paragraphChange(requested: PptParagraphChange, context: FormatContext): ParagraphEdit {
	const change = snapshot(requested, PARAGRAPH_KEYS, 'paragraph format');
	const steps: Array<(pf: PfProps) => void> = [];
	const put = (
		field: Exclude<keyof PfProps, 'mask' | 'tabStops'>,
		bit: number,
		value: number | null,
	): void => {
		steps.push((pf) => {
			if (value === null) {
				pf.mask &= ~bit;
				delete pf[field];
			} else {
				pf.mask |= bit;
				pf[field] = value;
			}
		});
	};
	/** Bullet flags share one field; null leaves the flag to inheritance. */
	const flag = (bit: number, value: boolean | null): void => {
		steps.push((pf) => {
			pf.bulletFlags = ((pf.bulletFlags ?? 0) & ~bit) | (value ? bit : 0);
			pf.mask = value === null ? pf.mask & ~bit : pf.mask | bit;
			if (!(pf.mask & 0xf)) delete pf.bulletFlags;
		});
	};
	const edit: ParagraphEdit = {
		apply: (pf) => {
			for (const step of steps) step(pf);
			return pf;
		},
	};
	if (change.level !== undefined) {
		if (!Number.isInteger(change.level) || change.level < 0 || change.level > 4)
			refuse('Paragraph level must be 0 to 4');
		edit.level = change.level;
	}
	if (change.alignment !== undefined) {
		const index = change.alignment === null ? null : ALIGNMENTS.indexOf(change.alignment);
		if (index === -1) refuse('Unknown paragraph alignment');
		put('align', 0x800, index);
	}
	for (const [name, bit] of [
		['lineSpacing', 0x1000],
		['spaceBefore', 0x2000],
		['spaceAfter', 0x4000],
	] as const) {
		const value = change[name];
		if (value !== undefined)
			put(name, bit, value === null ? null : spacingValue(value, 'Paragraph spacing'));
	}
	for (const [name, field] of [
		['leftMarginPoints', 'leftMargin'],
		['firstLinePoints', 'indent'],
	] as const) {
		const value = change[name];
		if (value === undefined) continue;
		const units = value === null ? null : Math.round(value * 8);
		if (units !== null && !(units >= 0 && units <= 4000)) refuse('Indent must be 0 to 500 points');
		edit.margins = { ...edit.margins, [field]: units };
	}
	if (change.bullet === null) {
		for (const bit of [1, 2, 4, 8]) flag(bit, null);
		put('bulletChar', 0x80, null);
		put('bulletFont', 0x10, null);
		put('bulletSize', 0x40, null);
		put('bulletColor', 0x20, null);
		edit.numbering = null;
	} else if (change.bullet !== undefined) {
		const bullet = snapshot(change.bullet, BULLET_KEYS, 'bullet');
		if (bullet.visible !== undefined)
			flag(1, bullet.visible === null ? null : flagValue(bullet.visible, 'visible'));
		if (bullet.character !== undefined) {
			if (bullet.character !== null && !/^[^\u0000-\u001f\ud800-\udfff]$/u.test(bullet.character))
				refuse('Bullet must be one printable UTF-16 character');
			put('bulletChar', 0x80, bullet.character === null ? null : bullet.character.charCodeAt(0));
			// A character bullet and automatic numbering exclude each other.
			if (bullet.character !== null && bullet.numbering === undefined) edit.numbering = null;
		}
		if (bullet.fontName !== undefined) {
			put('bulletFont', 0x10, bullet.fontName === null ? null : fontRef(bullet.fontName, context));
			flag(2, bullet.fontName === null ? null : true);
		}
		if (bullet.color !== undefined) {
			put('bulletColor', 0x20, bullet.color === null ? null : textColor(bullet.color));
			flag(4, bullet.color === null ? null : true);
		}
		if (bullet.size !== undefined) {
			put('bulletSize', 0x40, bullet.size === null ? null : bulletSize(bullet.size));
			flag(8, bullet.size === null ? null : true);
		}
		if (bullet.numbering !== undefined) {
			const numbering = bullet.numbering && { ...bullet.numbering };
			if (
				numbering &&
				!(
					Number.isInteger(numbering.scheme) &&
					numbering.scheme >= 0 &&
					numbering.scheme <= 0x28 &&
					Number.isInteger(numbering.startAt) &&
					numbering.startAt >= 1 &&
					numbering.startAt <= 32767
				)
			)
				refuse('Numbering needs a scheme of 0 to 40 and a start of 1 to 32767');
			edit.numbering = numbering;
			if (numbering && bullet.visible === undefined) flag(1, true);
		}
	}
	return edit;
}

export function effectiveCharacter(
	direct: CfProps,
	chain: StyleChain,
	context: FormatContext,
): PptCharacterFormat {
	const format = characterFormat([direct, ...chain.cf], context);
	// Style bits that nothing in the chain states are off.
	return Object.freeze({
		bold: false,
		italic: false,
		underline: false,
		shadow: false,
		emboss: false,
		...format,
	});
}
export const numberingOf = (ext: Uint8Array | undefined): AutoNumber | undefined => autoNumberOf(ext);

/** Change margins of one level in a TextRulerAtom, creating the atom when needed. */
export function editRuler(
	ruler: PptNode | undefined,
	type: number,
	level: number,
	margins: NonNullable<ParagraphEdit['margins']>,
): PptNode {
	const left: Array<number | undefined> = [];
	const indent: Array<number | undefined> = [];
	let levels: number | undefined;
	let defaultTab: number | undefined;
	let tabs: Uint8Array | undefined;
	if (ruler?.data) {
		const reader = new PropReader(ruler.data);
		const flags = reader.u32();
		if (flags & 0x2) levels = reader.u16();
		if (flags & 0x1) defaultTab = reader.u16();
		if (flags & 0x4) {
			const at = reader.pos;
			reader.slice(reader.u16() * 4);
			tabs = reader.bytes.subarray(at, reader.pos);
		}
		for (let i = 0; i < 5; i++) {
			if (flags & (0x8 << i)) left[i] = reader.i16();
			if (flags & (0x100 << i)) indent[i] = reader.i16();
		}
	}
	if (margins.leftMargin !== undefined) left[level] = margins.leftMargin ?? undefined;
	if (margins.indent !== undefined) indent[level] = margins.indent ?? undefined;
	const w = new ByteWriter();
	let flags = 0;
	const add = (bit: number, value: number | undefined): void => {
		if (value === undefined) return;
		flags |= bit;
		w.i16(value);
	};
	add(0x2, levels);
	add(0x1, defaultTab);
	if (tabs) {
		flags |= 0x4;
		w.bytes(tabs);
	}
	for (let i = 0; i < 5; i++) {
		add(0x8 << i, left[i]);
		add(0x100 << i, indent[i]);
	}
	return atom(type, new ByteWriter().u32(flags).append(w).toBytes());
}
