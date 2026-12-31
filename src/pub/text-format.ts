/**
 * Character and paragraph formatting of Quill text: fonts, colours, text
 * styles and the properties of each run.
 *
 * Property numbers were established by setting one property at a time in
 * Publisher 16 and comparing the saved files.
 *
 * @module pub/text-format
 */

import {
	childrenOf,
	encodeBlock,
	encodeFields,
	fieldOf,
	FT,
	isTrue,
	joinBytes,
	longField,
	numberOf,
	parseBlock,
	parseFields,
	PubFormatError,
	QUILL,
	signedOf,
	structField,
	textField,
	trueField,
	u16,
	u32,
	utf16Of,
	viewOf,
	withField,
	wordField,
	type PubField,
} from './fields.js';
import { chunkOf, withChunk, type PubQuill } from './quill.js';
import { refusePub } from './refusal.js';

const EMU = 12700;

export interface PubColor {
	/** RRGGBB. When read together with `scheme`, the colour that slot resolves to. */
	readonly rgb?: string;
	/** Slot of the publication's colour scheme, 0 to 7. */
	readonly scheme?: number;
}
export type PubUnderline =
	| 'none' | 'single' | 'words' | 'double' | 'dotted' | 'thick' | 'dash' | 'dotDash' | 'dotDotDash' | 'wavy'
	| 'wavyHeavy' | 'dottedHeavy' | 'dashHeavy' | 'dotDashHeavy' | 'dotDotDashHeavy' | 'dashLong' | 'dashLongHeavy'
	| 'wavyDouble';
export type PubAlignment =
	| 'left' | 'center' | 'right' | 'interWord' | 'distribute' | 'distributeEastAsia' | 'justified' | 'interIdeograph'
	| 'interCluster' | 'distributeAll' | 'distributeCenterLast' | 'kashida';
export type PubScript = 'normal' | 'superscript' | 'subscript';

export interface PubCharacterFormat {
	readonly fontName?: string;
	readonly fontSizePoints?: number;
	readonly bold?: boolean;
	readonly italic?: boolean;
	readonly underline?: PubUnderline;
	readonly strikethrough?: boolean;
	readonly smallCaps?: boolean;
	readonly allCaps?: boolean;
	readonly script?: PubScript;
	readonly color?: PubColor;
	/** Points above (or, negative, below) the baseline. */
	readonly positionPoints?: number;
	/** Points added between this character and the next. */
	readonly kerningPoints?: number;
	/** Text of this size and larger is kerned by the pairs of its font. */
	readonly pairKerningFromPoints?: number;
	/** Character spacing in percent; 100 is normal. */
	readonly trackingPercent?: number;
	/** Character width in percent; 100 is normal. */
	readonly scalingPercent?: number;
	/** Windows language identifier. */
	readonly languageId?: number;
}
/** `null` removes a property, so that the text style decides again. */
export type PubCharacterChange = { readonly [K in keyof PubCharacterFormat]?: PubCharacterFormat[K] | null };

export type PubLineSpacing = { readonly lines: number } | { readonly points: number };
export type PubTabAlignment = 'left' | 'center' | 'right' | 'decimal';
export type PubTabLeader = 'none' | 'dot' | 'dash' | 'line' | 'bullet';
export interface PubTab {
	readonly positionPoints: number;
	readonly alignment: PubTabAlignment;
	readonly leader: PubTabLeader;
}
export type PubListStyle =
	| 'bullet' | 'arabic' | 'upperRoman' | 'lowerRoman' | 'upperLetter' | 'lowerLetter' | 'ordinal' | 'cardinalText'
	| 'ordinalText' | 'arabicLeadingZero';
export type PubListSeparator = 'parenthesis' | 'doubleParenthesis' | 'period' | 'plain' | 'square' | 'colon' | 'doubleSquare' | 'doubleHyphen';
export interface PubList {
	/** Undefined for an East Asian or other numbering without a name here. */
	readonly style?: PubListStyle;
	/** Bullet character, for `style: 'bullet'`. */
	readonly bullet?: string;
	readonly bulletFontName?: string;
	/** In a change, 0 gives the bullet the size of the letters, and without a size it has 10 points. Undefined when read: the size of the letters. */
	readonly bulletSizePoints?: number;
	/** First number, for numbered lists. */
	readonly start?: number;
	readonly separator?: PubListSeparator;
	/** Distance between the number or bullet and the text. */
	readonly indentPoints?: number;
}
export interface PubParagraphFormat {
	readonly styleName?: string;
	readonly alignment?: PubAlignment;
	readonly rightToLeft?: boolean;
	readonly firstLineIndentPoints?: number;
	readonly leftIndentPoints?: number;
	readonly rightIndentPoints?: number;
	readonly spaceBeforePoints?: number;
	readonly spaceAfterPoints?: number;
	readonly lineSpacing?: PubLineSpacing;
	readonly keepLinesTogether?: boolean;
	readonly keepWithNext?: boolean;
	readonly widowControl?: boolean;
	readonly startInNextTextBox?: boolean;
	readonly lockToBaseline?: boolean;
	readonly tabs?: readonly PubTab[];
	readonly list?: PubList;
}
export type PubParagraphChange = { readonly [K in keyof PubParagraphFormat]?: PubParagraphFormat[K] | null };

export const CP = {
	special: 0x00,
	bold: 0x02,
	italic: 0x03,
	size: 0x0c,
	script: 0x0f,
	strike: 0x10,
	language: 0x12,
	smallCaps: 0x13,
	allCaps: 0x14,
	pairKerning: 0x18,
	position: 0x1a,
	kerning: 0x1b,
	underline: 0x1e,
	tracking: 0x1f,
	scaling: 0x20,
	/** Set on the placeholder character of a field. */
	fieldMark: 0x22,
	fonts: 0x24,
	color: 0x44,
	underlineColor: 0x48,
	fill: 0x58,
	outline: 0x59,
	glow: 0x5b,
	shadow: 0x5c,
	reflection: 0x5d,
} as const;
export const PP = {
	bulletSize: 0x02,
	bulletFont: 0x03,
	alignment: 0x04,
	listIndent: 0x06,
	startInNext: 0x0a,
	firstLine: 0x0c,
	left: 0x0d,
	right: 0x0e,
	before: 0x12,
	after: 0x13,
	listStart: 0x15,
	keepLines: 0x17,
	keepNext: 0x18,
	style: 0x19,
	widow: 0x1d,
	tabs: 0x32,
	lineSpacing: 0x34,
	direction: 0x3a,
	kashida: 0x3c,
	list: 0x57,
	listSeparator: 0x58,
	baseline: 0x5d,
} as const;

const UNDERLINES: Readonly<Record<PubUnderline, number>> = {
	none: 0, single: 1, words: 2, double: 3, dotted: 4, thick: 6, dash: 7, dotDash: 9, dotDotDash: 10, wavy: 11,
	wavyHeavy: 16, dottedHeavy: 17, dashHeavy: 18, dotDashHeavy: 19, dotDotDashHeavy: 20, dashLong: 21,
	dashLongHeavy: 22, wavyDouble: 23,
};
const ALIGNMENTS: readonly PubAlignment[] = [
	'left', 'center', 'right', 'interWord', 'distribute', 'distributeEastAsia', 'justified', 'interIdeograph',
	'interCluster', 'distributeAll', 'distributeCenterLast', 'kashida',
];
/** Right is stored as 1 and centre as 2, and right-to-left text starts at the right. */
function storedAlignment(value: number, rightToLeft: boolean | undefined): number {
	const swapped = value === 1 || value === 2 ? 3 - value : value;
	return rightToLeft && (swapped === 0 || swapped === 2) ? 2 - swapped : swapped;
}
const SCRIPTS: readonly PubScript[] = ['normal', 'superscript', 'subscript'];
const LIST_STYLES: Readonly<Record<PubListStyle, number>> = {
	arabic: 0, upperRoman: 1, lowerRoman: 2, upperLetter: 3, lowerLetter: 4, ordinal: 5, cardinalText: 6,
	ordinalText: 7, arabicLeadingZero: 22, bullet: 23,
};
const NO_LIST = 255;
const SEPARATORS: readonly PubListSeparator[] = [
	'parenthesis', 'doubleParenthesis', 'period', 'plain', 'square', 'colon', 'doubleSquare', 'doubleHyphen',
];
const TAB_ALIGNMENTS: readonly PubTabAlignment[] = ['left', 'right', 'center', 'decimal'];
/** Leader character and the high byte that Publisher stores with the alignment. */
const LEADERS: Readonly<Record<PubTabLeader, readonly [number, number]>> = {
	none: [0, 0], dot: [0x2e, 0xe7], dash: [0x2d, 0xdb], line: [0x5f, 0xcf], bullet: [0xb7, 0],
};
const LINE_UNIT = 96 * EMU;
/** Low bits of the line spacing value. */
const SPACING = { exact: 1, multiple: 2 } as const;

/** Index of names that a built-in style number stands for. */
const STYLE_NAMES: Readonly<Record<number, string>> = {
	1: 'Normal', 2: 'Heading 1', 3: 'Heading 2', 4: 'Heading 3', 5: 'Heading 4', 6: 'Heading 5', 7: 'Heading 6',
	8: 'Heading 7', 49: 'List Bullet', 55: 'List Bullet 2', 63: 'Title', 67: 'Body Text', 81: 'Body Text 2',
	82: 'Body Text 3', 102: 'Title 2', 103: 'Title 3', 104: 'Title 4', 105: 'Title 5', 106: 'Body Text 4',
	107: 'Body Text 5', 108: 'Accent Text', 109: 'Accent Text 2', 110: 'Accent Text 3', 111: 'Accent Text 4',
	112: 'Accent Text 5', 113: 'Accent Text 6', 114: 'Accent Text 7', 115: 'Accent Text 8', 116: 'Accent Text 9',
	117: 'Accent Text 10', 118: 'Organization Name', 119: 'Organization Name 2', 120: 'Individual Name',
	121: 'Job Title', 122: 'Address', 123: 'Tagline',
};

export interface PubTextStyle {
	readonly name: string;
	readonly character: readonly PubField[];
	readonly paragraph: readonly PubField[];
}
/** Lists that runs refer to by position. */
export interface TextTables {
	readonly fonts: readonly string[];
	readonly colors: readonly number[];
	readonly styles: readonly PubTextStyle[];
	/** RRGGBB values of the colour scheme. */
	readonly scheme: readonly (string | undefined)[];
}

/** Size, count, a time stamp and two more values. */
const LIST_HEADER = 20;
/** Items of a style, font or string list: the header, their offsets, the items. */
export function readList(data: Uint8Array): Uint8Array[] {
	if (data.length < LIST_HEADER) throw new PubFormatError('Truncated Quill list');
	const view = viewOf(data);
	const count = view.getUint32(4, true);
	if (LIST_HEADER + 4 * count > data.length) throw new PubFormatError('Quill list exceeds its chunk');
	const offsets = Array.from({ length: count }, (_, i) => LIST_HEADER + view.getUint32(LIST_HEADER + 4 * i, true));
	return offsets.map((start, i) => {
		const end = offsets[i + 1] ?? data.length;
		if (start < LIST_HEADER + 4 * count || end < start || end > data.length) throw new PubFormatError('Invalid Quill list offset');
		return data.subarray(start, end);
	});
}
export function writeList(old: Uint8Array | undefined, items: readonly Uint8Array[]): Uint8Array {
	const head = new Uint8Array(LIST_HEADER);
	if (old) head.set(old.subarray(0, LIST_HEADER));
	const view = viewOf(head);
	let at = 4 * items.length;
	const offsets = items.map((item) => {
		const start = at;
		at += item.length;
		return u32(start);
	});
	view.setUint32(0, at, true);
	view.setUint32(4, items.length, true);
	return joinBytes([head, ...offsets, ...items]);
}
/** Length-prefixed UTF-16 text at the start of an item. */
export function itemText(item: Uint8Array): { text: string; end: number } {
	if (item.length < 2) throw new PubFormatError('Truncated Quill list item');
	const end = 2 + 2 * viewOf(item).getUint16(0, true);
	if (end > item.length) throw new PubFormatError('Quill list item exceeds its size');
	return { text: utf16Of(item.subarray(2, end)), end };
}

export function mergeFields(base: readonly PubField[], own: readonly PubField[]): PubField[] {
	let merged = [...base];
	for (const field of own) {
		if (!field.id && (field.type & ~QUILL) === FT.none) continue;
		// Fonts are listed by script, and text may state only some of them.
		const scripts = field.id === CP.fonts ? fieldOf(merged, CP.fonts) : undefined;
		const next = scripts?.fields && field.fields ? { ...field, fields: mergeFields(scripts.fields, field.fields) } : field;
		merged = withField(merged, field.id, next);
	}
	return merged;
}

/** One text style as the three style lists hold it. */
export interface StoredStyle {
	/** Empty for a built-in style, which only has a number. */
	readonly label: string;
	readonly number: number;
	/** All properties that hold for the style, those of its base style included. */
	readonly character: readonly PubField[];
	readonly paragraph: readonly PubField[];
	/** What the style states itself; empty when it is not based on another one. */
	readonly ownCharacter: readonly PubField[];
	readonly ownParagraph: readonly PubField[];
	/** Position of the style this one is based on, or -1. */
	readonly base: number;
	/** Position of the style of the paragraph that follows. */
	readonly next: number;
}
/** Names, properties, and links between styles. */
const STYLE_LISTS = [0, 1, 2] as const;
export const styleName = (style: Pick<StoredStyle, 'label' | 'number'>): string => style.label || STYLE_NAMES[style.number] || `Style ${style.number}`;
/** Size in words, a field block and two more bytes. */
const LINKS = { base: 2, next: 6, own: 10 } as const;

export function readStoredStyles(quill: PubQuill): StoredStyle[] {
	const [names, properties, links] = STYLE_LISTS.map((index) => chunkOf(quill, 'STSH', index)?.data);
	if (!names || !properties || !links) return [];
	const labels = readList(names);
	const bodies = readList(properties);
	const bases = readList(links);
	if (bodies.length !== labels.length * 2 || bases.length !== bodies.length) throw new PubFormatError('Quill style lists disagree');
	const body = (index: number): PubField[] => (bodies[index]!.length >= 6 ? parseBlock(bodies[index]!, 2).fields : []);
	const own = (index: number): PubField[] => (bases[index]!.length >= LINKS.own + 4 ? parseBlock(bases[index]!, LINKS.own).fields : []);
	const link = (index: number, at: number): number => (bases[index]!.length >= at + 4 ? viewOf(bases[index]!).getInt32(at, true) : -1);
	return labels.map((label, i) => {
		const { text, end } = itemText(label);
		return {
			label: text,
			number: label.length >= end + 4 ? -viewOf(label).getInt32(end, true) : 0,
			character: body(i * 2),
			paragraph: body(i * 2 + 1),
			ownCharacter: own(i * 2),
			ownParagraph: own(i * 2 + 1),
			base: link(i * 2, LINKS.base),
			next: link(i * 2, LINKS.next),
		};
	});
}
export function writeStoredStyles(quill: PubQuill, styles: readonly StoredStyle[]): PubQuill {
	const old = STYLE_LISTS.map((index) => chunkOf(quill, 'STSH', index)?.data);
	const sized = (parts: readonly Uint8Array[]): Uint8Array => {
		const length = parts.reduce((sum, part) => sum + part.length, 2);
		if (length > 0x1fffe) refusePub('The text style has too many properties');
		return joinBytes([u16(length / 2), ...parts, u16(0)]);
	};
	// Every field takes an even number of bytes, so the size in words is exact.
	const body = (fields: readonly PubField[]): Uint8Array => sized([encodeBlock(fields)]);
	const lists = [
		styles.map(({ label, number }) => joinBytes([u16(label.length), textField(0, label).data!, u32(-number)])),
		styles.flatMap((style) => [body(style.character), body(style.paragraph)]),
		styles.flatMap(({ base, next, ownCharacter, ownParagraph }) =>
			[ownCharacter, ownParagraph].map((fields) => sized([u32(base), u32(next), encodeBlock(fields)])),
		),
	];
	return STYLE_LISTS.reduce((result, index) => withChunk(result, 'STSH', index, writeList(old[index], lists[index]!), 'STSH'), quill);
}
const readStyles = (quill: PubQuill): PubTextStyle[] =>
	readStoredStyles(quill).map((style) => ({ name: styleName(style), character: style.character, paragraph: style.paragraph }));

/** Colour items follow the count, their size in memory and an unused value. */
const COLOR_HEADER = 12;
function readColors(data: Uint8Array | undefined): PubField[][] {
	if (!data || data.length < COLOR_HEADER) return [];
	const count = viewOf(data).getUint32(0, true);
	const items: PubField[][] = [];
	let at = COLOR_HEADER;
	for (let i = 0; i < count; i++) {
		const block = parseBlock(data, at);
		items.push(block.fields);
		at = block.end;
	}
	return items;
}
export function readTextTables(quill: PubQuill, scheme: readonly (string | undefined)[]): TextTables {
	const fonts = chunkOf(quill, 'FONT');
	return {
		fonts: fonts ? readList(fonts.data).map((item) => itemText(item).text) : [],
		colors: readColors(chunkOf(quill, 'PL')?.data).map((item) => numberOf(item, 1) ?? 0),
		styles: readStyles(quill),
		scheme,
	};
}

const SCHEME_FLAG = 0x08;
/** A colour that Publisher mixes again when the scheme changes: of which one, and how. */
export interface MixedColor extends PubColor {
	readonly mix: readonly [from: number, how: number];
}
/** Colours computed from another one have flags this model does not resolve. */
export function decodeColor(value: number, scheme: readonly (string | undefined)[]): PubColor | undefined {
	const flags = value >>> 24;
	if (flags & SCHEME_FLAG) {
		const index = value & 0xff;
		const rgb = scheme[index];
		if (index > 7 || flags !== SCHEME_FLAG) return undefined;
		return Object.freeze(rgb ? { scheme: index, rgb } : { scheme: index });
	}
	if (flags) return undefined;
	const rgb = [value & 255, (value >>> 8) & 255, (value >>> 16) & 255].map((part) => part.toString(16).padStart(2, '0'));
	return Object.freeze({ rgb: rgb.join('').toUpperCase() });
}
export function encodeColor(color: PubColor): number {
	if (typeof color !== 'object' || color === null) refusePub('Colour must be an object');
	if (color.scheme !== undefined) {
		if (!Number.isInteger(color.scheme) || color.scheme < 0 || color.scheme > 7) refusePub('Scheme colour must be 0 to 7');
		return ((SCHEME_FLAG << 24) | color.scheme) >>> 0;
	}
	if (typeof color.rgb !== 'string' || !/^[0-9a-f]{6}$/iu.test(color.rgb)) refusePub('Colour must be six hexadecimal digits');
	const value = parseInt(color.rgb, 16);
	return ((value & 255) << 16) | (value & 0xff00) | (value >>> 16);
}

const round = (value: number): number => Math.round(value * 1000) / 1000;
const points = (fields: readonly PubField[], id: number): number | undefined => {
	const value = signedOf(fields, id);
	return value === undefined ? undefined : round(value / EMU);
};
/** Two byte fields that hold a byte; the other byte has no meaning. */
const byteOf = (fields: readonly PubField[], id: number): number | undefined => {
	const value = numberOf(fields, id);
	return value === undefined ? undefined : value & 0xff;
};
const flag = (fields: readonly PubField[], id: number): boolean | undefined =>
	fieldOf(fields, id) ? isTrue(fields, id) : undefined;
const nameOf = <T extends string>(names: Readonly<Record<T, number>>, value: number | undefined): T | undefined =>
	value === undefined ? undefined : (Object.keys(names) as T[]).find((name) => names[name] === value);

/** Drop members that are undefined and freeze. */
function tidy<T extends object>(value: T): T {
	return Object.freeze(Object.fromEntries(Object.entries(value).filter((entry) => entry[1] !== undefined)) as T);
}

function colorIndex(fields: readonly PubField[]): number | undefined {
	return numberOf(childrenOf(fields, CP.fill), 1) ?? numberOf(childrenOf(fields, CP.color), 0);
}
export function characterFormat(fields: readonly PubField[], tables: TextTables): PubCharacterFormat {
	const font = numberOf(childrenOf(childrenOf(fields, CP.fonts), 0), 0);
	const color = colorIndex(fields);
	const stored = color === undefined ? undefined : tables.colors[color];
	const underline = byteOf(fields, CP.underline);
	const percent = (id: number): number | undefined => {
		const value = numberOf(fields, id);
		return value === undefined ? undefined : value / 10;
	};
	return tidy({
		fontName: font === undefined ? undefined : tables.fonts[font],
		fontSizePoints: points(fields, CP.size),
		bold: flag(fields, CP.bold),
		italic: flag(fields, CP.italic),
		underline: underline === undefined ? undefined : nameOf(UNDERLINES, underline),
		strikethrough: flag(fields, CP.strike),
		smallCaps: flag(fields, CP.smallCaps),
		allCaps: flag(fields, CP.allCaps),
		script: SCRIPTS[byteOf(fields, CP.script) ?? -1],
		color: stored === undefined ? undefined : decodeColor(stored, tables.scheme),
		positionPoints: points(fields, CP.position),
		kerningPoints: points(fields, CP.kerning),
		pairKerningFromPoints: points(fields, CP.pairKerning),
		trackingPercent: percent(CP.tracking),
		scalingPercent: percent(CP.scaling),
		languageId: numberOf(fields, CP.language),
	});
}

function readTabs(fields: readonly PubField[]): readonly PubTab[] | undefined {
	const data = fieldOf(fields, PP.tabs)?.data;
	if (!data) return undefined;
	return Object.freeze(
		childrenOf(parseFields(data), 0x28).map((item) => {
			const align = numberOf(item.fields, 1) ?? 0;
			const character = numberOf(item.fields, 2) ?? 0;
			const leader = (Object.keys(LEADERS) as PubTabLeader[]).find((name) => LEADERS[name][0] === character);
			return Object.freeze({
				positionPoints: points(item.fields!, 0) ?? 0,
				alignment: TAB_ALIGNMENTS[align & 255] ?? 'left',
				leader: leader ?? 'none',
			});
		}),
	);
}
/** Publisher leaves out the separator of a list whose numbers have none. */
const PLAIN_SEPARATOR = 3 * 0x10000;
function readListFormat(fields: readonly PubField[], tables: TextTables): PubList | undefined {
	const list = fieldOf(fields, PP.list)?.fields;
	const kind = numberOf(list, 0);
	if (kind === undefined || kind === NO_LIST) return undefined;
	const bullet = kind === LIST_STYLES.bullet;
	const font = numberOf(fields, PP.bulletFont);
	const code = numberOf(list, 1);
	return tidy({
		style: nameOf(LIST_STYLES, kind),
		bullet: bullet && code ? String.fromCodePoint(Math.min(code, 0x10ffff)) : undefined,
		bulletFontName: bullet && font !== undefined ? tables.fonts[font] : undefined,
		bulletSizePoints: bullet ? points(fields, PP.bulletSize) : undefined,
		start: bullet ? undefined : (numberOf(fields, PP.listStart) ?? 1),
		separator: bullet ? undefined : SEPARATORS[(numberOf(fields, PP.listSeparator) ?? PLAIN_SEPARATOR) >>> 16],
		indentPoints: points(fields, PP.listIndent),
	});
}
function readLineSpacing(fields: readonly PubField[]): PubLineSpacing | undefined {
	const value = numberOf(fields, PP.lineSpacing);
	if (value === undefined) return undefined;
	if ((value & 7) === SPACING.multiple) return Object.freeze({ lines: round((value & ~7) / LINE_UNIT) });
	return (value & 7) === SPACING.exact ? Object.freeze({ points: round((value & ~7) / 8 / EMU) }) : undefined;
}
export const styleIndexOf = (fields: readonly PubField[]): number => numberOf(fields, PP.style) ?? 0;
export function paragraphFormat(fields: readonly PubField[], tables: TextTables): PubParagraphFormat {
	const direction = byteOf(fields, PP.direction);
	const rightToLeft = direction === undefined ? undefined : direction !== 0;
	const stored = byteOf(fields, PP.alignment) ?? (rightToLeft ? 0 : undefined);
	const aligned = stored === undefined ? undefined : ALIGNMENTS[storedAlignment(stored, rightToLeft)];
	const style = numberOf(fields, PP.style);
	return tidy({
		styleName: style === undefined ? undefined : tables.styles[style]?.name,
		alignment: aligned,
		rightToLeft,
		firstLineIndentPoints: points(fields, PP.firstLine),
		leftIndentPoints: points(fields, PP.left),
		rightIndentPoints: points(fields, PP.right),
		spaceBeforePoints: points(fields, PP.before),
		spaceAfterPoints: points(fields, PP.after),
		lineSpacing: readLineSpacing(fields),
		keepLinesTogether: flag(fields, PP.keepLines),
		keepWithNext: flag(fields, PP.keepNext),
		widowControl: flag(fields, PP.widow),
		startInNextTextBox: flag(fields, PP.startInNext),
		lockToBaseline: flag(fields, PP.baseline),
		tabs: readTabs(fields),
		list: readListFormat(fields, tables),
	});
}
/** Look of text for which nothing is stated: the first font of the list in 12 points. */
const DEFAULT_LOOK: readonly PubField[] = [
	longField(CP.size, 12 * EMU, FT.long | QUILL),
	structField(CP.fonts, [structField(0, [wordField(0, 0)])], FT.struct | QUILL),
];
/** Text without a list. */
const PLAIN_LIST = (): PubField => structField(PP.list, [longField(0, NO_LIST, FT.long | QUILL), longField(1, 0, FT.long | QUILL), longField(2, 0, FT.long | QUILL)], FT.struct | QUILL);
const NEUTRAL_LONGS: ReadonlyMap<number, number> = new Map([
	[CP.size, 12 * EMU], [CP.position, 0], [CP.kerning, 0], [CP.tracking, 1000], [CP.scaling, 1000], [CP.script, 0], [CP.underline, 0],
]);
const NEUTRAL_PARAGRAPH: ReadonlyMap<number, number> = new Map([
	[PP.alignment, 0], [PP.firstLine, 0], [PP.left, 0], [PP.right, 0], [PP.before, 0], [PP.after, 0], [PP.direction, 0], [PP.listIndent, 0],
	[PP.lineSpacing, LINE_UNIT | SPACING.multiple],
]);
const withValue = (field: PubField, value: number): PubField => ({ ...field, data: field.data!.length === 2 ? u16(value) : u32(value) });
const isSwitch = (field: PubField): boolean => (field.type & ~QUILL) === FT.true;
/** A field that takes back what a base style states; undefined for one this model does not know. */
export function neutralField(field: PubField, kind: 'character' | 'paragraph'): PubField | undefined {
	if (isSwitch(field)) return { ...field, type: FT.none | QUILL };
	const value = (kind === 'character' ? NEUTRAL_LONGS : NEUTRAL_PARAGRAPH).get(field.id);
	if (value !== undefined && field.data) return withValue(field, value);
	if (kind === 'paragraph') return field.id === PP.list ? PLAIN_LIST() : undefined;
	const zero = (item: PubField): PubField => (item.fields ? { ...item, fields: item.fields.map(zero) } : item.data ? withValue(item, 0) : item);
	if (field.id === CP.fonts || field.id === CP.color || field.id === CP.underlineColor) return zero(field);
	return field.id === CP.fill ? { ...field, fields: field.fields!.map((item) => (item.id === 1 ? withValue(item, 0) : item)) } : undefined;
}
/** Character properties of a style, down to what holds when nothing states them. */
export const styleCharacters = (character: readonly PubField[]): readonly PubField[] => mergeFields(DEFAULT_LOOK, character);
export const effectiveCharacters = (
	run: readonly PubField[],
	paragraph: readonly PubField[],
	tables: TextTables,
): readonly PubField[] => mergeFields(styleCharacters(tables.styles[styleIndexOf(paragraph)]?.character ?? []), run);
export const effectiveParagraph = (paragraph: readonly PubField[], tables: TextTables): readonly PubField[] =>
	mergeFields(tables.styles[styleIndexOf(paragraph)]?.paragraph ?? [], paragraph);

/** Fonts and colours that a change adds to the lists of the text stream. */
export class TextTableEditor {
	#quill: PubQuill;
	tables: TextTables;
	constructor(quill: PubQuill, scheme: readonly (string | undefined)[]) {
		this.#quill = quill;
		this.tables = readTextTables(quill, scheme);
	}
	get quill(): PubQuill {
		return this.#quill;
	}
	font(name: string): number {
		if (typeof name !== 'string' || !name || name.length > 31 || /[\0-\x1f]/u.test(name)) refusePub('Font name must have 1 to 31 characters');
		const wanted = name.toLowerCase();
		const found = this.tables.fonts.findIndex((font) => font.toLowerCase() === wanted);
		if (found >= 0) return found;
		const chunk = chunkOf(this.#quill, 'FONT');
		if (!chunk) refusePub('The publication has no font list');
		const items = readList(chunk.data);
		// The number behind the name only has to be unique.
		const last = Math.max(0, ...items.map((item) => viewOf(item).getUint32(itemText(item).end, true) & 0xffff));
		const characters = new Uint8Array(name.length * 2);
		[...Array(name.length).keys()].forEach((i) => viewOf(characters).setUint16(i * 2, name.charCodeAt(i), true));
		items.push(joinBytes([u16(name.length), characters, u32(last + 1)]));
		this.#quill = withChunk(this.#quill, 'FONT', 0, writeList(chunk.data, items));
		this.tables = { ...this.tables, fonts: [...this.tables.fonts, name] };
		return items.length - 1;
	}
	color(color: PubColor | MixedColor): number {
		const value = encodeColor(color);
		const mix = 'mix' in color ? color.mix : undefined;
		const parts = [value, ...(mix ?? [])];
		// A mixed colour that looks the same today does not under another scheme.
		const found = mix
			? readColors(chunkOf(this.#quill, 'PL')?.data).findIndex((item) => parts.every((part, i) => numberOf(item, 1 + i) === part))
			: this.tables.colors.findIndex((other, i) => i > 0 && other === value);
		if (found >= 0) return found;
		const chunk = chunkOf(this.#quill, 'PL');
		if (!chunk || !this.tables.colors.length) refusePub('The publication has no text colour list');
		const item = encodeBlock([
			...parts.map((part, i) => longField(1 + i, part, FT.long | QUILL)),
			{ id: 6, type: FT.blob | QUILL, data: u16(0) },
		]);
		const data = joinBytes([chunk.data, item]);
		viewOf(data).setUint32(0, this.tables.colors.length + 1, true);
		viewOf(data).setUint32(4, 16 + 12 * (this.tables.colors.length + 1), true);
		this.#quill = withChunk(this.#quill, 'PL', 0, data);
		this.tables = { ...this.tables, colors: [...this.tables.colors, value] };
		return this.tables.colors.length - 1;
	}
}

const LONG = FT.long | QUILL;
const SHORT = FT.short | QUILL;
const WORD = FT.word | QUILL;
const STRUCT = FT.struct | QUILL;
const boolField = (id: number, value: unknown, what: string): PubField => {
	if (typeof value !== 'boolean') refusePub(`${what} must be true or false`);
	return trueField(id, (value ? FT.true : FT.none) | QUILL);
};
const pointsField = (id: number, value: unknown, what: string, low: number, high: number): PubField => {
	if (typeof value !== 'number' || !(value >= low && value <= high)) refusePub(`${what} must be ${low} to ${high} points`);
	return longField(id, Math.round(value * EMU), LONG);
};
function known(change: object, keys: readonly string[], what: string): void {
	if (typeof change !== 'object' || change === null || Array.isArray(change)) refusePub(`${what} must be an object`);
	for (const key of Object.keys(change)) if (!keys.includes(key)) refusePub(`Unknown ${what} property ${key}`);
}
type Setter<T> = (value: T) => PubField | readonly PubField[];

/** Script tags that Publisher repeats a font for. */
const FONT_SCRIPTS = [0, 1, 2, 3, 4, 5, 0x2a, 0x2c];

const CHARACTER_IDS: Readonly<Record<keyof PubCharacterFormat, readonly number[]>> = {
	fontName: [CP.fonts], fontSizePoints: [CP.size], bold: [CP.bold], italic: [CP.italic], underline: [CP.underline],
	strikethrough: [CP.strike], smallCaps: [CP.smallCaps], allCaps: [CP.allCaps], script: [CP.script],
	color: [CP.color, CP.fill], positionPoints: [CP.position], kerningPoints: [CP.kerning], pairKerningFromPoints: [CP.pairKerning],
	trackingPercent: [CP.tracking], scalingPercent: [CP.scaling], languageId: [CP.language],
};
/** Field changes for a character format: undefined removes a field. */
export function characterChanges(change: PubCharacterChange, editor: TextTableEditor): Map<number, PubField | undefined> {
	known(change, Object.keys(CHARACTER_IDS), 'character format');
	const percent = (id: number, value: number, what: string, low: number, high: number): PubField => {
		if (typeof value !== 'number' || !(value >= low && value <= high)) refusePub(`${what} must be ${low} to ${high} percent`);
		return wordField(id, Math.round(value * 10), WORD);
	};
	const setters: { [K in keyof Required<PubCharacterFormat>]: Setter<NonNullable<PubCharacterFormat[K]>> } = {
		fontName: (name) => {
			const index = editor.font(name);
			return structField(CP.fonts, FONT_SCRIPTS.map((tag) => structField(tag, [wordField(0, index)])), STRUCT);
		},
		fontSizePoints: (value) => pointsField(CP.size, value, 'Font size', 0.5, 999.9),
		bold: (value) => boolField(CP.bold, value, 'Bold'),
		italic: (value) => boolField(CP.italic, value, 'Italic'),
		underline: (value) =>
			wordField(CP.underline, Object.hasOwn(UNDERLINES, value) ? UNDERLINES[value] : refusePub('Unknown underline'), SHORT),
		strikethrough: (value) => boolField(CP.strike, value, 'Strikethrough'),
		smallCaps: (value) => boolField(CP.smallCaps, value, 'Small caps'),
		allCaps: (value) => boolField(CP.allCaps, value, 'All caps'),
		script: (value) => {
			const index = SCRIPTS.indexOf(value);
			return wordField(CP.script, index < 0 ? refusePub('Unknown script position') : index, SHORT);
		},
		color: (value) => {
			const index = editor.color(value);
			return [
				structField(CP.color, [longField(0, index, LONG)], STRUCT),
				structField(CP.fill, [wordField(0, 1, SHORT), longField(1, index, LONG), longField(2, 100000, LONG)], STRUCT),
			];
		},
		positionPoints: (value) => pointsField(CP.position, value, 'Position', -1584, 1584),
		kerningPoints: (value) => pointsField(CP.kerning, value, 'Kerning', -600, 600),
		pairKerningFromPoints: (value) => pointsField(CP.pairKerning, value, 'Pair kerning', 0.5, 999.9),
		trackingPercent: (value) => percent(CP.tracking, value, 'Tracking', 0.1, 600),
		scalingPercent: (value) => percent(CP.scaling, value, 'Scaling', 0.1, 600),
		languageId: (value) =>
			longField(CP.language, Number.isInteger(value) && value > 0 && value < 0x10000 ? value : refusePub('Invalid language identifier'), LONG),
	};
	return collect(change, CHARACTER_IDS, setters);
}
function collect<T extends object>(
	change: { readonly [K in keyof T]?: T[K] | null },
	ids: Readonly<Record<keyof T, readonly number[]>>,
	setters: { [K in keyof Required<T>]: Setter<NonNullable<T[K]>> },
): Map<number, PubField | undefined> {
	const changes = new Map<number, PubField | undefined>();
	for (const key of Object.keys(change) as (keyof T)[]) {
		const value = change[key];
		if (value === undefined) continue;
		for (const id of ids[key]) changes.set(id, undefined);
		if (value === null) continue;
		const fields = setters[key](value as NonNullable<T[typeof key]>);
		for (const field of Array.isArray(fields) ? fields : [fields as PubField]) changes.set(field.id, field);
	}
	return changes;
}

const PARAGRAPH_IDS: Readonly<Record<keyof PubParagraphFormat, readonly number[]>> = {
	styleName: [PP.style], alignment: [PP.alignment, PP.kashida], rightToLeft: [PP.direction], firstLineIndentPoints: [PP.firstLine],
	leftIndentPoints: [PP.left], rightIndentPoints: [PP.right], spaceBeforePoints: [PP.before],
	spaceAfterPoints: [PP.after], lineSpacing: [PP.lineSpacing], keepLinesTogether: [PP.keepLines],
	keepWithNext: [PP.keepNext], widowControl: [PP.widow], startInNextTextBox: [PP.startInNext],
	lockToBaseline: [PP.baseline], tabs: [PP.tabs],
	list: [PP.list, PP.listSeparator, PP.listStart, PP.listIndent, PP.bulletFont, PP.bulletSize],
};
export function paragraphChanges(change: PubParagraphChange, editor: TextTableEditor): Map<number, PubField | undefined> {
	known(change, Object.keys(PARAGRAPH_IDS), 'paragraph format');
	const indent = (id: number, what: string, low = 0): Setter<number> => (value) => pointsField(id, value, what, low, 1584);
	const setters: { [K in keyof Required<PubParagraphFormat>]: Setter<NonNullable<PubParagraphFormat[K]>> } = {
		styleName: (name) => {
			const index = editor.tables.styles.findIndex((style) => style.name === name);
			return wordField(PP.style, index < 0 ? refusePub('The publication has no text style with this name') : index, WORD);
		},
		alignment: (value) => {
			const index = ALIGNMENTS.indexOf(value);
			if (index < 0) refusePub('Unknown alignment');
			return wordField(PP.alignment, storedAlignment(index, false), SHORT);
		},
		rightToLeft: (value) => {
			if (typeof value !== 'boolean') refusePub('Right to left must be true or false');
			return wordField(PP.direction, value ? 0xff : 0, SHORT);
		},
		firstLineIndentPoints: indent(PP.firstLine, 'First line indent', -1584),
		leftIndentPoints: indent(PP.left, 'Left indent'),
		rightIndentPoints: indent(PP.right, 'Right indent'),
		spaceBeforePoints: indent(PP.before, 'Space before'),
		spaceAfterPoints: indent(PP.after, 'Space after'),
		lineSpacing: (value) => {
			known(value, ['lines', 'points'], 'line spacing');
			const { lines, points: exact } = value as { lines?: number; points?: number };
			if ((lines === undefined) === (exact === undefined)) refusePub('Line spacing needs either lines or points');
			const given = lines ?? exact;
			const top = lines === undefined ? 1584 : 124;
			if (typeof given !== 'number' || !(given > 0 && given <= top)) refusePub(`Line spacing must be more than 0 and at most ${top}`);
			const raw = Math.round((given * (lines === undefined ? 8 * EMU : LINE_UNIT)) / 8) * 8;
			return longField(PP.lineSpacing, raw | (lines === undefined ? SPACING.exact : SPACING.multiple), LONG);
		},
		keepLinesTogether: (value) => boolField(PP.keepLines, value, 'Keep lines together'),
		keepWithNext: (value) => boolField(PP.keepNext, value, 'Keep with next'),
		widowControl: (value) => boolField(PP.widow, value, 'Widow control'),
		startInNextTextBox: (value) => boolField(PP.startInNext, value, 'Start in next text box'),
		lockToBaseline: (value) => boolField(PP.baseline, value, 'Lock to baseline'),
		tabs: (value) => {
			if (!Array.isArray(value) || value.length > 64) refusePub('Tabs must be a list of at most 64');
			if (!value.length) return [];
			const sorted = [...(value as readonly PubTab[])].sort((a, b) => a.positionPoints - b.positionPoints);
			const items = sorted.map((tab, i) => {
				known(tab, ['positionPoints', 'alignment', 'leader'], 'tab');
				const alignment = TAB_ALIGNMENTS.indexOf(tab.alignment ?? 'left');
				const leader = LEADERS[tab.leader ?? 'none'];
				if (alignment < 0 || !leader) refusePub('Unknown tab alignment or leader');
				const position = pointsField(0, tab.positionPoints, 'Tab position', 0, 1584);
				const code = alignment ? alignment | (leader[1] << 8) : 0;
				return structField(i, [
					{ ...position, type: FT.long },
					...(code ? [wordField(1, code, FT.short)] : []),
					...(leader[0] ? [wordField(2, leader[0])] : []),
				]);
			});
			return {
				id: PP.tabs,
				type: FT.blob | QUILL,
				data: encodeFields([wordField(0x27, items.length, WORD), structField(0x28, items, STRUCT)]),
			};
		},
		list: (value) => {
			known(value, ['style', 'bullet', 'bulletFontName', 'bulletSizePoints', 'start', 'separator', 'indentPoints'], 'list');
			const style = value.style ?? 'bullet';
			if (!Object.hasOwn(LIST_STYLES, style)) refusePub('Unknown list style');
			const fields: PubField[] = [];
			let code = 0;
			if (style === 'bullet') {
				const bullet = value.bullet ?? '\u00b7';
				if (typeof bullet !== 'string' || [...bullet].length !== 1) refusePub('A bullet must be one character');
				if (value.start !== undefined || value.separator !== undefined) refusePub('A bullet list has no numbers');
				code = bullet.codePointAt(0)!;
				if (code < 0x20) refusePub('A bullet must be a printable character');
				if (value.bulletSizePoints !== 0) fields.push(pointsField(PP.bulletSize, value.bulletSizePoints ?? 10, 'Bullet size', 0.5, 999.9));
				fields.push(wordField(PP.bulletFont, editor.font(value.bulletFontName ?? 'Symbol'), WORD));
			} else {
				if (value.bullet !== undefined || value.bulletFontName !== undefined || value.bulletSizePoints !== undefined)
					refusePub('A numbered list has no bullet');
				const start = value.start ?? 1;
				if (!Number.isInteger(start) || start < 1 || start > 32767) refusePub('A list must start at 1 to 32767');
				if (start !== 1) fields.push(longField(PP.listStart, start, LONG));
				const separator = SEPARATORS.indexOf(value.separator ?? 'period');
				if (separator < 0) refusePub('Unknown list separator');
				fields.push(longField(PP.listSeparator, separator * 0x10000, LONG));
			}
			if (value.indentPoints !== undefined) fields.push(pointsField(PP.listIndent, value.indentPoints, 'List indent', 0, 1584));
			fields.push(structField(PP.list, [longField(0, LIST_STYLES[style], LONG), longField(1, code, LONG), longField(2, 0, LONG)], STRUCT));
			return fields;
		},
	};
	return collect(change, PARAGRAPH_IDS, setters);
}

/** Apply field changes to a run; every run keeps its leading empty field. */
export function applyChanges(fields: readonly PubField[], changes: ReadonlyMap<number, PubField | undefined>): PubField[] {
	const lead = fields[0]?.id === 0 && (fields[0].type & ~QUILL) === FT.none ? fields[0] : undefined;
	let next = lead ? fields.slice(1) : [...fields];
	for (const [id, field] of changes) next = withField(next, id, field);
	return [lead ?? { id: 0, type: FT.none, data: new Uint8Array() }, ...next];
}
