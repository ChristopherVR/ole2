/**
 * Change the formatting stored in a style: the STD record of the stylesheet
 * is rebuilt, every other record is copied ([MS-DOC] 2.9.258, 2.9.271).
 *
 * @module doc-edit-styles
 */
import { BUILT_IN_STYLES, builtInStyle, FURTHER_STYLES } from './doc-builtin-styles.js';
import type { BuiltInStyle } from './doc-builtin-styles.js';
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits, paragraphEdits } from './doc-edit-format.js';
import type { CharacterFormatContext, ParagraphFormatContext } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { addList, copyFormatTables } from './doc-edit-lists.js';
import type { DocNewListOptions } from './doc-edit-lists.js';
import { styleParagraphProps } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { editTableStyle } from './doc-edit-table-styles.js';
import type { DocTableStyleChange } from './doc-edit-table-styles.js';
import { builtInStyleName } from './doc-styles.js';
import { TABLE_STYLE_FONTS } from './doc-table-style-data.js';
import { chain } from './doc-edit-text.js';
import { concatBytes, editGrpprl, joinPrls, prl16, splitPrls } from './doc-edit-prl.js';
import { openEditSource, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';

const STSH = 1;
const u16 = (v: number) => Uint8Array.of(v & 255, v >>> 8);

export interface StyleChange {
	character?: DocCharacterFormatChange | undefined;
	paragraph?: Omit<DocParagraphFormatChange, 'styleId'> | undefined;
	/** Borders, shading and parts of a table style. Tables show them after `table.applyStyle()`. */
	table?: DocTableStyleChange | undefined;
}

const EMPTY = new Uint8Array(0);
/** Fonts for ASCII, East Asian, other and complex text. */
const FONT_SPRMS: ReadonlySet<number> = new Set([0x4a4f, 0x4a50, 0x4a51, 0x4a5e]);
const STK = { paragraph: 1, character: 2, table: 3, list: 4 } as const;

export interface StdParts {
	/** Size of the fixed part: 10, or 18 with the fields of Word 2000. */
	cbBase: number;
	sti: number;
	type: keyof typeof STK;
	name: string;
	/** 0xfff for none. */
	base: number;
	next: number;
	/** GRFSTD: 0x1000 shows the style in the gallery, 0x900 hides it until it is used. */
	flags: number;
	priority?: number;
	/** Property lists; a paragraph list starts with the istd. */
	sets: readonly Uint8Array[];
}

/** One style record. */
export function buildStd({ cbBase, sti, type, name, base, next, flags, priority = 0, sets }: StdParts): Uint8Array {
	const head = new Uint8Array(cbBase);
	head.set(u16(sti));
	head.set(u16(STK[type] | (base << 4)), 2);
	head.set(u16(sets.length | (next << 4)), 4);
	head.set(u16(flags), 8);
	if (priority && cbBase >= 18) head.set(u16(priority << 4), 16);
	const text = new Uint8Array(4 + name.length * 2 + (cbBase & 1));
	text.set(u16(name.length));
	for (let i = 0; i < name.length; i++) text.set(u16(name.charCodeAt(i)), 2 + i * 2);
	const std = concatBytes([head, text, ...sets.flatMap((s) => [u16(s.length), s, new Uint8Array(s.length & 1)])]);
	std.set(u16(std.length), 6);
	return std;
}

export interface DocNewStyleOptions extends StyleChange {
	name: string;
	/** Default `paragraph`. A list style has the levels of `list`; Word's own three bring theirs. */
	type?: 'paragraph' | 'character' | 'table' | 'list';
	list?: DocNewListOptions | undefined;
	/** istd of a style of the same type. Default Normal, Default Paragraph Font for a character style, or Table Normal for a table style. */
	basedOn?: number;
	/** istd of the style for the paragraph typed after this one. Default the new style. */
	next?: number;
}

/** Identifiers from here on stand for styles of the user. */
const USER_STYLE = 0xffe;
const DEFAULT_STI = { paragraph: 0, character: 65, table: 105, list: 107 } as const;
/** One more than the highest identifier that Word 16 knows. */
const STI_END = 0x178;
/** The same for Word 2002 and 2003. */
const STI_END_2003 = 156;
/** Look of a style that Word knows but the file does not have: hidden, last in the gallery. */
const LATENT = Uint8Array.of(0x36, 6, 0, 0);

/** The stylesheet with room for a built-in style of a later version of Word ([MS-DOC] Stshif, StshiLsd). */
export function withIdentifier(sheet: Uint8Array, sti: number): Uint8Array {
	const v = new DataView(sheet.buffer, sheet.byteOffset, sheet.byteLength);
	const end = v.getUint16(8, true), size = v.getUint16(0, true);
	if (sti < end || sti >= STI_END) return sheet;
	const latent = size > 20;
	// Word 16 takes a later style in a file of Word 2003, but does not open one whose list of kinds has grown.
	if (latent && (end <= STI_END_2003 || v.getUint16(22, true) !== 4 || size !== 22 + end * 4)) return sheet;
	const added = latent ? Array.from({ length: STI_END - end }, () => LATENT) : [];
	const out = concatBytes([sheet.subarray(0, 2 + size), ...added, sheet.subarray(2 + size)]);
	const o = new DataView(out.buffer);
	o.setUint16(0, size + added.length * 4, true);
	o.setUint16(8, STI_END, true);
	return out;
}

/** Whether two styles have a name in common; further names follow behind commas. */
export function sharesName(a: string, b: string): boolean {
	const [x, y] = [a.toLowerCase(), b.toLowerCase()];
	if (!y.includes(',')) return x === y || (x.includes(',') && `,${x},`.includes(`,${y},`));
	const names = new Set(x.split(','));
	return y.split(',').some((name) => names.has(name));
}

/**
 * A style by name or, behind the first comma, one of its other names; a built-in one also under its name in
 * another language. Word does not open a file with two styles of one name or kind.
 */
function styleNamed(src: EditSource, name: string): number | undefined {
	const { styles } = src.formatting, own = builtInStyle(name);
	return (styles.find((s) => s && sharesName(s.name, name)) ?? styles.find((s) => (
		s && s.sti < USER_STYLE && (own ? s.sti === own.sti && s.type === own.type : builtInStyleName(s.sti)?.toLowerCase() === name.toLowerCase()))))?.istd;
}

/** Append an empty style to the stylesheet. */
function appendStyle(src: EditSource, options: DocNewStyleOptions, own?: BuiltInStyle): { istd: number; outcome: EditOutcome } {
	const { ctx } = src;
	const { styles } = src.formatting;
	const { name, type = 'paragraph' } = options;
	if (typeof name !== 'string' || !/^[^\u0000-\u001f,;\\]{1,253}$/u.test(name) || !Object.hasOwn(DEFAULT_STI, type)) return refuse('invalid-style');
	if (styleNamed(src, name) !== undefined) refuse('style-exists');
	const at = ctx.pair(STSH);
	if (at.lcb < 20) refuse('invalid-style');
	const sheet = withIdentifier(ctx.table.slice(at.fc, at.fc + at.lcb), own?.sti ?? 0);
	const v = new DataView(sheet.buffer);
	const istd = v.getUint16(2, true);
	const cbBase = v.getUint16(4, true);
	if (istd < styles.length || cbBase < 10) refuse('invalid-style');
	if (istd >= 0xffd) refuse('resource-limit');
	const base = options.basedOn ?? styles.find((s) => s?.sti === DEFAULT_STI[type] && s.type === type)?.istd;
	if (base !== undefined && styles[base]?.type !== type) refuse('unknown-style');
	const next = options.next ?? istd;
	if (next !== istd && styles[next]?.type !== 'paragraph') refuse('unknown-style');
	const std = buildStd({
		cbBase, sti: own?.sti ?? 0xffe, type, name, base: own?.basedOn === null ? 0xfff : base ?? 0xfff, next,
		// Styles without a place in the gallery are hidden until they are used.
		flags: type === 'list' ? (own ? 0x800 : 0) : own && own.priority === undefined ? 0x900 : 0x1000, priority: own ? own.priority ?? 99 : 0,
		// The list of a list style is the last one.
		sets: type === 'list' ? [concatBytes([u16(istd), prl16(0x460b, src.formatting.lists.overrides.length)])] : [...(type === 'table' ? [prl16(0x563a, istd)] : []), ...(type === 'character' ? [] : [u16(istd)]), EMPTY],
	});
	v.setUint16(2, istd + 1, true);
	return { istd, outcome: { bytes: writeEdit(src, { tables: new Map([[STSH, concatBytes([sheet, u16(std.length), std])]]) }), text: ctx.text, moves: [] } };
}

/** Add a style. One with the name of a built-in style becomes that style, with its look below what the caller sets. */
export function addStyle(src: EditSource, options: DocNewStyleOptions): { istd: number; outcome: EditOutcome } {
	const own = typeof options.name === 'string' ? builtInStyle(options.name) : undefined;
	if (own && (options.type ?? own.type) !== own.type) refuse('unsupported-style-type');
	const named = (name?: string | null) => (name ? styleNamed(src, name) : undefined);
	const next = options.next ?? (own?.next ? named(own.next) ?? named('Normal') : undefined);
	const basedOn = options.basedOn ?? named(own?.basedOn);
	const added = appendStyle(src, {
		...options, ...(own && { name: own.name, type: own.type }), ...(basedOn !== undefined && { basedOn }), ...(next !== undefined && { next }),
	}, own);
	const { istd } = added;
	const type = own?.type ?? options.type ?? 'paragraph';
	if (type !== 'list' && options.list) refuse('unsupported-style-type');
	if (type === 'list' && (options.character || options.paragraph || options.table)) refuse('unsupported-style-type');
	const steps: ((s: EditSource) => EditOutcome)[] = [own?.stored ? (s) => addStoredStyles(s, [own.name], basedOn, next) : type === 'list' ? (s) => appendStyle(s, { ...options, ...(own && { name: own.name }), type }, own).outcome : () => added.outcome];
	let paragraph = own?.paragraph;
	if (type === 'list') steps.unshift((s) => addList(s, options.list ?? { levels: own?.levels ?? [] }));
	else if (own?.list) {
		const { bullets, step } = own.list;
		const ilfo = src.formatting.lists.overrides.length + 1;
		steps.push((s) => addList(s, { bullets, levels: [{ paragraph: { indentLeftTwips: 360 * (step + 1), firstLineTwips: -360 } }] }));
		paragraph = { ...paragraph, ilfo, ilvl: 0 };
	}
	if (own && type !== 'list' && !own.stored) steps.push((s) => formatStyle(s, istd, { character: own.character, paragraph, table: own.table }));
	if (type !== 'list') steps.push((s) => formatStyle(s, istd, { character: options.character, paragraph: options.paragraph, table: options.table }));
	return { istd, outcome: chain(src, steps) };
}

/** Add the built-in style with a style identifier. */
export function addBuiltInStyle(src: EditSource, sti: number): EditOutcome {
	const own = BUILT_IN_STYLES.find((s) => s.sti === sti) ?? refuse('unknown-style');
	// Entries of indexes and tables of contents are indented by the size of the text for each level.
	const step = (src.formatting.styles.find((s) => s?.sti === 0)?.character.sizePt ?? 10) * 20;
	const paragraph = sti >= 10 && sti <= 18 ? { indentLeftTwips: step * (sti - 9), firstLineTwips: -step } : sti >= 19 && sti <= 27 ? { indentLeftTwips: step * (sti - 19), spaceAfterTwips: null }
		// Added with a note, these take the spacing of Normal.
		: sti === 29 || sti === 43 ? { spaceAfterTwips: null } : undefined;
	return addStyle(src, { name: own.name, ...(paragraph && { paragraph }) }).outcome;
}

/** Add table styles with the property lists that Word has for them, all in one go. */
function addStoredStyles(src: EditSource, names: readonly string[], basedOn?: number, next?: number): EditOutcome {
	const { ctx } = src;
	const at = ctx.pair(STSH);
	const base = basedOn ?? src.formatting.styles.find((s) => s?.sti === DEFAULT_STI.table && s.type === 'table')?.istd ?? 0xfff;
	const own = names.map((name) => builtInStyle(name)!).filter((s) => s.stored && styleNamed(src, s.name) === undefined);
	if (!own.length) return { bytes: src.bytes, text: ctx.text, moves: [] };
	if (at.lcb < 20) refuse('invalid-style');
	const sheet = withIdentifier(ctx.table.slice(at.fc, at.fc + at.lcb), Math.max(...own.map((s) => s.sti)));
	const v = new DataView(sheet.buffer);
	const first = v.getUint16(2, true), cbBase = v.getUint16(4, true);
	if (first < src.formatting.styles.length || cbBase < 10) refuse('invalid-style');
	if (first + own.length > 0xffd) refuse('resource-limit');
	const fonts = new FontEditor(ctx);
	const added = own.flatMap(({ sti, name, priority, hidden, stored }, i) => {
		const istd = first + i;
		const { table, paragraph, character } = stored!;
		const std = buildStd({
			cbBase, sti, type: 'table', name, base, next: next ?? istd, flags: hidden ? 0x800 : 0, priority: priority ?? 99,
			sets: [concatBytes([prl16(0x563a, istd), table]), concatBytes([u16(istd), paragraph]), withFonts(character, (index) => fonts.index(TABLE_STYLE_FONTS[index] ?? refuse('invalid-style')))],
		});
		return [u16(std.length), std];
	});
	v.setUint16(2, first + own.length, true);
	const tables = new Map<number, Uint8Array | null>([[STSH, concatBytes([sheet, ...added])]]);
	const font = fonts.table();
	if (font) tables.set(font[0], font[1]);
	return { bytes: writeEdit(src, { tables }), text: ctx.text, moves: [] };
}

/**
 * Font numbers of a property list changed. Those in the parts of a table style, such as its first row, stay: Word
 * writes and reads them as numbers of its own font list, not of the font table of the file.
 */
function withFonts(grpprl: Uint8Array, map: (index: number) => number): Uint8Array {
	return joinPrls(splitPrls(grpprl).map((p) =>
		(FONT_SPRMS.has(p.opcode) ? { opcode: p.opcode, bytes: prl16(p.opcode, map(p.bytes[2]! | (p.bytes[3]! << 8))) } : p)));
}

/** Add the built-in styles the document does not have yet; `all` takes the table and list styles too. */
export function addBuiltInStyles(src: EditSource, all = false): EditOutcome {
	const names = [...BUILT_IN_STYLES.map((s) => s.name), ...(all ? FURTHER_STYLES.filter((name) => builtInStyle(name)!.type === 'list') : [])];
	const start = all ? [(s: EditSource) => addStoredStyles(s, FURTHER_STYLES)] : [];
	const done = chain(src, [...names.map((name) => (s: EditSource) =>
		(styleNamed(s, name) !== undefined ? { bytes: s.bytes, text: s.ctx.text, moves: [] } : addStyle(s, { name }).outcome)), ...start]);
	return done.bytes === src.bytes ? done : copyFormatTables(src, openEditSource(done.bytes, src.base));
}

/** Set or remove properties of one paragraph, character or table style. */
export function formatStyle(src: EditSource, istd: number, change: StyleChange): EditOutcome {
	const style = src.formatting.styles[istd] ?? refuse('unknown-style');
	const { type } = style;
	if (type === 'list' || (change.paragraph && type === 'character') || (change.table && type !== 'table')) return refuse('unsupported-style-type');
	if ((change.paragraph as DocParagraphFormatChange | undefined)?.styleId !== undefined || change.character?.styleId !== undefined) refuse('invalid-formatting');
	const character = (fonts: FontEditor): CharacterFormatContext => ({ fontIndex: (n) => fonts.index(n), isCharacterStyle: () => false });
	const paragraph: ParagraphFormatContext = {
		isParagraphStyle: () => false,
		listCount: src.formatting.lists.overrides.length,
		style: style.basedOn === undefined ? {} : styleParagraphProps(src, style.basedOn),
	};
	return rewriteStyle(src, istd, type, (kind, old, fonts) => {
		const grpprl = change.table ? editTableStyle(kind, old, change.table, character(fonts), paragraph) : old;
		if (kind === 'character') return change.character ? editGrpprl(grpprl, characterEdits(change.character, character(fonts))) : grpprl;
		return kind === 'paragraph' && change.paragraph ? editGrpprl(grpprl, paragraphEdits(change.paragraph, paragraph)) : grpprl;
	});
}

/** Replace the property lists of one style. */
function rewriteStyle(
	src: EditSource, istd: number, type: keyof typeof KINDS,
	edit: (kind: 'table' | 'paragraph' | 'character', grpprl: Uint8Array, fonts: FontEditor) => Uint8Array,
): EditOutcome {
	const { ctx } = src;
	const at = ctx.pair(STSH);
	const sheet = ctx.table.slice(at.fc, at.fc + at.lcb);
	const v = new DataView(sheet.buffer);
	const head = 2 + v.getUint16(0, true);
	const cbBase = v.getUint16(4, true);
	let pos = head;
	for (let i = 0; i < istd; i++) pos += 2 + v.getUint16(pos, true);
	const cb = v.getUint16(pos, true);
	const std = sheet.slice(pos + 2, pos + 2 + cb);
	const fonts = new FontEditor(ctx);
	const next = rebuild(std, cbBase, istd, type, (kind, old) => edit(kind, old, fonts));
	const bytes = concatBytes([sheet.subarray(0, pos), u16(next.length), next, sheet.subarray(pos + 2 + cb)]);
	const tables = new Map<number, Uint8Array | null>([[STSH, bytes]]);
	const font = fonts.table();
	if (font) tables.set(font[0], font[1]);
	return { bytes: writeEdit(src, { tables }), text: ctx.text, moves: [] };
}

/** Order of the property lists of each type of style. A table style starts with its table properties. */
const KINDS = { paragraph: ['paragraph', 'character'], character: ['character'], table: ['table', 'paragraph', 'character'] } as const;

function rebuild(
	std: Uint8Array, cbBase: number, istd: number, type: keyof typeof KINDS,
	edit: (kind: 'table' | 'paragraph' | 'character', grpprl: Uint8Array) => Uint8Array,
): Uint8Array {
	const v = new DataView(std.buffer, std.byteOffset, std.byteLength);
	let at = cbBase + 2 + v.getUint16(cbBase, true) * 2 + 2;
	if (at & 1) at++;
	const parts: Uint8Array[] = [std.slice(0, at)];
	const count = v.getUint16(4, true) & 0xf;
	const kinds: readonly ('table' | 'paragraph' | 'character')[] = KINDS[type];
	for (let i = 0; i < count; i++) {
		if (at + 2 > std.length) return refuse('invalid-style');
		const cb = v.getUint16(at, true);
		if (at + 2 + cb > std.length) return refuse('invalid-style');
		let upx: Uint8Array = std.slice(at + 2, at + 2 + cb);
		const kind = kinds[i];
		if (kind === 'character' || kind === 'table') upx = edit(kind, upx).slice();
		else if (kind === 'paragraph') upx = concatBytes([u16(istd), edit(kind, upx.subarray(2))]);
		if (upx.length > 0x7fff) return refuse('formatting-too-large');
		parts.push(u16(upx.length), upx, new Uint8Array(upx.length & 1));
		at += 2 + cb + (cb & 1);
	}
	if (kinds.length > count) refuse('invalid-style');
	const out = concatBytes(parts);
	new DataView(out.buffer).setUint16(6, out.length, true); // StdfBase.bchUpe repeats cbStd
	return out;
}
