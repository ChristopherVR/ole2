/**
 * Change the formatting stored in a style: the STD record of the stylesheet
 * is rebuilt, every other record is copied ([MS-DOC] 2.9.258, 2.9.271).
 *
 * @module doc-edit-styles
 */
import { BUILT_IN_STYLES, builtInStyle } from './doc-builtin-styles.js';
import type { BuiltInStyle } from './doc-builtin-styles.js';
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits, paragraphEdits } from './doc-edit-format.js';
import type { CharacterFormatContext, ParagraphFormatContext } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import { addList, copyFormatTables } from './doc-edit-lists.js';
import { styleParagraphProps } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { editTableStyle } from './doc-edit-table-styles.js';
import type { DocTableStyleChange } from './doc-edit-table-styles.js';
import { chain } from './doc-edit-text.js';
import { concatBytes, editGrpprl, prl16 } from './doc-edit-prl.js';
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
	/** Default `paragraph`. */
	type?: 'paragraph' | 'character' | 'table';
	/** istd of a style of the same type. Default Normal, Default Paragraph Font for a character style, or Table Normal for a table style. */
	basedOn?: number;
	/** istd of the style for the paragraph typed after this one. Default the new style. */
	next?: number;
}

const DEFAULT_STI = { paragraph: 0, character: 65, table: 105 } as const;

/** Append an empty style to the stylesheet. */
function appendStyle(src: EditSource, options: DocNewStyleOptions, own?: BuiltInStyle): { istd: number; outcome: EditOutcome } {
	const { ctx } = src;
	const { styles } = src.formatting;
	const { name, type = 'paragraph' } = options;
	if (typeof name !== 'string' || !/^[^\u0000-\u001f,;\\]{1,253}$/u.test(name) || !Object.hasOwn(DEFAULT_STI, type)) return refuse('invalid-style');
	if (styles.some((s) => s?.name.toLowerCase() === name.toLowerCase())) refuse('style-exists');
	const at = ctx.pair(STSH);
	const sheet = ctx.table.slice(at.fc, at.fc + at.lcb);
	if (sheet.length < 20) refuse('invalid-style');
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
		flags: own && own.priority === undefined ? 0x900 : 0x1000, priority: own ? own.priority ?? 99 : 0,
		sets: [...(type === 'table' ? [prl16(0x563a, istd)] : []), ...(type === 'character' ? [] : [u16(istd)]), EMPTY],
	});
	v.setUint16(2, istd + 1, true);
	return { istd, outcome: { bytes: writeEdit(src, { tables: new Map([[STSH, concatBytes([sheet, u16(std.length), std])]]) }), text: ctx.text, moves: [] } };
}

/** Add a style. One with the name of a built-in style becomes that style, with its look below what the caller sets. */
export function addStyle(src: EditSource, options: DocNewStyleOptions): { istd: number; outcome: EditOutcome } {
	const { styles } = src.formatting;
	const own = typeof options.name === 'string' ? builtInStyle(options.name) : undefined;
	if (own && (options.type ?? own.type) !== own.type) refuse('unsupported-style-type');
	const named = (name?: string | null) => (name ? styles.find((s) => s?.name.toLowerCase() === name.toLowerCase())?.istd : undefined);
	const next = options.next ?? (own?.next ? named(own.next) ?? named('Normal') : undefined);
	const basedOn = options.basedOn ?? named(own?.basedOn);
	const added = appendStyle(src, {
		...options, ...(own && { name: own.name, type: own.type }), ...(basedOn !== undefined && { basedOn }), ...(next !== undefined && { next }),
	}, own);
	const { istd } = added;
	const steps: ((s: EditSource) => EditOutcome)[] = [() => added.outcome];
	let paragraph = own?.paragraph;
	if (own?.list) {
		const { bullets, step } = own.list;
		const ilfo = src.formatting.lists.overrides.length + 1;
		steps.push((s) => addList(s, { bullets, levels: [{ paragraph: { indentLeftTwips: 360 * (step + 1), firstLineTwips: -360 } }] }));
		paragraph = { ...paragraph, ilfo, ilvl: 0 };
	}
	if (own) steps.push((s) => formatStyle(s, istd, { character: own.character, paragraph, table: own.table }));
	steps.push((s) => formatStyle(s, istd, { character: options.character, paragraph: options.paragraph, table: options.table }));
	return { istd, outcome: chain(src, steps) };
}

/** Add the built-in style with a style identifier. */
export function addBuiltInStyle(src: EditSource, sti: number): EditOutcome {
	const own = BUILT_IN_STYLES.find((s) => s.sti === sti) ?? refuse('unknown-style');
	return addStyle(src, { name: own.name }).outcome;
}

/** Add the built-in styles the document does not have yet. */
export function addBuiltInStyles(src: EditSource): EditOutcome {
	const done = chain(src, BUILT_IN_STYLES.map(({ name }) => (s: EditSource) =>
		(s.formatting.styles.some((x) => x?.name.toLowerCase() === name.toLowerCase()) ? { bytes: s.bytes, text: s.ctx.text, moves: [] } : addStyle(s, { name }).outcome)));
	return done.bytes === src.bytes ? done : copyFormatTables(src, openEditSource(done.bytes, src.base));
}

/** Set or remove properties of one paragraph, character or table style. */
export function formatStyle(src: EditSource, istd: number, change: StyleChange): EditOutcome {
	const { ctx } = src;
	const style = src.formatting.styles[istd] ?? refuse('unknown-style');
	const { type } = style;
	if (type === 'list' || (change.paragraph && type === 'character') || (change.table && type !== 'table')) return refuse('unsupported-style-type');
	if ((change.paragraph as DocParagraphFormatChange | undefined)?.styleId !== undefined || change.character?.styleId !== undefined) refuse('invalid-formatting');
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
	const character: CharacterFormatContext = { fontIndex: (n) => fonts.index(n), isCharacterStyle: () => false };
	const paragraph: ParagraphFormatContext = {
		isParagraphStyle: () => false,
		listCount: src.formatting.lists.overrides.length,
		style: style.basedOn === undefined ? {} : styleParagraphProps(src, style.basedOn),
	};
	const next = rebuild(std, cbBase, istd, type, (kind, old) => {
		const grpprl = change.table ? editTableStyle(kind, old, change.table, character, paragraph) : old;
		if (kind === 'character') return change.character ? editGrpprl(grpprl, characterEdits(change.character, character)) : grpprl;
		return kind === 'paragraph' && change.paragraph ? editGrpprl(grpprl, paragraphEdits(change.paragraph, paragraph)) : grpprl;
	});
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
