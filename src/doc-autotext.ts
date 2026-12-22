/**
 * AutoText entries of a template. They are the text of a second document that
 * has a file information block of its own and shares every stream with the
 * template ([MS-DOC] 2.5.2 pnNext, 2.9.194 PlcfGlsy, 2.9.287 SttbfGlsy). With
 * the two blocks swapped it reads and edits like any other document.
 *
 * @module doc-autotext
 */
import { refuse } from './doc-edit-error.js';
import { editableText, formatCharacters } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes } from './doc-edit-prl.js';
import { openEditSource, writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { setText } from './doc-edit-text.js';
import type { DocCharacterFormatChange } from './doc-edit-format-types.js';
import { unwrapDocBytes } from './ole-document-doc-cfb.js';
import { buildClxBytes } from './ole-document-doc-pieces.js';

/** `autoCorrect` is a formatted AutoCorrect replacement, which Word keeps in the same place. */
export type DocAutoTextType = 'autoText' | 'autoCorrect';

export interface DocAutoText {
	readonly name: string;
	readonly type: DocAutoTextType;
	/** Name of the paragraph style Word lists the entry under. */
	readonly style: string | undefined;
	/** Position of the text in the document {@link DocDocument.editAutoText} hands out. */
	readonly cpStart: number;
	readonly cpEnd: number;
	readonly text: string;
}

export interface DocNewAutoTextOptions {
	text: string;
	format?: DocCharacterFormatChange;
}

const NAMES = 9, STARTS = 10, STYLES = 83;
const FLAGS = 10, NEXT = 8;
const TEMPLATE = 1, GLOSSARY = 2;
const PAIRS = 154;

const u16 = (...values: number[]) => values.flatMap((v) => [v & 255, (v >>> 8) & 255]);
const u32 = (...values: number[]) => u16(...values.flatMap((v) => [v & 0xffff, v >>> 16]));
const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** Size of the file information block at `at`, all of its variable parts included. */
export function fibSize(word: DataView, at: number): number {
	if (at + PAIRS > word.byteLength || word.getUint16(at, true) !== 0xa5ec) return refuse('invalid-autotext');
	const pairs = PAIRS + word.getUint16(at + PAIRS - 2, true) * 8;
	if (at + pairs + 2 > word.byteLength) return refuse('invalid-autotext');
	return pairs + 2 + word.getUint16(at + pairs, true) * 2;
}

export const hasAutoText = (src: EditSource): boolean => viewOf(src.ctx.word).getUint16(NEXT, true) !== 0;
export const isTemplate = (src: EditSource): boolean => (src.ctx.word[FLAGS]! & TEMPLATE) !== 0;

/** Swap the blocks of the template and of its entries. Doing it twice gives the first state back. */
export function swapDocuments(bytes: Uint8Array): Uint8Array {
	const container = unwrapDocBytes(bytes) ?? refuse('invalid-document');
	const word = new Uint8Array(container.wordDocBytes);
	const view = viewOf(word);
	const page = view.getUint16(NEXT, true), at = page * 512;
	const size = fibSize(view, 0);
	if (at < size || fibSize(view, at) !== size || at + size > word.length) refuse('invalid-autotext');
	const first = word.slice(0, size);
	word.copyWithin(0, at, at + size);
	word.set(first, at);
	view.setUint16(NEXT, page, true);
	view.setUint16(at + NEXT, 0, true);
	return container.rewrap(word, container.tableBytes);
}

/** Strings of an extended STTB with their extra data. */
function readNames(src: EditSource, index: number): { text: string; extra: Uint8Array }[] {
	const { fc, lcb } = src.ctx.pair(index);
	if (!lcb) return [];
	const b = src.ctx.table.subarray(fc, fc + lcb), v = viewOf(b);
	if (lcb < 6 || v.getUint16(0, true) !== 0xffff) return refuse(`invalid-table-${index}`);
	const count = v.getUint16(2, true), extra = v.getUint16(4, true);
	const out: { text: string; extra: Uint8Array }[] = [];
	for (let i = 0, at = 6; i < count; i++) {
		if (at + 2 > lcb) return refuse(`invalid-table-${index}`);
		const end = at + 2 + v.getUint16(at, true) * 2;
		if (end + extra > lcb) return refuse(`invalid-table-${index}`);
		let text = '';
		for (let c = at + 2; c < end; c += 2) text += String.fromCharCode(v.getUint16(c, true));
		out.push({ text, extra: b.subarray(end, end + extra) });
		at = end + extra;
	}
	return out;
}

function writeNames(names: readonly { text: string; extra: Uint8Array }[], extra: number): Uint8Array {
	return concatBytes([Uint8Array.from(u16(0xffff, names.length, extra)), ...names.flatMap((n) => [
		Uint8Array.from(u16(n.text.length, ...Array.from({ length: n.text.length }, (_, i) => n.text.charCodeAt(i)))), n.extra,
	])]);
}

function readStarts(src: EditSource, count: number): number[] {
	const { fc, lcb } = src.ctx.pair(STARTS);
	if (lcb !== (count + 2) * 4) return refuse(`invalid-table-${STARTS}`);
	const v = viewOf(src.ctx.table);
	const cps = Array.from({ length: count + 2 }, (_, i) => v.getInt32(fc + i * 4, true));
	if (cps[0] !== 0 || cps.some((cp, i) => i > 0 && cp <= cps[i - 1]!) || cps[count]! >= src.ctx.extents.main.length) return refuse(`invalid-table-${STARTS}`);
	return cps;
}

/** The entries, read with their own block in front. */
export function readAutoText(src: EditSource): DocAutoText[] {
	const names = readNames(src, NAMES), styles = readNames(src, STYLES);
	const cps = readStarts(src, names.length);
	return names.map(({ text: name, extra }, i) => {
		const cpStart = cps[i]!, cpEnd = cps[i + 1]! - 1;
		return {
			name, type: extra[0] === 0x0a ? 'autoCorrect' : 'autoText', style: styles[extra[2]! | (extra[3]! << 8)]?.text,
			// Every entry is closed by a paragraph mark that is not part of it.
			cpStart, cpEnd, text: src.ctx.text.slice(cpStart, cpEnd),
		};
	});
}

/** Entries of the template `src`; empty when it has none. */
export const autoTextOf = (src: EditSource): DocAutoText[] => (hasAutoText(src) ? readAutoText(openEditSource(swapDocuments(src.bytes))) : []);

/** Edit the entries of `src` and check that they still read. */
export function editEntries(src: EditSource, edit: (bytes: Uint8Array) => Uint8Array): EditOutcome {
	const own = edit(hasAutoText(src) ? swapDocuments(src.bytes) : createEntries(src));
	readAutoText(openEditSource(own));
	const bytes = swapDocuments(own);
	return { bytes, base: bytes, text: src.ctx.text, moves: [] };
}

interface Item {
	readonly name: string;
	readonly kind: number;
	readonly style: string | undefined;
}

function readItems(src: EditSource): Item[] {
	const styles = readNames(src, STYLES);
	return readNames(src, NAMES).map(({ text, extra }) => ({ name: text, kind: extra[0] ?? 0, style: styles[(extra[2] ?? 255) | ((extra[3] ?? 255) << 8)]?.text }));
}

/** The names, and the styles with the number of entries under each, at most 50 ([MS-DOC] 2.9.291). */
function itemTables(items: readonly Item[]): Map<number, Uint8Array> {
	const styles: { text: string; count: number }[] = [];
	const names = items.map(({ name, kind, style }) => {
		let at = -1;
		if (style !== undefined) {
			at = styles.findIndex((s) => s.text === style && s.count < 50);
			if (at < 0) at = styles.push({ text: style, count: 0 }) - 1;
			styles[at]!.count++;
		}
		return { text: name, extra: Uint8Array.from([kind, 0, ...u16(at)]) };
	});
	return new Map([[NAMES, writeNames(names, 4)], [STYLES, writeNames(styles.map((s) => ({ text: s.text, extra: Uint8Array.of(s.count) })), 1)]]);
}

function checkName(src: EditSource, name: unknown, type: DocAutoTextType, except = -1): string {
	if (typeof name !== 'string' || !name.trim() || name.length > 32 || /[\u0000-\u001f]/u.test(name)) return refuse('invalid-autotext-name');
	if (readAutoText(src).some((e, i) => i !== except && e.type === type && e.name.toLowerCase() === name.toLowerCase())) refuse('duplicate-autotext-name');
	return name;
}

/** Write names and positions along with a text change. */
function change(src: EditSource, at: number, removed: number, text: string, items: readonly Item[], cps: readonly number[]): Uint8Array {
	const none = new Uint8Array(0);
	const lines = text.split('\r').slice(0, -1);
	return writeEdit(src, {
		content: { start: at, end: at + removed, block: { text, runs: [{ length: text.length, grpprl: none }], paragraphs: lines.map((l) => ({ length: l.length + 1, istd: 0, grpprl: none })) } },
		change: { at, removed, inserted: text.length, story: 'main', before: true, dirtyStart: at, dirtyEnd: at, skip: new Set([STARTS]) },
		tables: new Map([...itemTables(items), [STARTS, Uint8Array.from(u32(...cps))]]),
	});
}

export function addEntry(bytes: Uint8Array, name: unknown, options: DocNewAutoTextOptions): Uint8Array {
	const src = openEditSource(bytes);
	const text = `${editableText(options?.text)}\r`;
	const names = readItems(src), cps = readStarts(src, names.length);
	const checked = checkName(src, name, 'autoText');
	const at = cps[names.length]!;
	const next = change(src, at, 0, text, [...names, { name: checked, kind: 0, style: src.formatting.styles[0]?.name ?? 'Normal' }],
		[...cps.slice(0, -1), at + text.length, cps.at(-1)! + text.length]);
	return options.format ? formatCharacters(openEditSource(next), at, at + text.length, options.format).bytes : next;
}

export function removeEntry(bytes: Uint8Array, index: number): Uint8Array {
	const src = openEditSource(bytes);
	const names = readItems(src), cps = readStarts(src, names.length);
	const at = cps[index]!, removed = cps[index + 1]! - at;
	return change(src, at, removed, '', names.filter((_, i) => i !== index), cps.filter((_, i) => i !== index + 1).map((cp) => (cp > at ? cp - removed : cp)));
}

export function renameEntry(bytes: Uint8Array, index: number, name: unknown): Uint8Array {
	const src = openEditSource(bytes);
	const names = readNames(src, NAMES);
	const checked = checkName(src, name, readAutoText(src)[index]!.type, index);
	return writeEdit(src, { tables: new Map([[NAMES, writeNames(names.map((n, i) => (i === index ? { ...n, text: checked } : n)), 4)]]) });
}

export function setEntryText(bytes: Uint8Array, index: number, value: unknown): Uint8Array {
	const src = openEditSource(bytes);
	const entry = readAutoText(src)[index]!;
	return setText(src, entry.cpStart, entry.cpEnd, value).bytes;
}

/** Give a template without entries an empty document for them, and put its block in front. */
function createEntries(src: EditSource): Uint8Array {
	if (!isTemplate(src)) refuse('not-a-template');
	const { ctx } = src;
	const container = unwrapDocBytes(src.bytes) ?? refuse('invalid-document');
	const at = Math.ceil(ctx.word.length / 512) * 512;
	if (at / 512 > 0xffff) refuse('resource-limit');
	const size = fibSize(viewOf(ctx.word), 0);
	const word = concatBytes([ctx.word, new Uint8Array(at - ctx.word.length), ctx.word.subarray(0, size)]);
	const view = viewOf(word);
	word[at + FLAGS]! = (word[at + FLAGS]! & ~TEMPLATE) | GLOSSARY;
	view.setUint16(at + NEXT, 0, true);
	view.setUint16(NEXT, at / 512, true);
	// Word takes both texts for one unless they start at different places (fcMin and fcMac, reserved in [MS-DOC] 2.5.2).
	view.setUint32(at + 24, word.length, true);
	view.setUint32(at + 28, word.length + 1, true);
	// One paragraph mark of text and no other story ([MS-DOC] 2.5.4 FibRgLw97).
	const lengths = at + ctx.fib.cbMacOffset;
	view.setInt32(lengths + 12, 1, true);
	for (let i = 4; i <= 10; i++) view.setInt32(lengths + i * 4, 0, true);
	for (const base of [0, at]) view.setUint32(base + ctx.fib.cbMacOffset, word.length, true);
	const piece = ctx.pieceAt(ctx.extents.main.length - 1) ?? refuse('invalid-document');
	const fc = piece.fc + (ctx.extents.main.length - 1 - piece.cpStart) * (piece.compressed ? 1 : 2);
	const section = Uint8Array.from([...u32(0, 1), 0, 0, 255, 255, 255, 255, 0, 0, 0, 0, 0, 0]);
	const copy = (index: number) => { const p = ctx.pair(index); return ctx.table.subarray(p.fc, p.fc + p.lcb); };
	const own = new Map<number, Uint8Array>([
		[1, copy(1)], [6, section], [STARTS, Uint8Array.from(u32(0, 1))], [15, copy(15)], [31, copy(31)],
		[33, buildClxBytes([{ ...piece, fc, cpStart: 0, cpEnd: 1, prm: 0 }])], ...itemTables([]),
	]);
	const parts: Uint8Array[] = [ctx.table];
	let end = ctx.table.length;
	const pairs = view.getUint16(PAIRS - 2, true);
	for (let i = 0; i < pairs; i++) {
		if (i === 12 || i === 13) continue; // the formatting pages are shared
		const bytes = own.get(i);
		if (bytes && end & 1) { parts.push(new Uint8Array(1)); end++; }
		view.setUint32(at + PAIRS + i * 8, bytes ? end : 0, true);
		view.setUint32(at + PAIRS + i * 8 + 4, bytes?.length ?? 0, true);
		if (!bytes) continue;
		parts.push(bytes);
		end += bytes.length;
	}
	const fresh = openEditSource(swapDocuments(container.rewrap(word, concatBytes(parts))));
	// The mark is still the template's own; write one for the entries.
	const none = new Uint8Array(0);
	return writeEdit(fresh, { content: { start: 0, end: 1, block: { text: '\r', runs: [{ length: 1, grpprl: none }], paragraphs: [{ length: 1, istd: 0, grpprl: none }] } } });
}

/** Mark the file as a template or as an ordinary document. */
export function setTemplate(src: EditSource, value: unknown): EditOutcome {
	if (typeof value !== 'boolean') return refuse('invalid-template');
	if (!value && hasAutoText(src)) refuse('template-has-autotext');
	const container = unwrapDocBytes(src.bytes) ?? refuse('invalid-document');
	const word = new Uint8Array(src.ctx.word);
	word[FLAGS]! = (word[FLAGS]! & ~TEMPLATE) | Number(value);
	const bytes = container.rewrap(word, src.ctx.table);
	return { bytes, base: bytes, text: src.ctx.text, moves: [] };
}
