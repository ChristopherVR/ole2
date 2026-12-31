/**
 * Styles, fonts and author names that nothing in a document refers to, taken
 * out of their tables. Text refers to all three by number, so every entry
 * that stays keeps its number: a style leaves an empty place, as [MS-DOC]
 * 2.9.135 LPStd provides, an author the name `Unknown`, with which Word starts
 * the table, and a font a repetition of the first font. Entries at the end go.
 *
 * @module doc-compact-names
 */
import { refuse } from './doc-edit-error.js';
import { concatBytes, splitPrls } from './doc-edit-prl.js';
import { hasAuthorTable, revisionAuthors } from './doc-edit-revisions.js';
import type { EditBlock, EditSource } from './doc-edit-source.js';

const [STSH, COMMENTS, FONTS, PROPERTIES, OWNERS, AUTHORS, FONT_FILES, SAVED_BY, LISTS] = [1, 4, 15, 31, 36, 51, 61, 71, 73];
/** The first styles have fixed places ([MS-DOC] 2.9.272 cstd). */
const FIXED_STYLES = 15;
/** Properties that name a font. */
export const FONT_SPRMS: ReadonlySet<number> = new Set([0x4a3d, 0x4a4f, 0x4a50, 0x4a51, 0x4a5e, 0x6a09]);
const STYLE_SPRMS = new Set([0x4600, 0x4a30, 0x563a]);
const LIST = 0x460b, TABLE_PROPERTIES = 0x646b;
/** Old records with several styles, or with fonts inside. */
const SEVERAL_STYLES = new Set([0xc601, 0xca31]), SEVERAL_FONTS = new Set([0xc63e, 0xca47]);
/** Where a record keeps the number of an author. */
export const AUTHOR_SPRMS: ReadonlyMap<number, number> = new Map([
	[0x4804, 2], [0x4863, 2], [0xca57, 4], [0xca89, 4], [0xc63f, 4], [0xc66f, 4], [0xd667, 4], [0xd227, 4], [0xd243, 4], [0xca62, 4], [0xc645, 5],
]);

const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const word = (v: number) => Uint8Array.of(v & 255, v >>> 8);
const tableOf = ({ ctx }: EditSource, index: number): Uint8Array => {
	const { fc, lcb } = ctx.pair(index);
	if (fc > ctx.table.length || lcb > ctx.table.length - fc) return refuse(`invalid-table-${index}`);
	return ctx.table.slice(fc, fc + lcb);
};
const xst = (text: string) => concatBytes([text.length, ...Array.from({ length: text.length }, (_, i) => text.charCodeAt(i))].map(word));

/** Numbers in use. */
class Uses {
	readonly styles = new Set<number>();
	readonly fonts = new Set<number>([0]);
	readonly authors = new Set<number>([0]);
	/** Instances of lists. */
	readonly lists = new Set<number>();
	allStyles = false;
	allFonts = false;

	add(grpprl: Uint8Array, data?: Uint8Array): void {
		for (const { opcode, bytes } of splitPrls(grpprl)) {
			const v = viewOf(bytes), value = () => (bytes.length >= 4 ? v.getUint16(2, true) : refuse('opaque-formatting'));
			if (FONT_SPRMS.has(opcode)) this.fonts.add(value());
			else if (STYLE_SPRMS.has(opcode)) this.styles.add(value());
			else if (opcode === LIST) this.lists.add(value());
			else if (SEVERAL_STYLES.has(opcode)) this.allStyles = true;
			else if (SEVERAL_FONTS.has(opcode)) this.allFonts = true;
			else if (opcode === TABLE_PROPERTIES && data) {
				const at = bytes.length >= 6 ? v.getUint32(2, true) : data.length;
				const size = at + 2 <= data.length ? viewOf(data).getUint16(at, true) : data.length;
				if (at + 2 + size > data.length) refuse('opaque-formatting');
				this.add(data.subarray(at + 2, at + 2 + size));
			}
			const author = AUTHOR_SPRMS.get(opcode);
			if (author !== undefined && author + 2 <= bytes.length) this.authors.add(v.getUint16(author, true));
		}
	}
}

/** What styles in use need themselves. */
function addStyles(src: EditSource, uses: Uses): void {
	const { styles, lists } = src.formatting;
	const definition = (ilfo: number) => lists.overrides[ilfo - 1]?.definitionIndex;
	const listed = () => new Set([...uses.lists].map(definition).filter((d) => d !== undefined));
	const done = new Set<number>();
	for (let more = true; more;) {
		more = false;
		for (const style of styles) {
			if (!style || done.has(style.istd)) continue;
			// Text names the list of a list style, not the style.
			const ofList = style.type === 'list' && style.paragraphSprms.some((s) => {
				const at = s.opcode === LIST && s.operand.length >= 2 ? definition(viewOf(s.operand).getUint16(0, true)) : undefined;
				return at !== undefined && listed().has(at);
			});
			if (!uses.allStyles && style.istd >= FIXED_STYLES && !uses.styles.has(style.istd) && !ofList) continue;
			done.add(style.istd);
			more = true;
			for (const other of [style.istd, style.basedOn, style.next, style.link]) if (other !== undefined) uses.styles.add(other);
			for (const s of [...style.paragraphSprms, ...style.characterSprms]) {
				const value = s.operand.length >= 2 ? viewOf(s.operand).getUint16(0, true) : 0;
				if (FONT_SPRMS.has(s.opcode)) uses.fonts.add(value);
				else if (s.opcode === LIST) uses.lists.add(value);
				else if (SEVERAL_FONTS.has(s.opcode)) uses.allFonts = true;
			}
		}
	}
	for (const font of defaultFonts(src)) uses.fonts.add(font);
}

/** Stshi: the fonts of text that names none. */
function defaultFonts(src: EditSource): number[] {
	const sheet = tableOf(src, STSH), v = viewOf(sheet), size = sheet.length >= 20 ? v.getUint16(0, true) : refuse('invalid-style');
	return [14, 16, 18, 20].filter((at) => at + 2 <= 2 + size).map((at) => v.getUint16(at, true));
}

function addTables(src: EditSource, uses: Uses): void {
	const { lists } = src.formatting;
	const levels = [...lists.definitions.flatMap((d) => d.levels), ...lists.overrides.flatMap((o) => o.levels.flatMap((l) => l.definition ?? []))];
	for (const { character } of levels) for (const id of Object.values(character.fontIds ?? {})) uses.fonts.add(id);
	// LSTF.rgistdPara: the styles linked to the levels of a list.
	const table = tableOf(src, LISTS), v = viewOf(table);
	for (let at = 2; at + 28 <= table.length; at += 28) for (let k = 0; k < 9; k++) uses.styles.add(v.getUint16(at + 8 + k * 2, true));
	const dop = tableOf(src, PROPERTIES);
	// Dop2000.istdClickParaType and Dop2002.istdTableDflt.
	for (const at of [502, 550]) if (at + 2 <= dop.length) uses.styles.add(viewOf(dop).getUint16(at, true));
	const files = tableOf(src, FONT_FILES);
	for (let at = 10; at + 12 <= files.length; at += 12) uses.fonts.add(viewOf(files).getUint16(at + 4, true));
}

/** Section formatting names the author of a tracked change of it. */
function addSections(src: EditSource, uses: Uses): void {
	const sections = tableOf(src, 6), v = viewOf(sections), count = (sections.length - 4) / 16;
	for (let i = 0; i < count; i++) {
		const at = v.getUint32((count + 1) * 4 + i * 12 + 2, true);
		if (at === 0xffffffff) continue;
		if (at + 2 > src.ctx.word.length) refuse('invalid-section');
		uses.add(src.ctx.word.subarray(at + 2, at + 2 + viewOf(src.ctx.word).getUint16(at, true)));
	}
}

function dropStyles(src: EditSource, uses: Uses): Uint8Array {
	const sheet = tableOf(src, STSH), v = viewOf(sheet);
	const start = 2 + v.getUint16(0, true), count = v.getUint16(2, true);
	const records: Uint8Array[] = [];
	for (let i = 0, at = start; i < count; i++) {
		if (at + 2 > sheet.length) return refuse('invalid-style');
		const end = at + 2 + v.getUint16(at, true);
		if (end > sheet.length) return refuse('invalid-style');
		records.push(i < FIXED_STYLES || uses.styles.has(i) ? sheet.subarray(at, end) : new Uint8Array(2));
		at = end;
	}
	while (records.length > FIXED_STYLES && records.at(-1)!.length === 2) records.pop();
	v.setUint16(2, records.length, true);
	return concatBytes([sheet.subarray(0, start), ...records]);
}

function dropFonts(src: EditSource, uses: Uses): Uint8Array | undefined {
	const table = tableOf(src, FONTS);
	if (uses.allFonts || !table.length) return undefined;
	const v = viewOf(table), count = table.length >= 4 ? v.getUint16(0, true) : refuse('unreadable-font-table');
	const fonts: Uint8Array[] = [];
	for (let i = 0, at = 4; i < count; i++) {
		const end = at + 1 + (table[at] ?? 0);
		if (end > table.length) return refuse('unreadable-font-table');
		fonts.push(uses.fonts.has(i) ? table.subarray(at, end) : fonts[0]!);
		at = end;
	}
	while (fonts.length > 1 && !uses.fonts.has(fonts.length - 1)) fonts.pop();
	v.setUint16(0, fonts.length, true);
	return concatBytes([table.subarray(0, 4), ...fonts]);
}

function dropAuthors(src: EditSource, uses: Uses): Uint8Array | undefined {
	if (!hasAuthorTable(src)) return undefined;
	const names = revisionAuthors(src);
	if (viewOf(tableOf(src, AUTHORS)).getUint16(2, true) !== names.length || !names.length) return refuse(`invalid-table-${AUTHORS}`);
	const kept = names.map((name, i) => (uses.authors.has(i) ? name : 'Unknown'));
	while (kept.length > 1 && !uses.authors.has(kept.length - 1)) kept.pop();
	return concatBytes([word(0xffff), word(kept.length), word(0), ...kept.map(xst)]);
}

/** Names of people who wrote comments; only the comments refer to them. */
function dropOwners(src: EditSource): Uint8Array | undefined {
	const owners = tableOf(src, OWNERS), comments = tableOf(src, COMMENTS);
	if (!owners.length) return undefined;
	const names: Uint8Array[] = [];
	for (let at = 0; at < owners.length;) {
		const end = at + 2 + (at + 2 <= owners.length ? viewOf(owners).getUint16(at, true) * 2 : owners.length);
		if (end > owners.length) return refuse(`invalid-table-${OWNERS}`);
		names.push(owners.subarray(at, end));
		at = end;
	}
	const count = comments.length ? (comments.length - 4) / 34 : 0;
	if (!Number.isInteger(count)) return refuse(`invalid-table-${COMMENTS}`);
	const used = new Set(Array.from({ length: count }, (_, i) => viewOf(comments).getUint16((count + 1) * 4 + i * 30 + 20, true)));
	while (names.length && !used.has(names.length - 1)) names.pop();
	return concatBytes(names.map((name, i) => (used.has(i) ? name : xst('Unknown'))));
}

/** New contents of the tables of styles, fonts and names, for each document of the file. */
export function unusedNames(sources: readonly { readonly src: EditSource; readonly block: EditBlock }[]): ReadonlyMap<number, Uint8Array>[] {
	const uses = new Uses();
	for (const { src, block } of sources) {
		for (const run of block.runs) uses.add(run.grpprl);
		for (const p of block.paragraphs) {
			uses.styles.add(p.expanded?.istd ?? p.istd);
			uses.add(p.expanded?.grpprl ?? p.grpprl, src.ctx.data);
		}
		addSections(src, uses);
		addTables(src, uses);
	}
	for (const { src } of sources) addStyles(src, uses);
	return sources.map(({ src }) => {
		const out = new Map<number, Uint8Array>([[STSH, dropStyles(src, uses)], [SAVED_BY, new Uint8Array(0)]]);
		for (const [index, table] of [[FONTS, dropFonts(src, uses)], [AUTHORS, dropAuthors(src, uses)], [OWNERS, dropOwners(src)]] as const) {
			if (table) out.set(index, table);
		}
		return out;
	});
}
