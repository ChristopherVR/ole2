/**
 * Styles, fonts, lists and author names of another document, added to the
 * tables of this one for text that comes from there. As in Word, a style that
 * this document has keeps its look; one that it lacks comes along and keeps
 * the look it had, although the style under it can be another here.
 *
 * @module doc-import-formats
 */
import { AUTHOR_SPRMS, FONT_SPRMS } from './doc-compact-names.js';
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { readRaw, writeRaw } from './doc-edit-lists.js';
import type { RawLists } from './doc-edit-lists.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, joinPrls, prl, prl16, splitPrls } from './doc-edit-prl.js';
import type { RawPrl } from './doc-edit-prl.js';
import { addAuthors, revisionAuthors } from './doc-edit-revisions.js';
import type { EditSource } from './doc-edit-source.js';
import { sharesName, withIdentifier } from './doc-edit-styles.js';
import { skip } from './doc-field-format.js';

const STSH = 1, FONTS = 15, AUTHORS = 51;
/** Styles with these numbers have fixed places ([MS-DOC] 2.9.272). */
const FIXED_STYLES = 15;
const [LIST, LEVEL, PICTURE_BULLET, PICTURE_BULLET_FLAGS, TABS, LONG_TABS] = [0x460b, 0x260a, 0x6887, 0x4888, 0xc60d, 0xc615];
/** Properties that name a style: of the paragraph before a tracked change, of characters and of a table. */
const STYLE_SPRMS: ReadonlySet<number> = new Set([0x4600, 0x4a30, 0x563a]);
/** Times of saving, by numbers of a table that stays behind. */
const SESSIONS: ReadonlySet<number> = new Set([0x6467, 0x6815, 0x6816, 0x6817, 0x7479]);
/** Old records with several styles or fonts, and numbers of an old numbering. */
const OLD: ReadonlySet<number> = new Set([0xc601, 0xca31, 0xc63e, 0xca47, 0xc645]);
/** Where long formatting is stored; what is there has been read already. */
const STORED: ReadonlySet<number> = new Set([0x646b, 0x6645, 0x6646]);

const LANGUAGES: ReadonlySet<number> = new Set([0x485f, 0x4871, 0x486d, 0x486e, 0x4873, 0x4874]);

const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const u16 = (v: number) => Uint8Array.of(v & 255, v >>> 8);
const same = (a: Uint8Array, b: Uint8Array) => a.length === b.length && a.every((v, i) => v === b[i]);
const tableOf = ({ ctx }: EditSource, index: number): Uint8Array => {
	const { fc, lcb } = ctx.pair(index);
	return ctx.table.slice(fc, fc + lcb);
};

/** Properties in force, by operation code; tab stops are gathered by their place. */
interface Look {
	readonly prls: Map<number, Uint8Array>;
	readonly tabs: Map<number, number>;
}

/** Records of the stylesheet; an empty one is a free place. */
interface Sheet {
	readonly head: Uint8Array;
	readonly cbBase: number;
	readonly records: Uint8Array[];
}

interface Std {
	readonly head: Uint8Array;
	/** The name with its length and closing zero. */
	readonly name: Uint8Array;
	readonly sets: readonly Uint8Array[];
}

function readSheet(src: EditSource): Sheet {
	const sheet = tableOf(src, STSH);
	if (sheet.length < 20) return refuse('invalid-style');
	const v = viewOf(sheet), size = 2 + v.getUint16(0, true), records: Uint8Array[] = [];
	for (let i = 0, at = size; i < v.getUint16(2, true); i++) {
		const end = at + 2 + (at + 2 <= sheet.length ? v.getUint16(at, true) : sheet.length);
		if (end > sheet.length) return refuse('invalid-style');
		records.push(sheet.subarray(at + 2, end));
		at = end;
	}
	return { head: sheet.slice(0, size), cbBase: v.getUint16(4, true), records };
}

function readStd({ records, cbBase }: Sheet, istd: number): Std {
	const std = records[istd]?.length ? records[istd]! : refuse('unknown-style');
	const v = viewOf(std);
	if (cbBase < 10 || cbBase + 2 > std.length) return refuse('invalid-style');
	let at = cbBase + 2 + v.getUint16(cbBase, true) * 2 + 2;
	const name = std.slice(cbBase, at);
	const sets: Uint8Array[] = [];
	for (let i = v.getUint16(4, true) & 0xf; i > 0; i--) {
		at += at & 1;
		const end = at + 2 + (at + 2 <= std.length ? v.getUint16(at, true) : std.length);
		if (end > std.length) return refuse('invalid-style');
		sets.push(std.slice(at + 2, end));
		at = end;
	}
	return { head: std.slice(0, cbBase), name, sets };
}

function writeStd({ head, name, sets }: Std, cbBase: number): Uint8Array {
	const base = new Uint8Array(cbBase);
	base.set(head.subarray(0, cbBase));
	const std = concatBytes([base, name, new Uint8Array((base.length + name.length) & 1), ...sets.flatMap((s) => [u16(s.length), s, new Uint8Array(s.length & 1)])]);
	if (std.length > 0xffff || sets.some((s) => s.length > 0x7fff)) return refuse('formatting-too-large');
	std.set(u16(std.length), 6);
	return std;
}

const sheetBytes = ({ head, records }: Sheet): Uint8Array => {
	const out = concatBytes([head, ...records.flatMap((r) => [u16(r.length), r])]);
	out.set(u16(records.length), 2);
	return out;
};

/** Value of a property that no style sets, or undefined for one this package does not know. */
function initial(opcode: number, fonts: ReadonlyMap<number, number>): Uint8Array | undefined {
	if (fonts.has(opcode)) return u16(fonts.get(opcode)!);
	switch (opcode) {
		case 0x4a43: case 0x4a61: return u16(20);
		case 0x6412: return Uint8Array.of(240, 0, 1, 0);
		case 0x6870: case 0x6877: return Uint8Array.of(0, 0, 0, 255);
		case 0x486d: case 0x486e: case 0x4873: case 0x4874: case 0x485f: case 0x4871: return u16(0x400);
		case 0x2431: case 0x2433: case 0x2434: case 0x2435: case 0x2436: case 0x2437: case 0x2438: case 0x2859: return Uint8Array.of(1);
		case 0x2640: return Uint8Array.of(9);
		case 0xc64d: case 0xca71: return Uint8Array.of(10, 0, 0, 0, 255, 0, 0, 0, 255, 0, 0);
		case 0xc64e: case 0xc64f: case 0xc650: case 0xc651: case 0xc652: case 0xc653: case 0xca72: return Uint8Array.of(8, 0, 0, 0, 255, 0, 0, 0, 0);
		default: {
			const size = [1, 1, 2, 4, 2, 2, undefined, 3][opcode >>> 13];
			return size === undefined ? undefined : new Uint8Array(size);
		}
	}
}

/** Tab stops of a list of properties: places that are cleared and set. */
function applyTabs(tabs: Map<number, number>, { opcode, bytes }: RawPrl): void {
	const v = viewOf(bytes), cleared = bytes[3] ?? 0, extra = opcode === LONG_TABS ? 4 : 2;
	const added = 4 + cleared * extra, count = bytes[added] ?? 0;
	if (added + 1 + count * 3 > bytes.length) return refuse('opaque-formatting');
	for (let i = 0; i < cleared; i++) tabs.delete(v.getInt16(4 + i * 2, true));
	for (let i = 0; i < count; i++) tabs.set(v.getInt16(added + 1 + i * 2, true), bytes[added + 1 + count * 2 + i]!);
}

function changedTabs(from: Look['tabs'], to: Look['tabs']): Uint8Array[] {
	const word = (list: readonly number[]) => list.flatMap((x) => [x & 255, (x >> 8) & 255]);
	const gone = [...from.keys()].filter((x) => !to.has(x)).sort((a, b) => a - b), set = [...to].filter(([at, kind]) => from.get(at) !== kind).sort((a, b) => a[0] - b[0]);
	if (!gone.length && !set.length) return [];
	const operand = [gone.length, ...word(gone), set.length, ...word(set.map((x) => x[0])), ...set.map((x) => x[1])];
	return operand.length > 254 ? refuse('formatting-too-large') : [Uint8Array.of(TABS & 255, TABS >>> 8, operand.length, ...operand)];
}

function overlay(look: Look, grpprl: Uint8Array): void {
	for (const p of splitPrls(grpprl)) {
		if (p.opcode === TABS || p.opcode === LONG_TABS) { applyTabs(look.tabs, p); continue; }
		const switched = SWITCHES.has(p.opcode) && p.bytes[2]! >= 0x80;
		const value = switched ? prl(p.opcode, (look.prls.get(p.opcode)?.[2] ?? 0) ^ (p.bytes[2]! & 1)) : p.bytes;
		look.prls.delete(p.opcode);
		look.prls.set(p.opcode, value);
	}
}

/** What must be added to `from` to look like `to`, without `leave`. */
function difference(from: Look, to: Look, fonts: ReadonlyMap<number, number>, leave: ReadonlySet<number> = new Set()): Uint8Array {
	const out: Uint8Array[] = [];
	const put = (opcode: number, wanted: Uint8Array | undefined, present: Uint8Array | undefined) => {
		if (leave.has(opcode)) return;
		const value = wanted ?? concatBytes([u16(opcode), initial(opcode, fonts) ?? refuse('unsupported-formatting')]);
		const now = present ?? concatBytes([u16(opcode), initial(opcode, fonts) ?? value.subarray(2, 2)]);
		if (!same(value, now)) out.push(SWITCHES.has(opcode) ? prl(opcode, 0x81) : value);
	};
	for (const [opcode, value] of to.prls) put(opcode, value, from.prls.get(opcode));
	for (const [opcode, value] of from.prls) if (!to.prls.has(opcode)) put(opcode, undefined, value);
	if (!leave.has(TABS)) out.push(...changedTabs(from.tabs, to.tabs));
	return concatBytes(out);
}

const EMPTY: Look = { prls: new Map(), tabs: new Map() };
/** Bold, italic and the like: 0x81 stands for the opposite of the style under it. */
const SWITCHES: ReadonlySet<number> = new Set([0x0835, 0x0836, 0x0837, 0x0838, 0x0839, 0x083a, 0x083b, 0x083c, 0x0854, 0x0858, 0x085c, 0x085d]);
const NUMBERS: ReadonlySet<number> = new Set([LIST, LEVEL]);
const valueOf = (bytes: Uint8Array | undefined): number => (bytes && bytes.length >= 4 ? viewOf(bytes).getUint16(2, true) : 0);

/** Paragraph formatting of the list level that a list of properties chooses. */
function levelOf({ lists, instances }: RawLists, grpprl: Uint8Array): Uint8Array {
	const set = splitPrls(grpprl), last = (opcode: number) => set.filter((p) => p.opcode === opcode).at(-1)?.bytes;
	const instance = instances[valueOf(last(LIST)) - 1], level = last(LEVEL)?.[2] ?? 0;
	if (!instance) return new Uint8Array(0);
	const lvl = instance.overrides.find((o) => (o.head[4]! & 15) === level)?.level ?? lists.find((l) => same(l.head.subarray(0, 4), instance.head.subarray(0, 4)))?.levels[level];
	return lvl ? lvl.slice(28, 28 + lvl[25]!) : new Uint8Array(0);
}

type Kind = 'paragraph' | 'character';

/** Numbers of the other document, and what they become here. */
export class FormatImport {
	readonly #src: EditSource;
	readonly #other: EditSource;
	readonly #fonts: FontEditor;
	readonly #own: Sheet;
	readonly #theirs: Sheet;
	/** Styles by their number there. */
	readonly #styles = new Map<number, number>();
	readonly #existing = new Set<number>();
	readonly #lists: RawLists;
	readonly #otherLists: RawLists;
	readonly #listMap = new Map<number, number>();
	#listsChanged = false;
	#stylesChanged = false;
	readonly #authors: string[];
	readonly #defaults: ReadonlyMap<number, number>;
	readonly #looks = new Map<string, Look>();

	constructor(src: EditSource, other: EditSource) {
		this.#src = src;
		this.#other = other;
		this.#fonts = new FontEditor(src.ctx);
		this.#own = readSheet(src);
		this.#theirs = readSheet(other);
		this.#lists = readRaw(src);
		this.#otherLists = readRaw(other);
		this.#authors = revisionAuthors(src);
		const { ascii, eastAsia, hAnsi, cs } = other.formatting.defaultFonts;
		const font = (name: string | undefined) => (name === undefined ? 0 : this.#fonts.index(name));
		this.#defaults = new Map([[0x4a4f, font(ascii)], [0x4a50, font(eastAsia)], [0x4a51, font(hAnsi)], [0x4a5e, font(cs)]]);
	}

	/** Number of a font here. */
	font(index: number): number {
		const font = this.#other.formatting.fonts[index];
		if (!font?.name) return 0;
		const table = tableOf(this.#other, FONTS);
		let at = 4;
		for (let i = 0; i < index; i++) at += 1 + table[at]!;
		return this.#fonts.index(font.name, table.slice(at, at + 1 + table[at]!));
	}

	author(index: number): number {
		const name = revisionAuthors(this.#other)[index] ?? 'Unknown';
		if (!this.#authors.length) this.#authors.push('Unknown');
		const known = this.#authors.indexOf(name);
		return known >= 0 ? known : this.#authors.push(name) - 1;
	}

	/** Number of a style here; it is added when this document has none of that name. */
	style(istd: number): number {
		const known = this.#styles.get(istd);
		if (known !== undefined) return known;
		const style = this.#other.formatting.styles[istd];
		if (!style) return 0;
		const { styles } = this.#src.formatting;
		const own = (style.builtIn ? styles.find((s) => s?.sti === style.sti) : undefined) ?? styles.find((s) => s && sharesName(s.name, style.name));
		if (own) {
			if (own.type !== style.type) return skip('style-of-another-type');
			this.#styles.set(istd, own.istd);
			this.#existing.add(istd);
			return own.istd;
		}
		const fixed = istd < FIXED_STYLES && style.builtIn && this.#own.records[istd]?.length === 0;
		const to = fixed ? istd : this.#own.records.push(new Uint8Array(0)) - 1;
		if (to >= 0xffd) refuse('resource-limit');
		this.#styles.set(istd, to);
		this.#stylesChanged = true;
		const std = readStd(this.#theirs, istd), head = std.head.slice(), v = viewOf(head);
		const base = v.getUint16(2, true) >>> 4, next = v.getUint16(4, true) >>> 4;
		const newBase = base === 0xfff ? base : this.style(base);
		const other = (at: number) => { const s = this.#other.formatting.styles[at]; return s ? this.style(at) : 0; };
		v.setUint16(2, (v.getUint16(2, true) & 15) | (newBase << 4), true);
		const sets = style.type === 'paragraph' ? [concatBytes([u16(to), this.#styleDifference(istd, base, 'paragraph')]), this.#styleDifference(istd, base, 'character')]
			: style.type === 'character' ? [this.map(std.sets[0] ?? new Uint8Array(0))]
				: style.type === 'table' ? [this.map(std.sets[0] ?? new Uint8Array(0)), concatBytes([u16(to), this.map((std.sets[1] ?? new Uint8Array(2)).subarray(2))]), this.map(std.sets[2] ?? new Uint8Array(0))]
					: [concatBytes([u16(to), this.map((std.sets[0] ?? new Uint8Array(2)).subarray(2))])];
		v.setUint16(4, sets.length | ((next === 0xfff ? next : next === istd ? to : other(next)) << 4), true);
		if (head.length >= 12) {
			const link = v.getUint16(10, true);
			v.setUint16(10, (link & 0xf000) | (link & 0xfff ? other(link & 0xfff) : 0), true);
		}
		this.#own.records[to] = writeStd({ head, name: std.name, sets }, this.#own.cbBase);
		return to;
	}

	#styleDifference(istd: number, base: number, kind: Kind): Uint8Array {
		const from = base === 0xfff ? EMPTY : this.#here(base, kind), to = this.#there(istd, kind);
		const out = difference(from, to, this.#defaults, NUMBERS);
		if (kind === 'character') return out;
		const [list, level] = [valueOf(to.prls.get(LIST)), to.prls.get(LEVEL)?.[2] ?? 0];
		// The list of a style that has come along itself is in the numbers of the other document.
		const inherited = !this.#existing.has(base) && valueOf(from.prls.get(LIST)) === list && (from.prls.get(LEVEL)?.[2] ?? 0) === level;
		return inherited || (!list && !from.prls.has(LIST)) ? out : concatBytes([prl(LEVEL, level), prl16(LIST, this.list(list)), out]);
	}

	/** Look of one of their styles there, in numbers of this document, but for the lists. */
	#there(istd: number, kind: Kind): Look {
		return this.#look(`there ${istd} ${kind}`, this.#theirs, istd, kind, (grpprl) => this.map(grpprl, undefined, true));
	}

	/** Look of one of their styles here: that of a style of this document, or of one that came along. */
	#here(istd: number, kind: Kind): Look {
		const own = this.style(istd);
		return this.#existing.has(istd) ? this.#look(`here ${own} ${kind}`, this.#own, own, kind, (grpprl) => grpprl) : this.#there(istd, kind);
	}

	#look(key: string, sheet: Sheet, istd: number, kind: Kind, map: (grpprl: Uint8Array) => Uint8Array, level?: (grpprl: Uint8Array) => Uint8Array): Look {
		const known = this.#looks.get(key);
		if (known) return known;
		const chain: number[] = [];
		for (let at = istd; at !== 0xfff && !chain.includes(at) && sheet.records[at]?.length; at = viewOf(sheet.records[at]!).getUint16(2, true) >>> 4) chain.unshift(at);
		const look: Look = { prls: new Map(), tabs: new Map() };
		for (const at of chain) {
			const { sets } = readStd(sheet, at), set = kind === 'character' ? sets[1] : sets[0]?.subarray(2);
			if (set && level) overlay(look, level(set));
			if (set) overlay(look, map(set));
		}
		this.#looks.set(key, look);
		return look;
	}

	/**
	 * What a paragraph of a list needs beside its style to keep the look it had; Word does this for lists only. The
	 * list can also come from the style. When the style has no numbers here, the text keeps its place without them.
	 */
	listLook(istd: number, own: Uint8Array): Uint8Array {
		this.style(istd);
		if (!this.#existing.has(istd)) return new Uint8Array(0);
		const there = this.#look(`listed there ${istd}`, this.#theirs, istd, 'paragraph', (grpprl) => this.map(grpprl, undefined, true), (set) => this.map(levelOf(this.#otherLists, set)));
		const to = this.style(istd), here = this.#look(`listed here ${to}`, this.#own, to, 'paragraph', (grpprl) => grpprl, (set) => levelOf(this.#lists, set));
		const number = (look: Look) => valueOf(look.prls.get(LIST));
		const direct = splitPrls(own).filter((p) => p.opcode === LIST).at(-1);
		if (direct ? !valueOf(direct.bytes) : !number(there)) return new Uint8Array(0);
		const dressed = ({ prls, tabs }: Look): Look => {
			const look = { prls: new Map(prls), tabs: new Map(tabs) };
			if (direct) overlay(look, this.map(levelOf(this.#otherLists, own)));
			overlay(look, this.map(own, undefined, true));
			return look;
		};
		const level = direct || number(here) ? 0 : there.prls.get(LEVEL)?.[2] ?? 0;
		return concatBytes([...(level ? [prl(LEVEL, level), prl16(LIST, 0)] : []), difference(dressed(here), dressed(there), this.#defaults, NUMBERS)]);
	}

	/** Character formatting that gives text in the paragraph style `to` of this document the look that `grpprl` has in `from`. */
	characterLook(from: number, grpprl: Uint8Array, to: number): Uint8Array {
		const look = (istd: number) => this.#look(`new ${istd} character`, this.#own, istd, 'character', (own) => own);
		if (from === to) return grpprl;
		const wanted = { prls: new Map(look(from).prls), tabs: new Map<number, number>() };
		overlay(wanted, grpprl);
		return difference(look(to), wanted, this.#defaults);
	}

	/** One property of the text of a paragraph style of this document, or undefined when it is as at first. */
	property(istd: number, opcode: number): Uint8Array | undefined {
		return this.#look(`new ${istd} character`, this.#own, istd, 'character', (own) => own).prls.get(opcode);
	}

	/** Character formatting that undoes what a style of this document sets, but for the language. Word gives it to the line before a table. */
	plain(istd: number): Uint8Array {
		return difference(this.#look(`new ${istd} character`, this.#own, istd, 'character', (grpprl) => grpprl), EMPTY, this.#defaults, LANGUAGES);
	}

	/** Number of a list instance here: that of the same list, or one that is added. */
	list(ilfo: number): number {
		if (ilfo === 0 || ilfo > this.#otherLists.instances.length) return ilfo > 0x7ff ? ilfo : 0;
		const known = this.#listMap.get(ilfo);
		if (known !== undefined) return known;
		const instance = this.#otherLists.instances[ilfo - 1]!, lsid = viewOf(instance.head).getInt32(0, true);
		const lsidOf = (head: Uint8Array) => viewOf(head).getInt32(0, true);
		const { lists, instances } = this.#lists;
		// A list with the same number is the same list: a second copy goes on counting.
		const list = this.#otherLists.lists.find((l) => lsidOf(l.head) === lsid) ?? refuse('invalid-list');
		const present = lists.some((l) => lsidOf(l.head) === lsid);
		const overrides = instance.overrides.map((o) => ({ head: o.head.slice(), level: o.level && this.#level(o.level) }));
		const flat = (x: { readonly overrides: RawLists['instances'][number]['overrides'] }) => concatBytes(x.overrides.flatMap((o) => (o.level ? [o.head, o.level] : [o.head])));
		const own = present ? instances.findIndex((x) => lsidOf(x.head) === lsid && same(flat(x), flat({ overrides }))) + 1 : 0;
		const to = own || instances.length + 1;
		if (to > 2046) refuse('resource-limit');
		this.#listMap.set(ilfo, to);
		if (own) return own;
		this.#listsChanged = true;
		instances.push({ head: instance.head.slice(), cp: new Uint8Array(4).fill(255), overrides });
		if (!present) {
			const head = list.head.slice(), v = viewOf(head);
			// The levels are linked to styles that come along, not to those this document has.
			for (let k = 0; k < 9; k++) {
				const istd = v.getUint16(8 + k * 2, true), style = istd === 0xfff ? 0xfff : this.style(istd);
				v.setUint16(8 + k * 2, istd === 0xfff || this.#existing.has(istd) ? 0xfff : style, true);
			}
			// Word keeps the lists in the order of their numbers, and hangs on a file that does not.
			const at = lists.findIndex((l) => lsidOf(l.head) > lsid);
			lists.splice(at < 0 ? lists.length : at, 0, { head, levels: list.levels.map((l) => this.#level(l)) });
			this.#insertedLists.push(at < 0 ? lists.length - 1 : at);
		}
		return to;
	}
	/** Places of new lists, in the order in which they were put in. */
	readonly #insertedLists: number[] = [];

	#level(level: Uint8Array): Uint8Array {
		const papx = 28 + level[25]!, chpx = papx + level[24]!;
		const bullets = (p: RawPrl) => p.opcode !== PICTURE_BULLET && p.opcode !== PICTURE_BULLET_FLAGS;
		const own = [this.map(level.subarray(28, papx)), joinPrls(splitPrls(this.map(level.subarray(papx, chpx))).filter(bullets))] as const;
		const head = level.slice(0, 28);
		[head[25], head[24]] = [own[0].length, own[1].length];
		return concatBytes([head, ...own, level.subarray(chpx)]);
	}

	/** Formatting with the numbers of this document; `keepLists` leaves those of lists. */
	map(grpprl: Uint8Array, locate?: (offset: number) => number, keepLists = false): Uint8Array {
		return joinPrls(splitPrls(grpprl).flatMap((p) => {
			const { opcode, bytes } = p;
			if (SESSIONS.has(opcode) || OLD.has(opcode) || STORED.has(opcode)) return [];
			const value = () => viewOf(bytes).getUint16(2, true);
			const put = (v: number) => [{ opcode, bytes: prl16(opcode, v) }];
			if (opcode === 0x6a09) return [{ opcode, bytes: concatBytes([bytes.subarray(0, 2), u16(this.font(value())), bytes.subarray(4)]) }];
			if (FONT_SPRMS.has(opcode)) return put(this.font(value()));
			if (STYLE_SPRMS.has(opcode)) return put(this.style(value()));
			if (opcode === LIST && !keepLists) return put(this.list(value()));
			if (opcode === 0x6a03 && locate) {
				const out = bytes.slice();
				viewOf(out).setUint32(2, locate(viewOf(out).getUint32(2, true)), true);
				return [{ opcode, bytes: out }];
			}
			const author = AUTHOR_SPRMS.get(opcode);
			if (author === undefined || author + 2 > bytes.length) return [p];
			const out = bytes.slice();
			viewOf(out).setUint16(author, this.author(viewOf(out).getUint16(author, true)), true);
			return [{ opcode, bytes: out }];
		}));
	}

	/** Write what was added; nothing when the document had it all. */
	write(src: EditSource): EditOutcome | undefined {
		const tables = new Map<number, Uint8Array>();
		if (this.#stylesChanged) tables.set(STSH, sheetBytes(this.#withIdentifiers()));
		const authors = addAuthors(src, this.#authors);
		if (authors) tables.set(AUTHORS, authors);
		if (!tables.size && !this.#listsChanged && !this.#fonts.table()) return undefined;
		return writeRaw(src, this.#lists, this.#fonts, tables, this.#insertedLists);
	}

	#withIdentifiers(): Sheet {
		const highest = Math.max(...this.#own.records.map((r) => (r.length ? viewOf(r).getUint16(0, true) & 0xfff : 0)).filter((sti) => sti < 0xffe));
		return { ...this.#own, head: withIdentifier(this.#own.head, highest) };
	}
}
