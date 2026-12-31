/**
 * Change one level of a list definition: its LVL record is rebuilt and the
 * list table is stored anew with every other level copied
 * ([MS-DOC] 2.9.147, 2.9.149, 2.9.150).
 *
 * @module doc-edit-lists
 */
import { refuse } from './doc-edit-error.js';
import { FontEditor } from './doc-edit-fonts.js';
import { characterEdits, flag, integer, paragraphEdits } from './doc-edit-format.js';
import type { DocCharacterFormatChange, DocParagraphFormatChange } from './doc-edit-format-types.js';
import type { EditOutcome } from './doc-edit-ops.js';
import { concatBytes, editGrpprl } from './doc-edit-prl.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import type { DocListLevel } from './doc-lists.js';

/** Changes to a list level. Properties left out are unchanged. */
export interface DocListLevelFormatChange {
	/** First number, 0 to 32767. */
	startAt?: number;
	/** Number format code (nfc), as in {@link DocListLevel.numberFormat}: 0 arabic, 1 upper roman, 23 bullet, 255 none. */
	numberFormat?: number;
	/** Number text with `%1` to `%9` for the counters of this and higher levels; one character for a bullet. */
	text?: string;
	alignment?: DocListLevel['alignment'];
	follow?: DocListLevel['follow'];
	legal?: boolean;
	noRestart?: boolean;
	/** Paragraph formatting the level applies, such as indents. */
	paragraph?: Omit<DocParagraphFormatChange, 'styleId'>;
	/** Formatting of the number or bullet. */
	character?: DocCharacterFormatChange;
}

const PLF_LST = 73;
const PLF_LFO = 74;
const HEAD = 28;
const KEYS = new Set(['startAt', 'numberFormat', 'text', 'alignment', 'follow', 'legal', 'noRestart', 'paragraph', 'character']);
/** Number formats of [MS-OSHARED] MSONFC; the others are undefined. */
const isNumberFormat = (n: unknown): n is number => typeof n === 'number' && Number.isInteger(n) && ((n >= 0 && n <= 59) || n === 255);

const pick = <T>(list: readonly T[], value: T): number => {
	const at = list.indexOf(value);
	return at < 0 ? refuse('invalid-formatting') : at;
};

/** Size of the LVL at `pos` of `table`. */
function levelSize(table: Uint8Array, pos: number): number {
	const at = pos + HEAD + (table[pos + 24] ?? 0) + (table[pos + 25] ?? 0);
	if (at + 2 > table.length) return refuse('invalid-list');
	const size = at + 2 + (table[at]! | (table[at + 1]! << 8)) * 2 - pos;
	return pos + size > table.length ? refuse('invalid-list') : size;
}

/** Number text as an Xst, and the one-based positions of its placeholders. */
function levelText(value: unknown, level: number, bullet: boolean): { xst: Uint8Array; positions: number[] } {
	if (typeof value !== 'string') return refuse('invalid-formatting');
	const codes: number[] = [];
	const positions: number[] = [];
	for (let i = 0; i < value.length; i++) {
		const n = !bullet && value[i] === '%' ? '123456789'.indexOf(value[i + 1] ?? ' ') : -1;
		if (n >= 0) {
			if (n > level) return refuse('invalid-formatting');
			codes.push(n);
			positions.push(codes.length);
			i++;
		} else if (value.charCodeAt(i) < 32) return refuse('invalid-formatting');
		else codes.push(value.charCodeAt(i));
	}
	if (codes.length > 255 || positions.length > level + 1 || (bullet && codes.length !== 1)) return refuse('invalid-formatting');
	return { xst: concatBytes([codes.length, ...codes].map((c) => Uint8Array.of(c & 255, c >>> 8))), positions };
}

function rebuildLevel(lvl: Uint8Array, level: number, old: DocListLevel, change: DocListLevelFormatChange, fonts: FontEditor): Uint8Array {
	const head = lvl.slice(0, HEAD);
	const papxEnd = HEAD + head[25]!;
	const chpxEnd = papxEnd + head[24]!;
	let papx: Uint8Array = lvl.subarray(HEAD, papxEnd);
	let chpx: Uint8Array = lvl.subarray(papxEnd, chpxEnd);
	let xst: Uint8Array = lvl.subarray(chpxEnd);
	const setFlag = (bit: number, value: boolean | undefined) => {
		if (value !== undefined) head[5] = (head[5]! & ~bit) | (flag(value) ? bit : 0);
	};
	if (change.startAt !== undefined) new DataView(head.buffer).setInt32(0, integer(change.startAt, 0, 0x7fff), true);
	if (change.numberFormat !== undefined) head[4] = isNumberFormat(change.numberFormat) ? change.numberFormat : refuse('invalid-formatting');
	if (change.alignment !== undefined) head[5] = (head[5]! & ~3) | pick(['left', 'center', 'right'], change.alignment);
	setFlag(4, change.legal);
	setFlag(8, change.noRestart);
	if (change.follow !== undefined) head[15] = pick(['tab', 'space', 'nothing'], change.follow);
	const bullet = head[4] === 23;
	if (change.text !== undefined || bullet !== old.isBullet) {
		const text = levelText(change.text ?? old.text, level, bullet);
		xst = text.xst;
		head.fill(0, 6, 15);
		head.set(text.positions, 6);
	}
	if (change.paragraph) {
		if ('styleId' in change.paragraph) refuse('invalid-formatting');
		papx = editGrpprl(papx, paragraphEdits(change.paragraph, { isParagraphStyle: () => false, listCount: 0, style: {} }));
	}
	if (change.character) {
		if (change.character.styleId !== undefined) refuse('invalid-formatting');
		chpx = editGrpprl(chpx, characterEdits(change.character, { fontIndex: (n) => fonts.index(n), isCharacterStyle: () => false }));
	}
	if (papx.length > 255 || chpx.length > 255) refuse('formatting-too-large');
	head[24] = chpx.length;
	head[25] = papx.length;
	return concatBytes([head, papx, chpx, xst]);
}

/** The list tables cut into records; everything not changed is copied. */
export interface RawLists {
	lists: { head: Uint8Array; levels: Uint8Array[] }[];
	instances: { head: Uint8Array; cp: Uint8Array; overrides: { head: Uint8Array; level?: Uint8Array | undefined }[] }[];
}

const view = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);
const u32 = (v: number) => Uint8Array.of(v & 255, (v >>> 8) & 255, (v >>> 16) & 255, v >>> 24);
/** An override that carries a whole level (fFormatting) or only a first number (fStartAt). */
const START = 0x10;
const FORMATTING = 0x20;
const MAX_INSTANCES = 2046;

export function readRaw(src: EditSource): RawLists {
	const { ctx } = src;
	const { definitions, overrides } = src.formatting.lists;
	const { table } = ctx;
	const raw: RawLists = { lists: [], instances: [] };
	const at = ctx.pair(PLF_LST);
	if (at.lcb) {
		// Definitions the reader could not follow would be lost.
		if (at.lcb !== 2 + definitions.length * 28 || view(table).getUint16(at.fc, true) !== definitions.length) refuse('invalid-list');
		let pos = at.fc + at.lcb;
		definitions.forEach((definition, i) => {
			const levels: Uint8Array[] = [];
			for (let k = 0; k < (definition.simple ? 1 : 9); k++) {
				const size = levelSize(table, pos);
				levels.push(table.slice(pos, pos + size));
				pos += size;
			}
			raw.lists.push({ head: table.slice(at.fc + 2 + i * 28, at.fc + 30 + i * 28), levels });
		});
	}
	const lfo = ctx.pair(PLF_LFO);
	if (!lfo.lcb) return raw;
	const end = lfo.fc + lfo.lcb;
	if (view(table).getInt32(lfo.fc, true) !== overrides.length) refuse('invalid-list');
	let pos = lfo.fc + 4 + overrides.length * 16;
	const take = (size: number): Uint8Array => {
		if (pos + size > end) return refuse('invalid-list');
		pos += size;
		return table.slice(pos - size, pos);
	};
	overrides.forEach((_, i) => {
		const head = table.slice(lfo.fc + 4 + i * 16, lfo.fc + 20 + i * 16);
		const cp = take(4);
		raw.instances.push({ head, cp, overrides: Array.from({ length: head[12]! }, () => {
			const own = take(8);
			return { head: own, level: own[4]! & FORMATTING ? take(levelSize(table, pos)) : undefined };
		}) });
	});
	return raw;
}

/** The levels of every list, which follow the list table without counting in its size. */
export const listLevelBytes = (src: EditSource): Uint8Array => concatBytes(readRaw(src).lists.flatMap((l) => l.levels));

/** Write the list tables, the fonts and `extra` tables. `added` names the places of new lists, for the tables with one string per list. */
export function writeRaw(src: EditSource, raw: RawLists, fonts: FontEditor, given: ReadonlyMap<number, Uint8Array> = new Map(), added: readonly number[] = []): EditOutcome {
	const extra = added.length ? new Map([...given, ...perList(src, added)]) : given;
	const font = fonts.table();
	const { lists, instances } = raw;
	for (const { head, overrides } of instances) head[12] = overrides.length;
	return {
		bytes: writeEdit(src, {
			tables: new Map([
				// Word does not open a file with an empty table of lists.
				...(lists.length ? [[PLF_LST, concatBytes([Uint8Array.of(lists.length & 255, lists.length >>> 8), ...lists.map((l) => l.head)])] as const] : []),
				...(instances.length ? [[PLF_LFO, concatBytes([
					u32(instances.length), ...instances.map((x) => x.head),
					...instances.flatMap((x) => [x.cp, ...x.overrides.flatMap((o) => (o.level ? [o.head, o.level] : [o.head]))]),
				])] as const] : []),
				...(font ? [font] : []), ...extra,
			]),
			// Word rejects the file unless the list instances follow the levels.
			...(lists.length && { trailing: new Map([[PLF_LST, concatBytes(lists.flatMap((l) => l.levels))], [PLF_LFO, new Uint8Array(0)]]) }),
		}),
		text: src.ctx.text, moves: [],
	};
}

function checkChange(change: DocListLevelFormatChange): void {
	if (change === null || typeof change !== 'object' || Object.keys(change).some((k) => !KEYS.has(k))) refuse('invalid-formatting');
}

export function formatListLevel(src: EditSource, list: number, level: number, change: DocListLevelFormatChange): EditOutcome {
	checkChange(change);
	const old = src.formatting.lists.definitions[list]?.levels[level] ?? refuse('unknown-list-level');
	const raw = readRaw(src);
	const fonts = new FontEditor(src.ctx);
	const { levels } = raw.lists[list]!;
	levels[level] = rebuildLevel(levels[level]!, level, old, change, fonts);
	return writeRaw(src, raw, fonts);
}

/** Change what one list instance does differently at a level; `null` makes it follow the list again. */
export function overrideListLevel(src: EditSource, ilfo: number, level: number, change: DocListLevelFormatChange | null): EditOutcome {
	const { definitions, overrides } = src.formatting.lists;
	const instance = overrides[ilfo - 1] ?? refuse('unknown-list-instance');
	const list = instance.definitionIndex ?? refuse('invalid-list');
	const base = definitions[list]!.levels[level] ?? refuse('unknown-list-level');
	const raw = readRaw(src);
	const fonts = new FontEditor(src.ctx);
	const own = raw.instances[ilfo - 1]!;
	const at = own.overrides.findIndex((o) => (o.head[4]! & 15) === level);
	if (change === null) {
		if (at >= 0) own.overrides.splice(at, 1);
		return writeRaw(src, raw, fonts);
	}
	checkChange(change);
	const current = at < 0 ? undefined : own.overrides[at];
	const head = current?.head ?? new Uint8Array(8);
	head[4] = (head[4]! & 0xf0) | level;
	const next = { head, level: current?.level };
	const { startAt, ...rest } = change;
	if (Object.values(rest).some((v) => v !== undefined) || next.level) {
		const kept = view(head).getInt32(0, true);
		const start = startAt ?? (!next.level && head[4]! & START ? kept : undefined);
		next.level = rebuildLevel(
			next.level ?? raw.lists[list]!.levels[level]!, level, instance.levels.find((l) => l.level === level)?.definition ?? base,
			{ ...rest, ...(start === undefined ? {} : { startAt: start }) }, fonts,
		);
		head[4]! |= FORMATTING;
		if (startAt !== undefined) head[4]! |= START;
	} else if (startAt !== undefined) {
		view(head).setInt32(0, integer(startAt, 0, 0x7fff), true);
		head[4]! |= START;
	} else return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	if (at >= 0) own.overrides[at] = next;
	else own.overrides.push(next);
	own.overrides.sort((a, b) => (a.head[4]! & 15) - (b.head[4]! & 15));
	return writeRaw(src, raw, fonts);
}

const newInstance = (lsid: number): RawLists['instances'][number] => {
	const head = new Uint8Array(16);
	view(head).setInt32(0, lsid, true);
	return { head, cp: new Uint8Array(4).fill(255), overrides: [] };
};

/** Another instance of a list. Its paragraphs go on counting unless a level gets its own first number. */
export function addListInstance(src: EditSource, list: number): EditOutcome {
	const { lsid } = src.formatting.lists.definitions[list] ?? refuse('unknown-list');
	const raw = readRaw(src);
	if (raw.instances.length >= MAX_INSTANCES) refuse('resource-limit');
	raw.instances.push(newInstance(lsid));
	return writeRaw(src, raw, new FontEditor(src.ctx));
}

/** A new list of nine levels: numbers or bullets with half inch steps, and what the caller gives per level. */
export interface DocNewListOptions {
	bullets?: boolean;
	/** Changes to the levels from the first one on. */
	levels?: readonly DocListLevelFormatChange[];
}

/** Tables with one string per list definition ([MS-DOC] 2.9.292, SttbRgtplc). */
const PER_LIST = [91, 96];
const STSH = 1, FONTS = 15;
const BULLETS = ['\u2022', 'o', '\u25aa'];

/** Write the styles, fonts and lists of `from`, a later state of `src`, in one go, without the states in between. */
export function copyFormatTables(src: EditSource, from: EditSource): EditOutcome {
	const extra = new Map<number, Uint8Array>();
	for (const index of [STSH, FONTS, ...PER_LIST]) {
		const at = from.ctx.pair(index);
		if (at.lcb) extra.set(index, from.ctx.table.slice(at.fc, at.fc + at.lcb));
	}
	return writeRaw(src, readRaw(from), new FontEditor(src.ctx), extra);
}

export function addList(src: EditSource, options: DocNewListOptions = {}): EditOutcome {
	const { bullets = false, levels = [] } = options;
	if (!Array.isArray(levels) || levels.length > 9 || typeof bullets !== 'boolean') refuse('invalid-formatting');
	const raw = readRaw(src);
	if (raw.instances.length >= MAX_INSTANCES || raw.lists.length >= MAX_INSTANCES) refuse('resource-limit');
	const fonts = new FontEditor(src.ctx);
	// Word keeps the lists in the order of their ids and hangs on a file that does not.
	const lsid = src.formatting.lists.definitions.reduce((n, d) => Math.max(n, d.lsid), 0x10000000) + 1;
	if (lsid > 0x7fffffff) refuse('resource-limit');
	const head = new Uint8Array(28);
	view(head).setInt32(0, lsid, true);
	// An odd template code would name one of Word's own lists.
	view(head).setInt32(4, lsid & ~1, true);
	for (let k = 0; k < 9; k++) view(head).setUint16(8 + k * 2, 0xfff, true);
	const old: DocListLevel = {
		level: 0, startAt: 1, numberFormat: 0, numberFormatName: 'decimal', text: '', isBullet: false, alignment: 'left', follow: 'tab',
		legal: false, noRestart: false, restartLimit: 0, paragraph: {}, character: {},
	};
	raw.lists.push({ head, levels: Array.from({ length: 9 }, (_, k) => {
		const change = levels[k] ?? {};
		checkChange(change);
		const level = rebuildLevel(new Uint8Array(HEAD + 2), k, old, {
			startAt: 1, numberFormat: bullets ? 23 : [0, 4, 2][k % 3]!, text: bullets ? BULLETS[k % 3]! : `%${k + 1}.`,
			paragraph: { indentLeftTwips: 720 * (k + 1), firstLineTwips: -360 },
		}, fonts);
		return rebuildLevel(level, k, { ...old, numberFormat: level[4]!, isBullet: level[4] === 23, text: bullets ? BULLETS[k % 3]! : `%${k + 1}.` }, change, fonts);
	}) });
	raw.instances.push(newInstance(lsid));
	return writeRaw(src, raw, fonts, undefined, [raw.lists.length - 1]);
}

/** The tables with one string per list, with an empty one for each new list. */
function perList(src: EditSource, added: readonly number[]): Map<number, Uint8Array> {
	const out = new Map<number, Uint8Array>();
	for (const index of PER_LIST) {
		const at = src.ctx.pair(index);
		if (!at.lcb) continue;
		const names = src.ctx.table.slice(at.fc, at.fc + at.lcb), v = view(names);
		if (names.length < 6 || v.getUint16(0, true) !== 0xffff) return refuse(`invalid-table-${index}`);
		const extra = v.getUint16(4, true), strings: Uint8Array[] = [];
		for (let pos = 6; pos < names.length;) {
			const end = pos + 2 + (pos + 2 <= names.length ? v.getUint16(pos, true) * 2 : names.length) + extra;
			if (end > names.length) return refuse(`invalid-table-${index}`);
			strings.push(names.subarray(pos, end));
			pos = end;
		}
		// Word leaves names of lists behind that are gone.
		const lists = src.formatting.lists.definitions.length;
		if (v.getUint16(2, true) !== strings.length || strings.length < lists) return refuse(`invalid-table-${index}`);
		strings.length = lists;
		for (const place of added) strings.splice(place, 0, new Uint8Array(2 + extra));
		v.setUint16(2, strings.length, true);
		out.set(index, concatBytes([names.subarray(0, 6), ...strings]));
	}
	return out;
}
