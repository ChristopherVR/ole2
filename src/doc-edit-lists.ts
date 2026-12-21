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

function rebuildLevel(src: EditSource, lvl: Uint8Array, level: number, old: DocListLevel, change: DocListLevelFormatChange, fonts: FontEditor): Uint8Array {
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

export function formatListLevel(src: EditSource, list: number, level: number, change: DocListLevelFormatChange): EditOutcome {
	if (change === null || typeof change !== 'object' || Object.keys(change).some((k) => !KEYS.has(k))) refuse('invalid-formatting');
	const { ctx } = src;
	const { definitions } = src.formatting.lists;
	const old = definitions[list]?.levels[level] ?? refuse('unknown-list-level');
	const at = ctx.pair(PLF_LST);
	const start = at.fc + at.lcb;
	let pos = start;
	let own = 0;
	let size = 0;
	definitions.forEach((definition, i) => {
		for (let k = 0; k < (definition.simple ? 1 : 9); k++) {
			const next = levelSize(ctx.table, pos);
			if (i === list && k === level) [own, size] = [pos, next];
			pos += next;
		}
	});
	// Definitions the reader could not follow would be lost.
	if ((ctx.table[at.fc]! | (ctx.table[at.fc + 1]! << 8)) !== definitions.length) refuse('invalid-list');
	const lfo = ctx.pair(PLF_LFO);
	const fonts = new FontEditor(ctx);
	const next = rebuildLevel(src, ctx.table.slice(own, own + size), level, old, change, fonts);
	const font = fonts.table();
	return {
		bytes: writeEdit(src, {
			tables: new Map([
				[PLF_LST, ctx.table.slice(at.fc, start)],
				...(lfo.lcb ? [[PLF_LFO, ctx.table.slice(lfo.fc, lfo.fc + lfo.lcb)] as const] : []),
				...(font ? [font] : []),
			]),
			// Word rejects the file unless the list instances follow the levels.
			trailing: new Map([
				[PLF_LST, concatBytes([ctx.table.subarray(start, own), next, ctx.table.subarray(own + size, pos)])],
				[PLF_LFO, new Uint8Array(0)],
			]),
		}),
		text: ctx.text, moves: [],
	};
}
