/**
 * Tables of a damaged document that can be left out without touching its text:
 * bookmarks, ranges of comments, smart tags, spelling states, printer settings
 * and the like. What the text itself needs (styles, fonts, notes, fields,
 * drawings, lists) is not on the list, so damage there still refuses.
 *
 * @module doc-compact-damage
 */
import { BOOKMARK_PLCS, COOKIE_PLCS, PROOFING_PLCS, unknownTables } from './doc-edit-cp.js';
import type { EditSource } from './doc-edit-source.js';
import { readSmartTags } from './doc-tags.js';

/** Something damaged that `compact({ dropDamaged: true })` left out. */
export interface DocCompactLoss {
	/** What it was: `bookmarks`, `comment-ranges`, `picture`, `form-data` (the settings of a form field) and so on; `unknown` for a table without a known meaning. */
	readonly what: string;
	/** Numbers of the tables in the file information block ([MS-DOC] 2.5.6 to 2.5.10), counted from 0; empty for pictures and form fields. */
	readonly tables: readonly number[];
	/** How many, for `picture` and `form-data`. */
	readonly count?: number;
}

/** Tables that only make sense together, or alone. */
const OPTIONAL: ReadonlyArray<readonly [string, ...number[]]> = [
	['bookmarks', 21, 22, 23], ['comment-ranges', 37, 42, 43], ['smart-tags', 114, 115, 117, 118], ['format-checks', 120, 121, 122], ['repairs', 123, 124, 125],
	['commands', 24], ['printer', 27], ['print-settings', 28], ['print-settings', 29], ['window', 30], ['associated-strings', 32], ['mail-merge', 44], ['captions', 52], ['captions', 53],
	['spelling', 55], ['variables', 60], ['embedded-fonts', 61], ['saved-by', 71], ['summary', 89], ['grammar', 90], ['list-names', 91], ['table-cache', 93], ['threading', 94],
	['list-templates', 96], ['mail-envelope', 97], ['languages', 98], ['web-settings', 99], ['grammar-cookies', 101], ['text-services', 110], ['comment-dates', 112],
	['revision-ids', 113], ['grammar-cookies', 116], ['mail-merge', 126], ['mail-merge', 127], ['smart-tag-state', 132], ['theme', 181], ['theme-colors', 182],
];
const TABLE_CACHE = 93, COMMENT_DATES = 112, SMART_TAGS = 114;
const viewOf = (b: Uint8Array) => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** Where an extended STTB with `extra` bytes after each string ends ([MS-DOC] 2.2.4), and its number of strings. */
function readNames(b: Uint8Array, extra: number, at = 0): { count: number; end: number } | undefined {
	const v = viewOf(b);
	if (at + 6 > b.length || v.getUint16(at, true) !== 0xffff || v.getUint16(at + 4, true) !== extra) return undefined;
	const count = v.getUint16(at + 2, true);
	let end = at + 6;
	for (let i = 0; i < count; i++) {
		if (end + 2 > b.length) return undefined;
		end += 2 + v.getUint16(end, true) * 2 + extra;
	}
	return end <= b.length ? { count, end } : undefined;
}

const isNames = (extra: number) => (b: Uint8Array): boolean => readNames(b, extra)?.end === b.length;

/** Names of variables, each with a number, and then their values ([MS-DOC] 2.9.299 StwUser). */
function isVariables(b: Uint8Array): boolean {
	const names = readNames(b, 4), v = viewOf(b);
	if (!names) return false;
	let at = names.end;
	for (let i = 0; i < names.count; i++) {
		if (at + 2 > b.length) return false;
		at += 2 + v.getUint16(at, true) * 2;
	}
	return at === b.length;
}

/** Six lists of strings about mail threads ([MS-DOC] 2.9.230 RmdThreading). */
function isThreading(b: Uint8Array): boolean {
	let at: number | undefined = 0;
	for (const extra of [8, 0, 2, 0, 2, 0]) at = at === undefined ? undefined : readNames(b, extra, at)?.end;
	return at === b.length;
}

/** Records that start with their size ([MS-DOC] 2.9.227 RgDofr). */
function isWebSettings(b: Uint8Array): boolean {
	const v = viewOf(b);
	let at = 0;
	while (at + 8 <= b.length) {
		const size = v.getUint32(at, true);
		if (size < 8) return false;
		at += size;
	}
	return at === b.length;
}

/** Dates of comments, with the distance to the comment that each one answers ([MS-DOC] 2.9.3 ATRDPost10). */
function isCommentDates(b: Uint8Array, comments: number): boolean {
	const v = viewOf(b);
	if (b.length !== comments * 18) return false;
	for (let i = 0; i < comments; i++) {
		const depth = v.getUint32(i * 18 + 6, true), parent = i + v.getInt32(i * 18 + 10, true);
		if (depth > i || parent < 0 || parent > i || (depth === 0) !== (parent === i)) return false;
	}
	return true;
}

/** What each table must look like, where that is known without the rest of the document. */
const SHAPES: ReadonlyMap<number, (b: Uint8Array) => boolean> = new Map([
	[21, isNames(0)], [32, isNames(0)], [37, isNames(10)], [60, isVariables], [71, isNames(0)], [91, isNames(0)], [94, isThreading], [96, isNames(0)], [99, isWebSettings],
	// Tcg starts with its version and ends with a mark; Plrsid has a head of 24 bytes with the number of ids.
	[24, (b: Uint8Array) => b.length > 1 && b[0] === 0xff && b.at(-1) === 0x40],
	[113, (b: Uint8Array) => b.length >= 24 && viewOf(b).getUint32(4, true) === 4 && viewOf(b).getUint32(8, true) === 8 && viewOf(b).getUint32(0, true) === (b.length - 24) / 4],
]);

/** Positions that rise and lie in the document, with the partner that each names (first word of its data), or undefined. */
function readRanges(b: Uint8Array, size: number, end: number): { cps: number[]; partners: number[] } | undefined {
	const count = (b.length - 4) / (4 + size);
	if (!Number.isInteger(count) || count < 0) return undefined;
	const v = viewOf(b), cps: number[] = [], partners: number[] = [];
	for (let i = 0; i < count; i++) {
		const cp = v.getInt32(i * 4, true);
		if (cp < (cps.at(-1) ?? 0) || cp > end) return undefined;
		cps.push(cp);
		if (size >= 2) partners.push(v.getUint16((count + 1) * 4 + i * size, true));
	}
	// The position behind the last range.
	const last = v.getInt32(count * 4, true);
	return count && (last <= 0 || last < cps.at(-1)!) ? undefined : { cps, partners };
}

/** The optional tables of a document that lie outside its table stream or do not hold what they should. */
export function damagedTables({ ctx, structure }: EditSource): DocCompactLoss[] {
	const end = ctx.text.length;
	/** The bytes of a table, none when the document has no such table, undefined when they lie outside. */
	const tableOf = (index: number): Uint8Array | undefined => {
		const { fc, lcb } = ctx.pair(index);
		if (index >= ctx.fib.fibRgFcLcbCount || lcb === 0) return new Uint8Array(0);
		return fc > ctx.table.length || lcb > ctx.table.length - fc ? undefined : ctx.table.subarray(fc, fc + lcb);
	};
	const paired = ([first, last, firstSize, lastSize]: (typeof BOOKMARK_PLCS)[number], names: number): boolean => {
		const [a, b, n] = [tableOf(first)!, tableOf(last)!, tableOf(names)!];
		if (!a.length && !b.length && !n.length) return true;
		const starts = readRanges(a, firstSize, end), ends = readRanges(b, lastSize, end);
		if (!starts || !ends || starts.cps.length !== ends.cps.length) return false;
		if ((names === 21 || names === 37) && readNames(n, names === 37 ? 10 : 0)?.count !== starts.cps.length) return false;
		// A start names its end, each a different one behind it.
		return new Set(starts.partners).size === starts.cps.length && starts.partners.every((p, i) => (ends.cps[p] ?? -1) >= starts.cps[i]!);
	};
	const sound = (tables: readonly number[]): boolean => {
		for (const index of tables) {
			const bytes = tableOf(index);
			if (!bytes) return false;
			if (!bytes.length) continue;
			const size = COOKIE_PLCS.get(index) ?? (index === TABLE_CACHE ? 4 : (PROOFING_PLCS as readonly number[]).includes(index) ? 2 : undefined);
			if (SHAPES.get(index)?.(bytes) === false || (size !== undefined && !readRanges(bytes, size, end))) return false;
			if (index === COMMENT_DATES && !isCommentDates(bytes, structure.comments.length)) return false;
		}
		const marks = BOOKMARK_PLCS.find((x) => tables.includes(x[0]));
		if (marks && !paired(marks, tables[0]!)) return false;
		if (!tables.includes(SMART_TAGS)) return true;
		try {
			readSmartTags(ctx);
			return true;
		} catch {
			return false;
		}
	};
	const unknown = unknownTables(ctx);
	return [
		...OPTIONAL.flatMap(([what, ...tables]) => (sound(tables) ? [] : [{ what, tables: tables.filter((i) => ctx.pair(i).lcb > 0) }])),
		...(unknown.length ? [{ what: 'unknown', tables: unknown }] : []),
	];
}
