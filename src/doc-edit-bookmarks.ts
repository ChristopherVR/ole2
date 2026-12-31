/**
 * Create, delete and rename bookmarks: SttbfBkmk (names), PlcfBkf (starts) and
 * PlcfBkl (limits), [MS-DOC] 2.9.279, 2.8.10, 2.8.12.
 *
 * @module doc-edit-bookmarks
 */
import { refuse } from './doc-edit-error.js';
import { writeEdit } from './doc-edit-source.js';
import type { EditSource } from './doc-edit-source.js';
import { storyAt } from './doc-edit-ops.js';
import type { EditOutcome } from './doc-edit-ops.js';

const NAMES = 21;
const STARTS = 22;
const LIMITS = 23;

interface Item {
	name: string;
	start: number;
	limit: number;
	/** BKC: column selection and flags. */
	bkc: number;
}

function readItems(src: EditSource): { items: Item[]; end: number } {
	const { ctx } = src;
	const starts = ctx.plc(STARTS, 4);
	const limits = ctx.plc(LIMITS, 0);
	const at = ctx.pair(NAMES);
	const stories = Object.values(ctx.extents).reduce((n, e) => n + e.length, 0);
	if (!starts && !limits && at.lcb === 0) return { items: [], end: stories + 2 };
	if (!starts || !limits || starts.count !== limits.count || at.lcb < 6 || at.fc > ctx.table.length - at.lcb) return refuse('invalid-table-22');
	const v = new DataView(ctx.table.buffer, ctx.table.byteOffset, ctx.table.byteLength);
	const extra = v.getUint16(at.fc + 4, true);
	if (v.getUint16(at.fc, true) !== 0xffff || v.getUint16(at.fc + 2, true) !== starts.count || extra !== 0) return refuse('invalid-table-21');
	const items: Item[] = [];
	let pos = at.fc + 6;
	const tableEnd = at.fc + at.lcb;
	for (let i = 0; i < starts.count; i++) {
		if (pos + 2 > tableEnd) return refuse('invalid-table-21');
		const cch = v.getUint16(pos, true);
		if (pos + 2 + cch * 2 > tableEnd) return refuse('invalid-table-21');
		let name = '';
		for (let k = 0; k < cch; k++) name += String.fromCharCode(v.getUint16(pos + 2 + k * 2, true));
		pos += 2 + cch * 2;
		const data = starts.dataAt(i);
		const link = v.getUint16(data, true);
		if (link >= limits.count) return refuse('invalid-table-22');
		items.push({ name, start: starts.cps[i]!, limit: limits.cps[link]!, bkc: v.getUint16(data + 2, true) });
	}
	return { items, end: starts.cps.at(-1)! };
}

function writeItems(src: EditSource, items: Item[], end: number): EditOutcome {
	const n = items.length;
	const sorted = items.map((item, i) => ({ item, i })).sort((a, b) => a.item.start - b.item.start || a.i - b.i).map((x) => x.item);
	const byLimit = sorted.map((item, i) => ({ item, i })).sort((a, b) => a.item.limit - b.item.limit || a.i - b.i);
	const link = new Map(byLimit.map((x, k) => [x.i, k]));
	const names = new Uint8Array(6 + sorted.reduce((s, x) => s + 2 + x.name.length * 2, 0));
	const nv = new DataView(names.buffer);
	nv.setUint16(0, 0xffff, true);
	nv.setUint16(2, n, true);
	let pos = 6;
	for (const { name } of sorted) {
		nv.setUint16(pos, name.length, true);
		for (let k = 0; k < name.length; k++) nv.setUint16(pos + 2 + k * 2, name.charCodeAt(k), true);
		pos += 2 + name.length * 2;
	}
	const starts = new Uint8Array((n + 1) * 4 + n * 4);
	const sv = new DataView(starts.buffer);
	const limits = new Uint8Array((n + 1) * 4);
	const lv = new DataView(limits.buffer);
	sorted.forEach((x, i) => {
		sv.setInt32(i * 4, x.start, true);
		sv.setUint16((n + 1) * 4 + i * 4, link.get(i)!, true);
		sv.setUint16((n + 1) * 4 + i * 4 + 2, x.bkc, true);
	});
	byLimit.forEach((x, i) => lv.setInt32(i * 4, x.item.limit, true));
	sv.setInt32(n * 4, end, true);
	lv.setInt32(n * 4, end, true);
	const tables = new Map<number, Uint8Array | null>(n
		? [[NAMES, names], [STARTS, starts], [LIMITS, limits]]
		: [[NAMES, null], [STARTS, null], [LIMITS, null]]);
	return { bytes: writeEdit(src, { tables }), text: src.ctx.text, moves: [] };
}

/** Word's rules: a letter or underscore, then letters, digits and underscores, at most 40 characters, unique without case. */
function checkName(name: unknown, items: readonly Item[]): string {
	if (typeof name !== 'string' || name.length > 40 || !/^[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.test(name)) return refuse('invalid-bookmark-name');
	if (items.some((x) => x.name.toLowerCase() === name.toLowerCase())) return refuse('duplicate-bookmark');
	return name;
}

function find(items: readonly Item[], name: string): number {
	const at = items.findIndex((x) => x.name === name);
	return at < 0 ? refuse('unknown-bookmark') : at;
}

/** Add a bookmark over `[start, end)` of one story; an empty range is a point bookmark. */
export function addBookmark(src: EditSource, name: unknown, start: number, end: number): EditOutcome {
	storyAt(src, start, end);
	const { items, end: last } = readItems(src);
	if (items.length >= 0x3ffb) refuse('resource-limit');
	return writeItems(src, [...items, { name: checkName(name, items), start, limit: end, bkc: 0 }], last);
}

/** Put several bookmarks where they belong: those of the same name move. */
export function placeBookmarks(src: EditSource, wanted: ReadonlyArray<{ readonly name: string; readonly start: number; readonly end: number }>): EditOutcome {
	const { items, end } = readItems(src);
	const before = items.length;
	for (const w of wanted) {
		storyAt(src, w.start, w.end);
		const at = items.findIndex((x) => x.name.toLowerCase() === w.name.toLowerCase());
		const name = at < 0 ? checkName(w.name, items) : items[at]!.name;
		if (at >= 0) items.splice(at, 1);
		items.push({ name, start: w.start, limit: w.end, bkc: 0 });
	}
	if (items.length > 0x3ffb) refuse('resource-limit');
	return { ...writeItems(src, items, end), items: { bookmarks: items.length - before } };
}

/** Remove the bookmarks that `gone` chooses; their text stays. */
export function removeBookmarks(src: EditSource, gone: (b: { readonly name: string; readonly start: number; readonly end: number }) => boolean): EditOutcome {
	const { items, end } = readItems(src), kept = items.filter((x) => !gone({ name: x.name, start: x.start, end: x.limit }));
	if (kept.length === items.length) return { bytes: src.bytes, text: src.ctx.text, moves: [] };
	return { ...writeItems(src, kept, end), items: { bookmarks: kept.length - items.length } };
}

type Ranges = ReadonlyArray<readonly [from: number, to: number]>;

/** Whether text from `start` to `end` goes with one of these separate ranges. */
function goesWith(ranges: Ranges): (start: number, end: number) => boolean {
	const sorted = [...ranges].sort((a, b) => a[0] - b[0]);
	return (start, end) => {
		let low = 0, high = sorted.length;
		while (low < high) {
			const middle = (low + high) >>> 1;
			if (sorted[middle]![0] <= start) low = middle + 1;
			else high = middle;
		}
		const range = sorted[low - 1];
		return range !== undefined && start < range[1] && end <= range[1] && end > range[0];
	};
}

/**
 * Remove the bookmarks whose text all goes when these ranges are deleted, as
 * Word does. A bookmark without text at the start of a range stays there.
 */
export function removeBookmarksIn(src: EditSource, ranges: Ranges): EditOutcome {
	const goes = goesWith(ranges);
	return removeBookmarks(src, (b) => goes(b.start, b.end));
}

/** Whether {@link removeBookmarksIn} finds any. */
export function hasBookmarksIn(src: EditSource, ranges: Ranges): boolean {
	const goes = goesWith(ranges);
	return src.bookmarks.some((b) => goes(b.cpStart, b.cpEnd));
}

/** Remove a bookmark; its text stays. Fields that refer to it are not changed. */
export function removeBookmark(src: EditSource, name: string): EditOutcome {
	const { items, end } = readItems(src);
	items.splice(find(items, name), 1);
	return writeItems(src, items, end);
}

export function renameBookmark(src: EditSource, name: string, to: unknown): EditOutcome {
	const { items, end } = readItems(src);
	const at = find(items, name);
	items[at] = { ...items[at]!, name: checkName(to, items.filter((_, i) => i !== at)) };
	return writeItems(src, items, end);
}

/** Position of a bookmark in the start table, for {@link addBookmark}'s counterpart in text edits. */
export function bookmarkIndex(src: EditSource, name: string): number {
	return find(readItems(src).items, name);
}
