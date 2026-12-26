/**
 * Phonetic guides: readings shown above the characters of a text, mostly for Japanese.
 * `ExtRst` after a shared string has the guides (MS-XLS 2.5.86) and `PHONETICINFO` the
 * cells that show them (2.4.192).
 *
 * @module legacy-excel-phonetic
 */
import { insertTail } from './legacy-excel-layout-edit.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsFontPatch } from './legacy-excel-style-editor.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

export const PHONETIC_INFO = 0x00ef;
const TYPES = ['halfwidthKatakana', 'fullwidthKatakana', 'hiragana', 'noConversion'] as const;
const ALIGNMENTS = ['noControl', 'left', 'center', 'distributed'] as const;
/** Set by Excel in the unused bits. */
const UNUSED = 0x30;
const ROW_SHOWS = 0x4000;
const MAX_RANGES = 1027;
const MAX_TEXT = 32767;

export type XlsPhoneticType = (typeof TYPES)[number];
export type XlsPhoneticAlignment = (typeof ALIGNMENTS)[number];

/** The guide over `length` characters of the text from `start` on. */
export interface XlsPhoneticRun {
	text: string;
	start: number;
	length: number;
}

export interface XlsPhonetic {
	runs: XlsPhoneticRun[];
	/** How Excel shows the characters of the guides. */
	type: XlsPhoneticType;
	alignment: XlsPhoneticAlignment;
	/** Index into `XlsWorkbook.fonts`. */
	font: number;
}

export interface XlsPhoneticInput {
	runs: readonly XlsPhoneticRun[];
	/** `fullwidthKatakana` unless given or kept. */
	type?: XlsPhoneticType;
	/** `left` unless given or kept. */
	alignment?: XlsPhoneticAlignment;
	/** Changes to the font; new guides have the font of the cell at half its size. */
	font?: XlsFontPatch;
}

/** The guides in an `ExtRst` after `size` characters; undefined when there are none or they are damaged. */
export function readPhonetic(data: Uint8Array, size: number): XlsPhonetic | undefined {
	if (data.length < 14 || data[0] !== 1) return undefined;
	const view = viewOf(data);
	const font = view.getUint16(4, true);
	const flags = view.getUint16(6, true);
	const count = view.getUint16(8, true);
	const length = view.getUint16(12, true);
	const at = 14 + length * 2;
	if (!(count || (length && size)) || at + count * 6 > data.length) return undefined;
	let text = '';
	for (let i = 0; i < length; i++) text += String.fromCharCode(view.getUint16(14 + i * 2, true));
	// Without a list of its own the guide belongs to the whole text.
	const parts = !count ? [[0, 0, size] as const] : Array.from({ length: count }, (_, i) =>
		[0, 2, 4].map((offset) => view.getUint16(at + i * 6 + offset, true)) as [number, number, number]);
	const runs = parts.map(([from, start, size], i): XlsPhoneticRun => ({ text: text.slice(from, parts[i + 1]?.[0] ?? length), start, length: size }));
	return { runs, type: TYPES[flags & 3]!, alignment: ALIGNMENTS[(flags >> 2) & 3]!, font: font >= 4 ? font - 1 : font };
}

/** Guides for a text of `size` characters; `font` is an index as BIFF counts fonts. */
export function encodePhonetic(runs: readonly XlsPhoneticRun[], size: number, type: XlsPhoneticType, alignment: XlsPhoneticAlignment, font: number): Uint8Array {
	const text = runs.map((run) => run.text).join('');
	const parts = runs.length === 1 && runs[0]!.length === size ? [] : runs;
	const out = new ByteWriter().u16(font).u16(settings(type, alignment)).u16(parts.length).u16(text.length).u16(text.length).chars(text, true);
	let from = 0;
	for (const run of parts) {
		out.u16(from).u16(run.start).u16(run.length);
		from += run.text.length;
	}
	return new ByteWriter().u16(1).u16(out.length).bytes(out.done()).done();
}

function settings(type: XlsPhoneticType, alignment: XlsPhoneticAlignment): number {
	const [kind, place] = [TYPES.indexOf(type), ALIGNMENTS.indexOf(alignment)];
	if (kind < 0 || place < 0) refuse('invalid-phonetic');
	return kind | (place << 2) | UNUSED;
}

/** Guides in the order of the text that do not overlap. */
export function checkPhoneticRuns(runs: readonly XlsPhoneticRun[], text: string): XlsPhoneticRun[] {
	if (!Array.isArray(runs) || !runs.length) refuse('invalid-phonetic');
	const sorted = runs.map(({ text: guide, start, length }) => ({ text: guide, start, length })).sort((a, b) => a.start - b.start);
	let end = 0;
	let total = 0;
	for (const run of sorted) {
		if (typeof run.text !== 'string' || !Number.isInteger(run.start) || !Number.isInteger(run.length)) refuse('invalid-phonetic');
		if (run.start < end || run.length < 1 || run.start + run.length > text.length) refuse('invalid-phonetic');
		end = run.start + run.length;
		total += run.text.length;
	}
	if (total > MAX_TEXT) refuse('invalid-phonetic');
	return sorted;
}

/** The guides over the characters at the start and the end of a text that an edit left alone. */
export function keptPhonetic(data: Uint8Array, before: string, after: string): Uint8Array | undefined {
	if (before === after) return data;
	const known = readPhonetic(data, before.length);
	if (!known) return undefined;
	let head = 0;
	while (head < Math.min(before.length, after.length) && before[head] === after[head]) head++;
	let tail = 0;
	while (tail < Math.min(before.length, after.length) - head && before.at(-1 - tail) === after.at(-1 - tail)) tail++;
	const shift = after.length - before.length;
	const runs = known.runs.flatMap((run) => {
		if (run.start + run.length <= head) return [run];
		return run.start >= before.length - tail ? [{ ...run, start: run.start + shift }] : [];
	});
	return runs.length ? encodePhonetic(runs, after.length, known.type, known.alignment, viewOf(data).getUint16(4, true)) : undefined;
}

interface Area {
	firstRow: number;
	lastRow: number;
	firstCol: number;
	lastCol: number;
}

/** Cells that show their guides. */
export function phoneticRanges(data: Uint8Array): Area[] {
	if (data.length < 6) return [];
	const view = viewOf(data);
	const count = Math.min(view.getUint16(4, true), Math.floor((data.length - 6) / 8));
	return Array.from({ length: count }, (_, i) => {
		const at = 6 + i * 8;
		return { firstRow: view.getUint16(at, true), lastRow: view.getUint16(at + 2, true), firstCol: view.getUint16(at + 4, true), lastCol: view.getUint16(at + 6, true) };
	});
}

/** Show or hide the guides of one cell. */
export function showPhonetic(editor: XlsWorkbookEditor, tab: number, row: number, col: number, visible: boolean, font: number): void {
	const sheet = editor.sheet(tab);
	let record: XlsRec | undefined = editor.records(tab, PHONETIC_INFO)[0];
	const old = record ? phoneticRanges(record.data) : [];
	const ranges = old.flatMap((area) => {
		const { firstRow, lastRow, firstCol, lastCol } = area;
		if (row < firstRow || row > lastRow || col < firstCol || col > lastCol) return [area];
		return [
			{ ...area, lastRow: row - 1 },
			{ ...area, firstRow: row, lastRow: row, lastCol: col - 1 },
			{ ...area, firstRow: row, lastRow: row, firstCol: col + 1 },
			{ ...area, firstRow: row + 1 },
		].filter((part) => part.firstRow <= part.lastRow && part.firstCol <= part.lastCol);
	});
	if (visible) ranges.push({ firstRow: row, lastRow: row, firstCol: col, lastCol: col });
	if (ranges.length > MAX_RANGES) refuse('too-many-phonetic-ranges');
	if (!record) {
		if (!visible) return;
		record = rec(PHONETIC_INFO, new ByteWriter().u16(font).u16(settings('fullwidthKatakana', 'left')).u16(0).done());
		insertTail(sheet, PHONETIC_INFO, [record]);
	}
	const out = new ByteWriter().bytes(record.data.subarray(0, 4)).u16(ranges.length);
	for (const area of ranges) out.u16(area.firstRow).u16(area.lastRow).u16(area.firstCol).u16(area.lastCol);
	record.data = out.done();
	const line = editor.table(tab).rowRecord(row);
	line.data = line.data.slice();
	const view = viewOf(line.data);
	const shown = ranges.some((area) => row >= area.firstRow && row <= area.lastRow);
	view.setUint16(14, (view.getUint16(14, true) & ~ROW_SHOWS) | (shown ? ROW_SHOWS : 0), true);
}
