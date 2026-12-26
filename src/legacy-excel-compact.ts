/**
 * What workbook streams keep of removed content.
 *
 * `WRITEACCESS` has the name of the user who saved the file last in a field of
 * fixed size. Excel writes a shorter name over a longer one, so the end of the
 * name of an earlier user can stay behind it (MS-XLS 2.4.349 has readers ignore
 * those bytes). Streams of Excel 95 and earlier are otherwise written without
 * unused bytes; the values kept for links to other workbooks go on request.
 *
 * @module legacy-excel-compact
 */
import { isMovableRecord } from './legacy-excel-known-records.js';
import { refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

const WRITEACCESS = 0x005c;
const BOUNDSHEET = 0x0085;
const INDEX = 0x020b;
const XCT = 0x0059;
const CRN = 0x005a;
const CONTINUE = 0x003c;
const BOOKBOOL = 0x00da;
const DIMENSIONS = 0x0000;
/** Records of Excel 5.0/95 that MS-XLS does not list and that hold no position. */
const OLDER = new Set([0x0016, 0x007f, 0x0094, 0x0095, 0x00ab, 0x00d6]);
const BLANK = 0x20;

/** The user name without what is behind it; undefined when nothing is. Before Excel 97 a name has one byte for its size. */
function clearedName(data: Uint8Array, biff8: boolean): Uint8Array | undefined {
	const head = biff8 ? 3 : 1;
	if (data.length < head) return undefined;
	const count = biff8 ? viewOf(data).getUint16(0, true) : data[0]!;
	const end = head + (biff8 && data[2]! & 1 ? count * 2 : count);
	if (end >= data.length || data.subarray(end).every((byte) => byte === BLANK || byte === 0)) return undefined;
	const out = data.slice();
	out.fill(BLANK, end);
	return out;
}

/** Clear what is left of earlier user names in the records of an Excel 97-2003 workbook. */
export function clearUserNames(globals: readonly XlsRec[]): void {
	for (const record of globals) if (record.op === WRITEACCESS) record.data = clearedName(record.data, true) ?? record.data;
}

interface Place {
	op: number;
	at: number;
	/** Where the next record starts. */
	end: number;
}

/**
 * The stream of a workbook of Excel 95 or earlier without the ends of earlier
 * user names and, for Excel 5.0/95, without the values kept for links.
 */
export function compactOldStream(input: Uint8Array, externalValues = false): Uint8Array {
	const bytes = input.slice();
	const view = viewOf(bytes);
	const records: Place[] = [];
	for (let at = 0; at + 4 <= bytes.length; ) {
		const end = at + 4 + view.getUint16(at + 2, true);
		if (end > bytes.length) break;
		records.push({ op: view.getUint16(at, true), at, end });
		at = end;
	}
	const removed: Place[] = [];
	for (const [i, record] of records.entries()) {
		const { op, at, end } = record;
		if (op === WRITEACCESS) {
			const name = clearedName(bytes.subarray(at + 4, end), false);
			if (name) bytes.set(name, at + 4);
		}
		if (!externalValues) continue;
		if (op === BOOKBOOL && end - at >= 6) bytes[at + 4]! |= 1;
		if (op === XCT || op === CRN || (op === CONTINUE && removed.length && removed[removed.length - 1] === records[i - 1])) removed.push(record);
	}
	if (!removed.length) return bytes;
	const first = removed[0]!.at;
	if (records.some(({ op, at }) => at > first && op !== DIMENSIONS && !isMovableRecord(op) && !OLDER.has(op))) refuse('unsupported-pointer-record');
	// Where each position in the stream ends up.
	const before: { at: number; size: number }[] = [];
	let size = 0;
	for (const { at, end } of removed) before.push({ at, size: (size += end - at) });
	const move = (field: number): void => {
		const position = view.getUint32(field, true);
		let [low, high] = [0, before.length];
		while (low < high) {
			const middle = (low + high) >> 1;
			if (before[middle]!.at < position) low = middle + 1;
			else high = middle;
		}
		if (low && position <= bytes.length) view.setUint32(field, position - before[low - 1]!.size, true);
	};
	for (const { op, at, end } of records) {
		if (op === BOUNDSHEET && end - at >= 8) move(at + 4);
		// The positions of the default column width and of each block of rows.
		else if (op === INDEX) for (let field = at + 12; field + 4 <= end; field += 4) move(field);
	}
	const out = new Uint8Array(bytes.length - size);
	let [from, to] = [0, 0];
	for (const { at, end } of [...removed, { at: bytes.length, end: bytes.length }]) {
		out.set(bytes.subarray(from, at), to);
		to += at - from;
		from = end;
	}
	return out;
}
