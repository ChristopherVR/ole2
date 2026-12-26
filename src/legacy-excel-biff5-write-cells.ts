/**
 * The cells of a BIFF8 sheet in the form of Excel 5.0/95: texts stand in their cells,
 * formulas have older tokens, and nothing is stored below row 16,384.
 *
 * @module legacy-excel-biff5-write-cells
 */
import { biff5Formula, BIFF5_ROWS, UNAVAILABLE, type Biff5Links } from './legacy-excel-biff5-formulas.js';
import type { Biff5Losses } from './legacy-excel-biff5-losses.js';
import { unshareTokens } from './legacy-excel-ptg-rewrite.js';
import { ByteWriter, joinRecord, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const FORMULA = 0x0006;
const STRING = 0x0207;
const SHARED = 0x04bc;
const ARRAY = 0x0221;
const TABLE = 0x0236;
const MAX_TEXT = 255;
const CELLS = new Set([0x0201, 0x0203, 0x0204, 0x0205, FORMULA, 0x027e, 0x00bd, 0x00be, 0x00d6, 0x00fd]);
export const CELL_RECORDS: ReadonlySet<number> = new Set([...CELLS, 0x0208, STRING, SHARED, ARRAY, TABLE, 0x00d7]);

export interface SharedText {
	text: string;
	runs: readonly { start: number; font: number }[];
	/** Bytes of phonetic guides and other additions. */
	extendedBytes: number;
}

/** What the formula of a group of cells becomes. */
type Group =
	/** `record` is the definition; without one, `tokens` are resolved for each cell. */
	{ record?: XlsRec; tokens?: Uint8Array; values?: true };

export class Biff5Cells {
	readonly #groups = new Map<string, Group>();

	constructor(
		private readonly texts: readonly SharedText[],
		private readonly links: Biff5Links,
		private readonly losses: Biff5Losses,
		private readonly tab: number,
	) {}

	#lose(part: string, count = 1): void {
		this.losses.add(part, count, this.tab);
	}

	convert(records: readonly XlsRec[]): XlsRec[] {
		this.#readGroups(records);
		const out: XlsRec[] = [];
		let below = 0;
		for (let at = 0; at < records.length; at++) {
			const { op, data } = records[at]!;
			if (!CELLS.has(op) && op !== 0x0208) continue;
			if (data.length < 6) refuse('malformed-records');
			if (viewOf(data).getUint16(0, true) >= BIFF5_ROWS) {
				if (op === 0x00bd || op === 0x00be) below += Math.floor((data.length - 6) / (op === 0x00bd ? 6 : 2));
				else if (op !== 0x0208) below++;
				continue;
			}
			if (op === 0x00fd) out.push(this.#text(data));
			else if (op === FORMULA) out.push(...this.#formula(data, this.#result(records, at)));
			else if (op === 0x0204 || op === 0x00d6) out.push(this.#label(data));
			else out.push(rec(op, data));
		}
		if (below) this.#lose('cells below row 16384', below);
		return out;
	}

	/** Shared formulas, arrays and data tables by their first cell. */
	#readGroups(records: readonly XlsRec[]): void {
		records.forEach(({ op }, at) => {
			if (op !== SHARED && op !== ARRAY && op !== TABLE) return;
			let owner = at;
			while (owner > 0 && records[owner]!.op !== FORMULA) owner--;
			const cell = records[owner]!;
			if (cell.op !== FORMULA) refuse('malformed-records');
			const data = joinRecord(records, at);
			this.#groups.set(cell.data.subarray(0, 4).join(), this.#group(op, data));
		});
	}

	#group(op: number, data: Uint8Array): Group {
		const view = viewOf(data);
		if (data.length < 10) refuse('malformed-records');
		const last = view.getUint16(2, true);
		if (op === TABLE) {
			if (data.length < 16) refuse('malformed-records');
			const both = (data[6]! & 0x08) !== 0;
			const inputs = both ? [8, 12] : [8];
			if (last >= BIFF5_ROWS || inputs.some((at) => view.getUint16(at, true) >= BIFF5_ROWS && view.getUint16(at, true) !== 0xffff)) {
				this.#lose('data tables');
				return { values: true };
			}
			const own = data.slice(0, 16);
			// With two inputs the direction says nothing.
			if (both) own[6] = own[6]! & ~0x04;
			return { record: rec(op, own) };
		}
		const at = op === SHARED ? 8 : 12;
		if (data.length < at + 2) refuse('malformed-records');
		const tokens = data.subarray(at + 2);
		const size = view.getUint16(at, true);
		const converted = biff5Formula(tokens, size, this.links);
		const head = new ByteWriter().bytes(data.subarray(0, at));
		if (op === SHARED) {
			if (converted && !converted.cut && last < BIFF5_ROWS && converted.bytes.length === converted.size)
				return { record: rec(op, head.u16(converted.size).bytes(converted.bytes).done()) };
			return { tokens: tokens.subarray(0, size) };
		}
		if (last >= BIFF5_ROWS) {
			this.#lose('array formulas');
			return { values: true };
		}
		if (converted?.cut) this.#lose('references below row 16384');
		if (!converted) this.#lose('formulas');
		const body = converted ?? { bytes: UNAVAILABLE, size: UNAVAILABLE.length };
		return { record: rec(op, head.u16(body.size).bytes(body.bytes).done()) };
	}

	/** Text result of the formula at a position. */
	#result(records: readonly XlsRec[], at: number): Uint8Array | undefined {
		for (let next = at + 1; next < records.length; next++) {
			const { op } = records[next]!;
			if (op === STRING) {
				const data = joinRecord(records, next);
				const r = new ByteReader(data);
				return this.#encode(r.xlString());
			}
			if (op !== SHARED && op !== ARRAY && op !== TABLE && op !== 0x003c) return undefined;
		}
		return undefined;
	}

	#encode(text: string): Uint8Array {
		const bytes = this.links.text.encode(text, MAX_TEXT);
		if (this.links.text.cut) this.#lose('text past 255 characters');
		return bytes;
	}

	#formula(data: Uint8Array, result: Uint8Array | undefined): XlsRec[] {
		if (data.length < 22) refuse('malformed-records');
		const view = viewOf(data);
		const size = view.getUint16(20, true);
		let tokens = data.subarray(22);
		let length = size;
		const string = result ? [rec(STRING, new ByteWriter().u16(result.length).bytes(result).done())] : [];
		const more: XlsRec[] = [];
		let member = false;
		if (size === 5 && (tokens[0] === 0x01 || tokens[0] === 0x02)) {
			const [row, col] = [viewOf(tokens).getUint16(1, true), viewOf(tokens).getUint16(3, true)];
			const group = this.#groups.get(new ByteWriter().u16(row).u16(col).done().join());
			if (!group || group.values) return this.#value(data, result);
			if (group.record) {
				member = true;
				if (view.getUint16(0, true) === row && view.getUint16(2, true) === col) more.push(group.record);
			} else {
				tokens = unshareTokens(group.tokens!, view.getUint16(0, true), view.getUint16(2, true));
				length = tokens.length;
			}
		}
		const converted = member ? { bytes: tokens.slice(0, 5), size: 5, cut: 0 } : biff5Formula(tokens, length, this.links);
		if (converted?.cut) this.#lose('references below row 16384');
		if (!converted) this.#lose('formulas');
		const body = converted ?? { bytes: UNAVAILABLE, size: UNAVAILABLE.length };
		const head = data.slice(0, 20);
		// Only members of a group say that they share a formula.
		if (!member) head[14] = head[14]! & ~0x08;
		return [rec(FORMULA, new ByteWriter().bytes(head).u16(body.size).bytes(body.bytes).done()), ...more, ...string];
	}

	/** The stored result of a formula as an ordinary cell. */
	#value(data: Uint8Array, result: Uint8Array | undefined): XlsRec[] {
		const head = data.slice(0, 6);
		if (data[12] !== 0xff || data[13] !== 0xff) return [rec(0x0203, data.slice(0, 14))];
		if (data[6] === 0 && result) return [this.#cell(head, result, [])];
		if (data[6] === 1 || data[6] === 2) return [rec(0x0205, [...head, data[8]!, data[6] === 2 ? 1 : 0])];
		return [rec(0x0201, head)];
	}

	#text(data: Uint8Array): XlsRec {
		const item = this.texts[viewOf(data).getUint32(6, true)];
		if (!item) refuse('malformed-records');
		const bytes = this.#encode(item.text);
		if (item.extendedBytes) this.#lose('phonetic guides');
		return this.#cell(data.slice(0, 6), bytes, this.#runs(item, bytes.length));
	}

	/** Runs count bytes, and end with the text. */
	#runs({ text, runs }: SharedText, length: number): [start: number, font: number][] {
		const out: [number, number][] = [];
		for (const { start, font } of runs) {
			const at = this.links.text.measure(text.slice(0, start));
			if (at >= length || at > 0xff || font > 0xff || out.length === 0xff) break;
			out.push([at, font]);
		}
		return out;
	}

	#label(data: Uint8Array): XlsRec {
		const r = new ByteReader(data, 6);
		return this.#cell(data.slice(0, 6), this.#encode(r.xlString()), []);
	}

	#cell(head: Uint8Array, text: Uint8Array, runs: readonly [number, number][]): XlsRec {
		const out = new ByteWriter().bytes(head).u16(text.length).bytes(text);
		if (!runs.length) return rec(0x0204, out.done());
		out.u8(runs.length);
		for (const [start, font] of runs) out.u8(start).u8(font);
		return rec(0x00d6, out.done());
	}
}
