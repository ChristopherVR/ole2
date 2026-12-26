/**
 * Appends strings to the BIFF8 shared string table of an editable stream.
 * Existing entries are never rewritten, so their formatting runs, phonetic data
 * and indices stay as they were. Strings that are no longer used remain in the
 * table until `compact()`; only the reference count follows the cells.
 *
 * @module legacy-excel-sst-editor
 */
import { readPreservedXlsSst, type PreservedXlsSst } from './legacy-excel-preserved-sst.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	recordSpan,
	refuse,
	refuseUnknownRecords,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
} from './legacy-excel-stream-model.js';

const SST = 0x00fc;
const CONTINUE = 0x003c;
const LABEL_SST = 0x00fd;
/** Records that precede the string table in the globals substream. */
const BEFORE_SST = new Set([0x0085, 0x008c, 0x01ae, 0x0023, 0x0017, 0x0018, 0x01c1, 0x00eb]);

/** One formatting run: characters from `start` use a raw BIFF font index. */
export interface RawRun {
	start: number;
	font: number;
}

/** The table, or a refusal when it is damaged. */
function readStrings(bytes: Uint8Array): PreservedXlsSst {
	try {
		return readPreservedXlsSst(bytes);
	} catch {
		return refuse('invalid-shared-string-table');
	}
}

export class XlsSstEditor {
	/** The table's own records: `SST` and its `CONTINUE` records. */
	readonly #records: XlsRec[];
	readonly #runs: (readonly RawRun[])[];
	/** Text and phonetic data of the entries that have such data. */
	readonly #extended = new Map<number, { text: string; data: Uint8Array }>();
	readonly #plain = new Map<string, number>();
	#count: number;

	constructor(private readonly stream: XlsStreamModel) {
		const { globals } = stream;
		let at = globals.findIndex((record) => record.op === SST);
		if (at < 0) {
			for (at = globals.length - 1; at > 0 && !BEFORE_SST.has(globals[at]!.op); ) at--;
			at += recordSpan(globals, at);
			globals.splice(at, 0, rec(SST, new Uint8Array(8)), rec(0x00ff, [8, 0]));
		}
		this.#records = globals.slice(at, at + recordSpan(globals, at));
		const { entries } = readStrings(this.#bytes());
		this.#count = entries.length;
		this.#runs = entries.map((entry) => entry.runs);
		entries.forEach((entry, index) => {
			if (entry.extended) this.#extended.set(index, { text: entry.text, data: entry.extended });
			if (entry.richRuns === 0 && entry.extendedBytes === 0 && !this.#plain.has(entry.text))
				this.#plain.set(entry.text, index);
		});
	}

	#bytes(): Uint8Array {
		const out = new ByteWriter();
		for (const record of [...this.#records, rec(0x000a, [])])
			out.u16(record.op).u16(record.data.length).bytes(record.data);
		return out.done();
	}

	runs(index: number): readonly RawRun[] {
		return this.#runs[index] ?? [];
	}

	/** The phonetic data of an entry with its text. */
	extended(index: number): { text: string; data: Uint8Array } | undefined {
		return this.#extended.get(index);
	}

	/** Index of a string, appended unless an identical plain entry exists. */
	add(text: string, runs: readonly RawRun[] = [], extended?: Uint8Array): number {
		if (text.length > 32767) refuse('string-too-long');
		if (/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(text))
			refuse('invalid-string');
		const known = runs.length === 0 && !extended ? this.#plain.get(text) : undefined;
		if (known !== undefined) return known;
		this.#append(text, runs, extended);
		const index = this.#count++;
		this.#runs.push(runs);
		if (extended) this.#extended.set(index, { text, data: extended });
		else if (runs.length === 0) this.#plain.set(text, index);
		return index;
	}

	/** Drop the strings that no cell shows and renumber the others. */
	compact(): void {
		const cells = this.stream.substreams.flatMap(({ records }) => records.filter(({ op }) => op === LABEL_SST));
		const used = new Set<number>();
		for (const { data } of cells) {
			const index = data.length === 10 ? viewOf(data).getUint32(6, true) : this.#count;
			if (index >= this.#count) refuse('malformed-records');
			used.add(index);
		}
		if (used.size === this.#count) return;
		refuseUnknownRecords(this.stream);
		const { entries } = readStrings(this.#bytes());
		const { globals } = this.stream;
		const [head, ...rest] = this.#records.splice(0);
		globals.splice(globals.indexOf(head!) + 1, rest.length);
		head!.data = new Uint8Array(8);
		this.#records.push(head!);
		this.#runs.length = 0;
		this.#plain.clear();
		this.#extended.clear();
		const places = new Map<number, number>();
		for (const [index, { text, runs, extended }] of entries.entries()) {
			if (!used.has(index)) continue;
			places.set(index, places.size);
			this.#append(text, runs, extended);
			this.#runs.push(runs);
			if (extended) this.#extended.set(places.size - 1, { text, data: extended });
			if (!runs.length && !extended && !this.#plain.has(text)) this.#plain.set(text, places.size - 1);
		}
		this.#count = places.size;
		for (const record of cells) {
			record.data = new Uint8Array(record.data);
			viewOf(record.data).setUint32(6, places.get(viewOf(record.data).getUint32(6, true))!, true);
		}
	}

	#append(text: string, runs: readonly RawRun[], extended: Uint8Array = new Uint8Array()): void {
		const wide = needsWide(text);
		const unit = wide ? 2 : 1;
		const last = this.#records.at(-1)!;
		let out = new ByteWriter().bytes(last.data);
		const flush = (): void => {
			this.#records.at(-1)!.data = out.done();
		};
		const next = (): void => {
			flush();
			const record = rec(CONTINUE, []);
			const at = this.stream.globals.indexOf(this.#records.at(-1)!);
			this.stream.globals.splice(at + 1, 0, record);
			this.#records.push(record);
			out = new ByteWriter();
		};
		// The header and at least one character stay in one record.
		if (out.length + 5 + (extended.length ? 4 : 0) + unit > MAX_RECORD_DATA) next();
		out.u16(text.length).u8((wide ? 1 : 0) | (runs.length ? 8 : 0) | (extended.length ? 4 : 0));
		if (runs.length) out.u16(runs.length);
		if (extended.length) out.u32(extended.length);
		for (let at = 0; at < text.length; ) {
			if (out.length + unit > MAX_RECORD_DATA) {
				next();
				out.u8(wide ? 1 : 0);
			}
			const count = Math.min(text.length - at, Math.floor((MAX_RECORD_DATA - out.length) / unit));
			out.chars(text.slice(at, at + count), wide);
			at += count;
		}
		for (const run of runs) {
			if (out.length + 4 > MAX_RECORD_DATA) next();
			out.u16(run.start).u16(run.font);
		}
		for (let at = 0; at < extended.length; ) {
			if (out.length === MAX_RECORD_DATA) next();
			const part = extended.subarray(at, at + MAX_RECORD_DATA - out.length);
			out.bytes(part);
			at += part.length;
		}
		flush();
	}

	/** Set the unique and total reference counts. */
	finish(): void {
		const references = this.stream.substreams.reduce(
			(sum, sheet) => sum + sheet.records.filter((record) => record.op === LABEL_SST).length,
			0,
		);
		const head = this.#records[0]!;
		head.data = head.data.slice();
		viewOf(head.data).setUint32(0, references, true);
		viewOf(head.data).setUint32(4, this.#count, true);
	}
}
