/**
 * Appends strings to the BIFF8 shared string table of an editable stream.
 * Existing entries are never rewritten, so their formatting runs, phonetic data
 * and indices stay as they were. Strings that are no longer used remain in the
 * table; only the reference count follows the cells.
 *
 * @module legacy-excel-sst-editor
 */
import { readPreservedXlsSst } from './legacy-excel-preserved-sst.js';
import {
	ByteWriter,
	MAX_RECORD_DATA,
	needsWide,
	rec,
	recordSpan,
	refuse,
	viewOf,
	type XlsRec,
	type XlsStreamModel,
} from './legacy-excel-stream-model.js';

const SST = 0x00fc;
const CONTINUE = 0x003c;
/** Records that precede the string table in the globals substream. */
const BEFORE_SST = new Set([0x0085, 0x008c, 0x01ae, 0x0023, 0x0017, 0x0018, 0x01c1, 0x00eb]);

/** One formatting run: characters from `start` use a raw BIFF font index. */
export interface RawRun {
	start: number;
	font: number;
}

export class XlsSstEditor {
	/** The table's own records: `SST` and its `CONTINUE` records. */
	readonly #records: XlsRec[];
	readonly #runs: (readonly RawRun[])[];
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
		const { entries } = readPreservedXlsSst(this.#bytes());
		this.#count = entries.length;
		this.#runs = entries.map((entry) => entry.runs);
		entries.forEach((entry, index) => {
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

	/** Index of a string, appended unless an identical plain entry exists. */
	add(text: string, runs: readonly RawRun[] = []): number {
		if (text.length > 32767) refuse('string-too-long');
		if (/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/.test(text))
			refuse('invalid-string');
		const known = runs.length === 0 ? this.#plain.get(text) : undefined;
		if (known !== undefined) return known;
		this.#append(text, runs);
		const index = this.#count++;
		this.#runs.push(runs);
		if (runs.length === 0) this.#plain.set(text, index);
		return index;
	}

	#append(text: string, runs: readonly RawRun[]): void {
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
		if (out.length + 5 + unit > MAX_RECORD_DATA) next();
		out.u16(text.length).u8((wide ? 1 : 0) | (runs.length ? 8 : 0));
		if (runs.length) out.u16(runs.length);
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
		flush();
	}

	/** Set the unique and total reference counts. */
	finish(): void {
		const references = this.stream.substreams.reduce(
			(sum, sheet) => sum + sheet.records.filter((record) => record.op === 0x00fd).length,
			0,
		);
		const head = this.#records[0]!;
		head.data = head.data.slice();
		viewOf(head.data).setUint32(0, references, true);
		viewOf(head.data).setUint32(4, this.#count, true);
	}
}
