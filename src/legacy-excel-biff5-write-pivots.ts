/**
 * Pivot tables of BIFF8 in the form of Excel 5.0/95. The records are the same with
 * texts in the code page; calculated fields and items came later.
 *
 * @module legacy-excel-biff5-write-pivots
 */
import type { Biff5Losses } from './legacy-excel-biff5-losses.js';
import type { Biff5TextEncoder } from './legacy-excel-biff5-text.js';
import { biff5Consolidated } from './legacy-excel-biff5-write-settings.js';
import { readPivotCache } from './legacy-excel-pivot-cache.js';
import { ByteWriter, joinRecord, rec, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import { ByteReader } from './legacy-excel-workbook-records.js';

const QUERY = 0x00dc;
const TEXT = 0x00cd;
/** Items of a field that Excel 5.0/95 can show. */
const MAX_ITEMS = 256;
const MAX_TEXT = 255;
/** Records about a cache that follow its `SXStreamID`. */
const SOURCE = new Set([0x00e3, 0x0051, 0x0052, 0x00cd, 0x00d0, 0x00d1, 0x00d2, QUERY, 0x01b5]);
const VIEW = new Set([0x00b0, 0x00b1, 0x00b2, 0x00b4, 0x00b5, 0x00b6, 0x00c5]);
/** Fixed bytes of the records with texts, and how many lengths end them. */
const TEXTS: Readonly<Record<number, readonly [size: number, count: number]>> = {
	0x00b0: [44, 2],
	0x00b1: [10, 1],
	0x00b2: [8, 1],
	0x00c5: [14, 1],
	0x00c6: [20, 1],
	0x00c7: [16, 1],
	[TEXT]: [2, 1],
};

/** Texts after fixed bytes that end with their lengths, in the code page. */
function texts(op: number, data: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const [size, count] = TEXTS[op]!;
	if (data.length < size) refuse('malformed-records');
	const head = data.slice(0, size);
	const fields = viewOf(head);
	const r = new ByteReader(data, size);
	const out = new ByteWriter();
	for (let i = 0; i < count; i++) {
		const field = size - (count - i) * 2;
		const length = fields.getUint16(field, true);
		if (length === 0xffff || length === 0) continue;
		const bytes = text.encode(r.chars(length, (r.u8() & 1) !== 0), 255);
		if (r.remaining < 0) refuse('malformed-records');
		fields.setUint16(field, bytes.length, true);
		out.bytes(bytes);
	}
	return new ByteWriter().bytes(head).bytes(out.done()).done();
}

function cacheStream(stream: Uint8Array, text: Biff5TextEncoder): Uint8Array {
	const cache = readPivotCache(stream);
	if (cache.fields.some(({ calculated, formulas }) => calculated || formulas)) refuse('pivot-calculation-not-supported');
	if (cache.fields.some(({ items, group }) => Math.max(items?.length ?? 0, group?.items.length ?? 0) > MAX_ITEMS)) refuse('pivot-item-limit');
	const view = viewOf(stream);
	const out = new ByteWriter();
	let field = 0;
	for (let at = 0; at + 4 <= stream.length; ) {
		const [op, size] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
		let data = stream.subarray(at + 4, at + 4 + size);
		at += 4 + size;
		if (op === 0x0122 || op === 0x01bb) continue;
		if (TEXTS[op]) data = texts(op, data, text);
		// The version that made the cache.
		if (op === 0x00c6) data.set([0x03, 0x04], 8);
		// Fields of the source with a list of their items have one more mark here.
		if (op === 0x00c7 && field++ < cache.own && data[0]! & 1) data[1] = data[1]! | 0x10;
		out.u16(op).u16(data.length).bytes(data);
		if (op === 0x000a) break;
	}
	return out.done();
}

/** The connection of a query in parts that are as long as they can be: Excel shows the first one only. */
function connection(parts: readonly XlsRec[], text: Biff5TextEncoder): XlsRec[] {
	const bytes = parts.map(({ data }) => texts(TEXT, data, text).subarray(2)).reduce((out, part) => out.bytes(part), new ByteWriter()).done();
	return Array.from({ length: Math.ceil(bytes.length / MAX_TEXT) }, (_, i) => {
		const part = bytes.subarray(i * MAX_TEXT, (i + 1) * MAX_TEXT);
		return rec(TEXT, new ByteWriter().u16(part.length).bytes(part).done());
	});
}

/** An external query: the parts of its command, then the connection. */
function query(records: readonly XlsRec[], text: Biff5TextEncoder): XlsRec[] {
	const [head, ...parts] = records;
	if (head!.data.length < 12 || parts.some(({ op }) => op !== TEXT)) return refuse('pivot-source-not-supported');
	const view = viewOf(head!.data);
	const [flags, parameters, commands, , , connections] = Array.from({ length: 6 }, (_, i) => view.getUint16(i * 2, true));
	if (flags !== 0x0019 || parameters || !connections || parts.length !== commands! + connections) return refuse('pivot-source-not-supported');
	return [
		rec(QUERY, new ByteWriter().u16(0xffff).u16(0).u16(commands!).done()),
		...parts.slice(0, commands).map(({ data }) => rec(TEXT, texts(TEXT, data, text))),
		...connection(parts.slice(commands), text),
	];
}

export class Biff5Pivots {
	/** Records of the globals about the caches that were kept. */
	readonly globals: XlsRec[] = [];
	readonly streams = new Map<string, Uint8Array>();
	/** New positions of the caches. */
	readonly #index = new Map<number, number>();

	constructor(
		globals: readonly XlsRec[],
		read: (name: string) => Uint8Array | undefined,
		private readonly text: Biff5TextEncoder,
		private readonly losses: Biff5Losses,
	) {
		globals
			.flatMap(({ op }, at) => (op === 0x00d5 ? [at] : []))
			.forEach((start, index) => {
				let end = start + 1;
				while (SOURCE.has(globals[end]?.op ?? 0)) end++;
				this.#keep(() => {
					const own = globals.slice(start, end);
					const name = viewOf(own[0]!.data).getUint16(0, true).toString(16).toUpperCase().padStart(4, '0');
					const source = this.#source(own);
					const stream = cacheStream(read(name) ?? refuse('pivot-cache-not-supported'), text);
					this.streams.set(name, stream);
					this.#index.set(index, this.#index.size);
					this.globals.push(...source);
				});
			});
	}

	#keep<T>(run: () => T): T | undefined {
		try {
			return run();
		} catch (error) {
			if (error instanceof XlsRefusal) return undefined;
			throw error;
		}
	}

	#source([stream, kind, ...source]: readonly XlsRec[]): XlsRec[] {
		const first = source[0];
		if (kind?.op !== 0x00e3 || !first) return refuse('pivot-source-not-supported');
		const head = [rec(stream!.op, stream!.data), rec(kind.op, kind.data)];
		if (first.op === QUERY) return [...head, ...query(source, this.text)];
		// Excel does not open its own files with a table on several ranges.
		if (source.length > 1 || (first.op !== 0x0051 && first.op !== 0x0052)) return refuse('pivot-source-not-supported');
		return [...head, rec(first.op, biff5Consolidated(first.op, first.data, this.text))];
	}

	/** The tables of a sheet. `objects` has the new numbers of drawing objects, for the arrows of page fields. */
	tables(records: readonly XlsRec[], tab: number, objects: ReadonlyMap<number, number>): XlsRec[] {
		return records.flatMap(({ op, data }, start) => {
			if (op !== 0x00b0) return [];
			let end = start + 1;
			while (end < records.length && records[end]!.op !== 0x00b0) end++;
			const cache = data.length >= 16 ? this.#index.get(viewOf(data).getUint16(14, true)) : undefined;
			const own =
				cache === undefined || viewOf(data).getUint16(2, true) >= 0x4000
					? undefined
					: this.#keep(() => this.#table(records.slice(start, end), cache, objects));
			if (!own) this.losses.add('pivot tables', 1, tab);
			return own ?? [];
		});
	}

	#table(records: readonly XlsRec[], cache: number, objects: ReadonlyMap<number, number>): XlsRec[] {
		const out = records.flatMap(({ op }, at) => {
			if (!VIEW.has(op)) return [];
			const data = joinRecord(records, at);
			return [rec(op, TEXTS[op] ? texts(op, data, this.text) : data.slice())];
		});
		viewOf(out[0]!.data).setUint16(14, cache, true);
		for (const record of out) {
			if (record.op !== 0x00b6) continue;
			const view = viewOf(record.data);
			for (let at = 4; at + 2 <= record.data.length; at += 6) view.setUint16(at, objects.get(view.getUint16(at, true)) ?? 0, true);
		}
		return out;
	}
}
