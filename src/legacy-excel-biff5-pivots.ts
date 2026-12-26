/**
 * Pivot tables of Excel 5.0/95 in BIFF8 form.
 *
 * @module legacy-excel-biff5-pivots
 */
import { readPivotCache, writePivotCache } from './legacy-excel-pivot-cache.js';
import { cacheTail, viewTail } from './legacy-excel-pivot-edit.js';
import { readPivotView, writePivotView } from './legacy-excel-pivot-view.js';
import { ByteWriter, rec, refuse, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

/** Fields allowed on every axis, ten items for a "top" filter, no order. */
const FIELD = Uint8Array.of(0x1e, 0x14, 0x80, 0x0a, 0xff, 0xff, 0xff, 0xff, 0, 0, 0xff, 0xff, 0, 0, 0, 0, 0, 0, 0, 0);
const EXTRA = Uint8Array.from([0, 0, ...new Array<number>(6).fill(0xff), 0, 0, 0, 0, 0, 0, 0, 2, 0x4f, 0, ...new Array<number>(6).fill(0xff)]);

const QUERY = 0x00dc;
const TEXT = 0x00cd;
/** An SQL command on an ODBC connection. */
const ODBC_QUERY = 0x0019;

/** Texts after `size` fixed bytes, whose lengths are 16-bit fields at the end of those. */
function texts(data: Uint8Array, size: number, count: number, decode: (bytes: Uint8Array) => string): Uint8Array {
	if (data.length < size) return refuse('malformed-records');
	const head = new Uint8Array(data.subarray(0, size));
	const view = viewOf(head);
	const out = new ByteWriter();
	let at = size;
	for (let i = 0; i < count; i++) {
		const field = size - (count - i) * 2;
		const length = view.getUint16(field, true);
		if (length === 0xffff) continue;
		if (at + length > data.length) refuse('malformed-records');
		const text = decode(data.subarray(at, at + length));
		at += length;
		view.setUint16(field, text.length, true);
		if (text) out.u8(1).chars(text, true);
	}
	if (at !== data.length) refuse('malformed-records');
	return new ByteWriter().bytes(head).bytes(out.done()).done();
}

/** What follows a table on an external query: Excel does not open the file without it. */
function queryTail(name: string): XlsRec[] {
	const [tag, ...more] = viewTail(name);
	const data = new Uint8Array(tag!.data);
	const view = viewOf(data);
	view.setUint16(6, 0, true);
	view.setUint16(data.length - 2, 0xffff, true);
	const extra = new Uint8Array(28);
	extra.set([0x03, 0x08, 0, 0, 0x01]);
	return [rec(tag!.op, data), rec(0x0803, extra), ...more];
}

/** The records of one table on a sheet, from its `SXVIEW` on. `external` tells that its data is a query. */
export function convertPivotView(records: readonly XlsRec[], decode: (bytes: Uint8Array) => string, external = false): XlsRec[] {
	const out: XlsRec[] = [];
	let fields = false;
	const close = (): void => {
		if (fields) out.push(rec(0x0100, FIELD));
		fields = false;
	};
	for (const { op, data } of records) {
		if (op === 0x00b2) out.push(rec(op, texts(data, 8, 1, decode)));
		else {
			close();
			if (op === 0x00b0) out.push(rec(op, texts(data, 44, 2, decode)));
			else if (op === 0x00b1) {
				out.push(rec(op, texts(data, 10, 1, decode)));
				fields = true;
			} else if (op === 0x00c5) out.push(rec(op, texts(data, 14, 1, decode)));
			else out.push(rec(op, new Uint8Array(data)));
		}
	}
	close();
	out.push(rec(0x00f1, new Uint8Array(EXTRA)));
	const view = readPivotView(out);
	viewOf(view.extra).setUint16(10, view.pages.length, true);
	viewOf(view.extra).setUint16(12, view.pages.length ? 1 : 0, true);
	// The arrows of page fields are added as objects of their own.
	for (const page of view.pages) page.object = 0;
	view.rest = external ? queryTail(view.name) : viewTail(view.name);
	return writePivotView(view);
}

/** A cache stream of the `_SX_DB` storage. */
export function convertPivotCache(stream: Uint8Array, id: number, decode: (bytes: Uint8Array) => string, now: number): Uint8Array {
	const view = viewOf(stream);
	const out = new ByteWriter();
	const push = (op: number, data: Uint8Array): void => {
		out.u16(op).u16(data.length).bytes(data);
	};
	for (let at = 0; at + 4 <= stream.length; ) {
		const [op, size] = [view.getUint16(at, true), view.getUint16(at + 2, true)];
		const data = stream.subarray(at + 4, at + 4 + size);
		if (data.length !== size) refuse('malformed-records');
		at += 4 + size;
		if (op === 0x00c6) {
			push(op, texts(data, 20, 1, decode));
			push(0x0122, new Uint8Array(12));
		} else if (op === 0x00c7) {
			push(op, texts(data, 16, 1, decode));
			push(0x01bb, new Uint8Array(2));
		} else if (op === 0x00cd) push(op, texts(data, 2, 1, decode));
		else push(op, data);
		if (op === 0x000a) break;
	}
	const cache = readPivotCache(out.done());
	// Calculated fields and items came later.
	if (cache.fields.some(({ calculated, formulas }) => calculated || formulas)) refuse('pivot-calculation-not-supported');
	return writePivotCache(cache, id, now);
}

/** `DBQUERY` with its texts: the parts of a command, then those of an ODBC connection. */
function queryRecords(query: Uint8Array, strings: readonly XlsRec[], decode: (bytes: Uint8Array) => string): XlsRec[] {
	if (query.length < 6 || viewOf(query).getUint16(2, true) || strings.some(({ op, data }) => op !== TEXT || data.length < 2 || data.length !== 2 + data[0]!))
		return refuse('pivot-source-not-supported');
	const count = viewOf(query).getUint16(4, true);
	const pieces = (from: number, to?: number): XlsRec[] => {
		const text = strings.slice(from, to).map(({ data }) => decode(data.subarray(2))).join('');
		return (text.match(/[^]{1,127}/g) ?? []).map((part) =>
			rec(TEXT, new ByteWriter().u16(part.length).u8(1).chars(part, true).done()),
		);
	};
	const [command, connection] = [pieces(0, count), pieces(count)];
	if (!connection.length) refuse('pivot-source-not-supported');
	const head = [ODBC_QUERY, 0, command.length, 0, 0, connection.length];
	return [rec(QUERY, head.reduce((out, value) => out.u16(value), new ByteWriter()).done()), ...command, ...connection];
}

/** Records of the globals about a cache: its stream, kind and source. */
export function convertPivotSource(records: readonly XlsRec[], decode: (bytes: Uint8Array) => string): XlsRec[] {
	const [stream, kind, source, more] = records;
	if (stream?.op === 0x00d5 && kind?.op === 0x00e3 && source?.op === QUERY)
		return [
			...[stream, kind].map(({ op, data }) => rec(op, new Uint8Array(data))),
			...queryRecords(source.data, records.slice(3), decode),
			...cacheTail(viewOf(stream.data).getUint16(0, true)),
		];
	if (stream?.op !== 0x00d5 || kind?.op !== 0x00e3 || !source || more) return refuse('pivot-source-not-supported');
	const { op, data } = source;
	const out = new ByteWriter();
	if (op === 0x0051 && data.length === 7 + data[6]!) {
		const text = decode(data.subarray(7));
		out.bytes(data.subarray(0, 6)).u16(text.length).u8(1).chars(text, true);
	} else if (op === 0x0052 && data.length === 2 + data[0]! + (data[1 + data[0]!] ?? 0)) {
		const name = 1 + data[0]!;
		const [text, file] = [decode(data.subarray(1, name)), decode(data.subarray(name + 1))];
		out.u16(text.length).u8(1).chars(text, true).u16(file.length);
		// The name can be one of another workbook.
		if (file) out.u8(1).chars(file, true);
	} else refuse('pivot-source-not-supported');
	return [
		rec(stream.op, new Uint8Array(stream.data)),
		rec(kind.op, new Uint8Array(kind.data)),
		rec(op, out.done()),
		...cacheTail(viewOf(stream.data).getUint16(0, true)),
	];
}
