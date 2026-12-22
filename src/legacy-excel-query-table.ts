/**
 * The workbook connections of query tables. Excel 2007 stores a `DConn` record
 * (MS-XLS 2.4.84) that ends with the sheet and name of its query table; without
 * one it builds the connection from the records of the sheet.
 *
 * @module legacy-excel-query-table
 */
import { ByteWriter, needsWide, viewOf, type XlsRec } from './legacy-excel-stream-model.js';

const QUERY = 0x01ad;
const CONNECTION = 0x0876;
const CONTINUED = 0x0812;
const QUERY_TABLE = 1;
const SEGMENT = 255;

/** Names of the query tables a sheet has. */
export function queryNames(records: readonly XlsRec[]): string[] {
	return records.flatMap(({ op, data }) => {
		if (op !== QUERY || data.length < 13) return [];
		const view = viewOf(data);
		const count = view.getUint16(10, true);
		const wide = data[12]! & 1;
		if (13 + count * (wide ? 2 : 1) > data.length) return [];
		return Array.from({ length: count }, (_, i) =>
			String.fromCharCode(wide ? view.getUint16(13 + i * 2, true) : data[13 + i]!),
		).join('');
	});
}

/** `DConnId` of a query table. */
function connectionId(sheet: string, name: string): Uint8Array {
	const text = `${sheet}!${name}`;
	const out = new ByteWriter().u8(QUERY_TABLE).u32(text.length);
	for (let at = 0; at < text.length; at += SEGMENT) {
		const part = text.slice(at, at + SEGMENT);
		const wide = needsWide(part);
		out.u16(part.length).u8(wide ? 1 : 0).chars(part, wide);
	}
	return out.done();
}

/** Point the connections of the query tables in `records` at the new sheet name, or remove them. */
export function followQueryTables(
	globals: XlsRec[],
	records: readonly XlsRec[],
	sheet: string,
	next: string | undefined,
): void {
	for (const name of queryNames(records)) {
		const old = connectionId(sheet, name);
		for (let index = 0; index < globals.length; index++) {
			if (globals[index]!.op !== CONNECTION) continue;
			let count = 1;
			while (globals[index + count]?.op === CONTINUED) count++;
			const last = globals[index + count - 1]!;
			const at = last.data.length - old.length;
			if (at < 4 || !old.every((byte, i) => last.data[at + i] === byte)) continue;
			if (next === undefined) globals.splice(index, count);
			else last.data = new ByteWriter().bytes(last.data.subarray(0, at)).bytes(connectionId(next, name)).done();
			break;
		}
	}
}
