/**
 * Places that name a sheet or pivot table as text instead of by index: the sources of
 * pivot tables (`DCONREF`, `DCONNAME`) and the link of a pivot chart (`SXViewLink`).
 *
 * @module legacy-excel-pivot-names
 */
import { ByteWriter, needsWide, refuse, viewOf, XlsRefusal, type XlsRec } from './legacy-excel-stream-model.js';
import type { XlsWorkbookEditor } from './legacy-excel-workbook-editor.js';

const DCONREF = 0x0051;
const DCONNAME = 0x0052;
const VIEW_LINK = 0x0858;
/** `SXViewLink`, `PivotChartBits` and `SBaseRef`: what makes a chart a pivot chart. */
const PIVOT_CHART: ReadonlySet<number> = new Set([VIEW_LINK, 0x0859, 0x1048]);
const BOF = 0x0809;
const EOF = 0x000a;
/** Marks a sheet of this workbook. */
const OWN = '\u0002';
const same = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();

function textAt(data: Uint8Array, at: number, count: number): { text: string; end: number } {
	const wide = (data[at]! & 1) !== 0;
	const end = at + 1 + count * (wide ? 2 : 1);
	if (end > data.length) refuse('malformed-records');
	let text = '';
	for (let i = 0; i < count; i++)
		text += String.fromCharCode(wide ? viewOf(data).getUint16(at + 1 + i * 2, true) : data[at + 1 + i]!);
	return { text, end };
}

/** Position of the file and sheet in a source record; undefined for a name of the workbook. */
function sourcePlace({ op, data }: XlsRec): number | undefined {
	if (op === DCONREF) return data.length < 9 ? undefined : 6;
	if (data.length < 5) return undefined;
	const { end } = textAt(data, 2, viewOf(data).getUint16(0, true));
	return end + 3 <= data.length && viewOf(data).getUint16(end, true) ? end : undefined;
}

/** The own sheet that a source record names. */
export function sourceSheet(record: XlsRec): string | undefined {
	const at = sourcePlace(record);
	if (at === undefined) return undefined;
	const { text } = textAt(record.data, at + 2, viewOf(record.data).getUint16(at, true));
	return text[0] === OWN ? text.slice(1) : undefined;
}

/** Whether a source record names another workbook. */
export const isOutside = (record: XlsRec): boolean =>
	sourcePlace(record) !== undefined && sourceSheet(record) === undefined;

function renameSource(record: XlsRec, old: string, name: string): void {
	const sheet = sourceSheet(record);
	if (sheet === undefined || !same(sheet, old)) return;
	const { data } = record;
	const next = OWN + name;
	const wide = needsWide(next);
	const at = sourcePlace(record)!;
	const { end } = textAt(data, at + 2, viewOf(data).getUint16(at, true));
	record.data = new ByteWriter()
		.bytes(data.subarray(0, at))
		.u16(next.length)
		.u8(wide ? 1 : 0)
		.chars(next, wide)
		.bytes(data.subarray(end))
		.done();
}

interface ViewLink {
	/** `[Book.xls]`, or empty. */
	file: string;
	sheet: string;
	table: string;
	quoted: boolean;
}

function readLink({ data }: XlsRec): ViewLink | undefined {
	if (data.length < 8) return undefined;
	const count = data[6]!;
	if (8 + count * (data[7]! & 1 ? 2 : 1) > data.length) return undefined;
	const { text } = textAt(data, 7, count);
	const quoted = text.startsWith("'");
	const [, inner, table] = (quoted ? /^'((?:[^']|'')*)'!(.*)$/s : /^([^!]*)!(.*)$/s).exec(text) ?? [];
	if (inner === undefined || table === undefined) return undefined;
	const [, file, sheet] = /^(\[[^\]]*\])?(.*)$/s.exec(quoted ? inner.replace(/''/g, "'") : inner)!;
	return { file: file ?? '', sheet: sheet!, table, quoted };
}

function renameLink(record: XlsRec, old: string, name: string): void {
	const link = readLink(record);
	if (!link || !same(link.sheet, old)) return;
	const place = link.file + name;
	const text = `${link.quoted ? `'${place.replace(/'/g, "''")}'` : place}!${link.table}`;
	if (text.length > 255) refuse('pivot-chart-link-too-long');
	const wide = needsWide(text);
	record.data = new ByteWriter()
		.bytes(record.data.subarray(0, 6))
		.u8(text.length)
		.u8(wide ? 1 : 0)
		.chars(text, wide)
		.done();
}

/** Follow a sheet to a new name. */
export function renameInPivots(records: readonly XlsRec[], old: string, name: string): void {
	for (const record of records) {
		if (record.op === DCONREF || record.op === DCONNAME) renameSource(record, old, name);
		else if (record.op === VIEW_LINK) renameLink(record, old, name);
	}
}
/** Point the pivot charts of a copied sheet at the tables that were copied with them. */
export function retargetPivotCharts(records: readonly XlsRec[], old: string, name: string): void {
	for (const record of records) if (record.op === VIEW_LINK) renameLink(record, old, name);
}

/** Whether a pivot table takes its data from a defined name; `sheet` for one that belongs to a sheet. */
export function isPivotSource(globals: readonly XlsRec[], name: string, sheet: string | undefined): boolean {
	return globals.some((record) => {
		if (record.op !== DCONNAME || record.data.length < 5) return false;
		const own = sourceSheet(record);
		if (own === undefined ? sheet !== undefined || sourcePlace(record) !== undefined : sheet === undefined || !same(own, sheet))
			return false;
		return same(textAt(record.data, 2, viewOf(record.data).getUint16(0, true)).text, name);
	});
}

/** Pivot charts of a sheet, or of one table on it, as spans of `records`. */
function chartsOf(records: readonly XlsRec[], sheet: string, table: string | undefined): { start: number; end: number }[] {
	const out: { start: number; end: number }[] = [];
	const starts: { at: number; found: boolean }[] = [];
	for (const [at, record] of records.entries()) {
		if (record.op === BOF) starts.push({ at, found: false });
		else if (record.op === VIEW_LINK && starts.length) {
			const link = readLink(record);
			if (link && same(link.sheet, sheet) && (table === undefined || same(link.table, table))) starts.at(-1)!.found = true;
		} else if (record.op === EOF) {
			const last = starts.pop();
			if (last?.found) out.push({ start: last.at, end: at + 1 });
		}
	}
	return out;
}

/** Change every pivot chart of a table; charts this package cannot read stay as they are. */
export function eachPivotChart(
	editor: XlsWorkbookEditor,
	sheet: string,
	table: string | undefined,
	change: (records: XlsRec[]) => XlsRec[],
): void {
	for (const { records } of editor.stream.substreams)
		// From the end, so that the other spans stay valid.
		for (const { start, end } of chartsOf(records, sheet, table).reverse()) {
			try {
				records.splice(start, end - start, ...change(records.slice(start, end)));
			} catch (error) {
				if (!(error instanceof XlsRefusal)) throw error;
			}
		}
}

/** Turn the pivot charts of a removed table into plain charts with the values they show, as Excel does. */
export function unlinkPivotCharts(editor: XlsWorkbookEditor, sheet: string, table?: string): void {
	eachPivotChart(editor, sheet, table, (records) => records.filter(({ op }) => !PIVOT_CHART.has(op)));
}
