/**
 * Full read-only workbook reader for the `.xls` files of Excel 97-2003 (BIFF8), Excel
 * 5.0/95 (BIFF5/7) and Excel 2, 3 and 4 (BIFF2 to BIFF4).
 *
 * `readXlsWorkbook` unwraps the compound file's `Workbook` stream, parses the
 * globals substream (sheets, shared strings, fonts, formats, XFs, palette,
 * names, external references) and every worksheet substream (cells with
 * cached formula results and decoded formula text, merges, column and row
 * sizes, view and panes, hyperlinks, comments). Chart, macro and VBA module
 * sheets are listed with their kind but no cells. Content the reader does not
 * model is reported in `unsupported` lists rather than silently dropped.
 *
 * Encrypted workbooks (`FILEPASS`), unknown versions and unreadable input throw
 * {@link XlsReadError} with a `code`.
 *
 * Reference: [MS-XLS] Excel Binary File Format.
 * @module legacy-excel-workbook
 */
import { readCalculationSettings } from './legacy-excel-calc-settings.js';
import { biff5Decoder, isBiff5, upgradeBiff5Records } from './legacy-excel-biff5-records.js';
import { convertSettings } from './legacy-excel-biff5-settings.js';
import { oldBiffHeader } from './legacy-excel-old-records.js';
import { convertOldWorkbook } from './legacy-excel-old-workbook.js';
import { unwrapXlsBytes } from './legacy-excel-cfb.js';
import { parseGlobals } from './legacy-excel-workbook-globals.js';
import { nameCommentPatterns } from './legacy-excel-comment-look-read.js';
import { XlsDrawingGroup } from './legacy-excel-drawing.js';
import { physicalRecords, readDrawings } from './legacy-excel-object-read.js';
import { joinedData, readXlsRecords, type XlsRecord } from './legacy-excel-workbook-records.js';
import { formulaBudgetFor } from './legacy-excel-workbook-formulas.js';
import { XLS_BUILTIN_FORMATS } from './legacy-excel-workbook-styles.js';
import { isPivotRecord, readPivotTables } from './legacy-excel-pivots.js';
import { parseSheet } from './legacy-excel-workbook-sheet.js';
import { readCompoundFileStream } from './ole2-stream-edit.js';
import { parseOle2 } from './ole2-parser-read.js';
import { OLE_MAGIC } from './ole2-parser-types.js';
import { XlsReadError, type XlsReadOptions, type XlsSheet, type XlsWorkbook } from './legacy-excel-workbook-types.js';

export * from './legacy-excel-workbook-types.js';
export type { XlsPicture, XlsPictureFormat } from './legacy-excel-object-read.js';
export type {
	XlsConnection,
	XlsGradientStop,
	XlsLineDash,
	XlsLineEnd,
	XlsPatternName,
	XlsShape,
	XlsShapeFill,
	XlsShapeGradient,
	XlsShapeKind,
	XlsShapeLine,
	XlsShapeText,
	XlsWordArtText,
} from './legacy-excel-shape-read.js';
export type { XlsControl, XlsControlKind } from './legacy-excel-control-read.js';
export type { XlsList } from './legacy-excel-list-record.js';
export type { XlsListColumn, XlsListStyle, XlsListTotal } from './legacy-excel-list-codec.js';
export type { XlsDynamicFilter, XlsFilter, XlsFilterCriterion, XlsFilterDate, XlsFilterOperator } from './legacy-excel-auto-filter.js';
export type { XlsSheetFilter, XlsSheetFilterColumn } from './legacy-excel-sheet-filter-read.js';
export type { XlsOleObject, XlsOleObjectKind } from './legacy-excel-ole-read.js';
export type {
	XlsAxisLabels,
	XlsAxisTicks,
	XlsChart,
	XlsChartAreaFormat,
	XlsChartAxis,
	XlsChartAxisName,
	XlsChartData,
	XlsChartFill,
	XlsChartFillDetails,
	XlsChartFillPicture,
	XlsChartGradient,
	XlsChartPlace,
	XlsPlotAreaPlace,
	XlsChartGroup,
	XlsChartGrouping,
	XlsChartLine,
	XlsChartLineStyle,
	XlsChartLineWeight,
	XlsChartMarker,
	XlsChartMarkerType,
	XlsBarShape,
	XlsChartDataTable,
	XlsChartErrorBars,
	XlsChartFont,
	XlsChartGroupLine,
	XlsChartLabels,
	XlsChartSplit,
	XlsChartTrendline,
	XlsChartUpDownBars,
	XlsChartView3d,
	XlsErrorBarType,
	XlsLabelPosition,
	XlsTrendlineType,
	XlsChartSeries,
	XlsChartText,
	XlsChartType,
	XlsLegendPosition,
} from './legacy-excel-chart-read.js';
export type { XlsChartBevel, XlsChartEffects, XlsChartGlow, XlsChartShadow, XlsChartTextEffects } from './legacy-excel-chart-effects.js';
export type { XlsAnchor, XlsBounds, XlsCellPoint, XlsObjectPlacement, XlsPlacementInput } from './legacy-excel-anchor.js';
export { XLS_BUILTIN_FORMATS, DEFAULT_XLS_PALETTE } from './legacy-excel-workbook-styles.js';

function compoundStreamNames(bytes: Uint8Array): string[] {
	if (!OLE_MAGIC.every((value, index) => bytes[index] === value)) return [];
	try {
		const buffer = bytes.buffer.slice(
			bytes.byteOffset,
			bytes.byteOffset + bytes.byteLength,
		) as ArrayBuffer;
		return parseOle2(buffer).entries.map((entry) => entry.name);
	} catch {
		throw new XlsReadError('corrupt', 'The file is not a readable OLE2 compound file.');
	}
}

/** Record indices of the `BOF` of every substream after the globals, in file order. */
function topLevelSubstreams(records: XlsRecord[]): number[] {
	const starts: number[] = [];
	let depth = 0;
	records.forEach((record, index) => {
		if (record.opcode === 0x0809) {
			if (depth === 0 && index > 0) starts.push(index);
			depth++;
		} else if (record.opcode === 0x000a) depth = Math.max(0, depth - 1);
	});
	return starts;
}

function addPivotTables(
	sheets: readonly XlsSheet[],
	records: readonly XlsRecord[],
	starts: readonly number[],
	streams: (name: string) => Uint8Array | undefined,
	formats: (id: number) => string,
): void {
	const part = (start: number): { op: number; data: Uint8Array }[] => {
		const out: { op: number; data: Uint8Array }[] = [];
		let depth = 0;
		for (let i = start; i >= 0 && i < records.length; i++) {
			const record = records[i]!;
			if (record.opcode === 0x0809) depth++;
			if (record.opcode === 0x000a && --depth <= 0) break;
			if (depth === 1 && isPivotRecord(record.opcode))
				out.push({ op: record.opcode, data: joinedData(record) });
		}
		return out;
	};
	if (!records.some((record) => record.opcode === 0x00b0)) return;
	const tables = readPivotTables(part(0), sheets.map((sheet, i) => sheet.kind === 'worksheet' ? part(starts[i]!) : []), streams, formats);
	tables.forEach((list, i) => {
		if (list.length) sheets[i]!.pivotTables = list;
	});
}

function calculation(records: readonly XlsRecord[], starts: readonly (number | undefined)[]) {
	function* part(start: number): Generator<{ op: number; data: Uint8Array }> {
		// Settings come before the cells.
		for (let i = start; i < records.length; i++) {
			const { opcode, data } = records[i]!;
			if (opcode === 0x000a || opcode === 0x0200) return;
			yield { op: opcode, data };
		}
	}
	const sheet = starts.find((start) => start !== undefined);
	return readCalculationSettings(part(0), sheet === undefined ? [] : part(sheet));
}

const AUTO_FILTER = 0x009e;

/** A filter of Excel 5.0/95 with its texts as BIFF8 stores them; one that is damaged stays as it is. */
function wideFilter(record: XlsRecord, decoder: TextDecoder): XlsRecord {
	try {
		return { ...record, data: convertSettings(AUTO_FILTER, record.data, decoder) ?? record.data };
	} catch {
		return record;
	}
}

/**
 * Read an `.xls` workbook of any version. Accepts the whole compound file or a bare
 * `Workbook` stream, which is all that files of Excel 2 to 4 are.
 */
export function readXlsWorkbook(bytes: Uint8Array, options: XlsReadOptions = {}): XlsWorkbook {
	const streams = compoundStreamNames(bytes);
	if (streams.some((name) => name === 'EncryptedPackage'))
		throw new XlsReadError('encrypted', 'The workbook is password protected (encrypted).');
	// Excel can save one file for both versions, with a `Book` and a `Workbook` stream.
	const both = ['Book', 'Workbook'].every((name) => streams.includes(name));
	const stored =
		(both ? readCompoundFileStream(bytes, ['Workbook']) : undefined) ??
		unwrapXlsBytes(bytes).workbookBytes;
	if (streams.length > 0 && stored === bytes)
		throw new XlsReadError('corrupt', 'The compound file has no Workbook stream.');
	// Files before Excel 5.0 are read by way of that version.
	const old = oldBiffHeader(stored) ? convertOldWorkbook(stored) : undefined;
	const stream = old?.stream ?? stored;
	let records = readXlsRecords(stream);
	const biff5 = isBiff5(records);
	// An encrypted stream keeps its record headers; the globals parser reports it.
	if (biff5 && !records.some((record) => record.opcode === 0x002f)) {
		const decoder = biff5Decoder(records);
		records = upgradeBiff5Records(records).map((record) => record.opcode === AUTO_FILTER ? wideFilter(record, decoder) : record);
	}
	if (records.length === 0) throw new XlsReadError('corrupt', 'The workbook stream is empty.');
	const globals = parseGlobals(records, options);
	globals.formulaBudget = formulaBudgetFor(stream.length);

	const unsupported = [...new Set([...globals.unsupported, ...(old?.lost ?? [])])];
	if (
		streams.some((name) => name === '_VBA_PROJECT_CUR' || name === 'VBA') &&
		!unsupported.includes('VBA macros')
	)
		unsupported.push('VBA macros');
	if (streams.some((name) => name === '_SX_DB_CUR') && !unsupported.includes('pivot caches'))
		unsupported.push('pivot caches');

	const byOffset = new Map(records.map((record, index) => [record.offset, index]));
	const substreams = topLevelSubstreams(records);
	const sheets: XlsSheet[] = globals.sheets.map((bound, position) => {
		// Fall back to file order when a writer recorded a wrong BOUNDSHEET offset.
		const start = byOffset.get(bound.offset) ?? substreams[position];
		if (start === undefined || bound.kind !== 'worksheet') {
			const empty = parseSheet(bound, [], 0, globals);
			if (start === undefined && bound.kind === 'worksheet')
				empty.unsupported.push('sheet data (substream not found)');
			return empty;
		}
		return parseSheet(bound, records, start, globals, position);
	});
	if (!biff5)
		readDrawings(records, globals.sheets.map((bound) => byOffset.get(bound.offset)), sheets, {
			formulas: globals.context,
			numberFormats: globals.numberFormats,
			palette: globals.palette,
			fonts: globals.fonts,
			...(globals.theme ? { theme: globals.theme } : {}),
		});
	nameCommentPatterns(
		sheets.flatMap(({ comments }) => comments),
		() => new XlsDrawingGroup(physicalRecords(records.slice(0, records.findIndex(({ opcode }) => opcode === 0x000a) + 1))),
	);

	if (!biff5) {
		const starts = globals.sheets.map((bound, i) => byOffset.get(bound.offset) ?? substreams[i] ?? -1);
		addPivotTables(sheets, records, starts, (name) =>
			streams.length ? readCompoundFileStream(bytes, ['_SX_DB_CUR', name]) : undefined,
			(id) => globals.numberFormats.get(id) ?? XLS_BUILTIN_FORMATS[id] ?? 'General',
		);
	}

	return {
		biffVersion: old?.version ?? (biff5 ? 5 : 8),
		date1904: globals.date1904,
		sheets,
		fonts: globals.fonts,
		xfs: globals.xfs,
		numberFormats: globals.numberFormats,
		palette: globals.palette,
		names: globals.names,
		...(globals.externalBooks.length ? { externalBooks: globals.externalBooks } : {}),
		calculation: calculation(records, globals.sheets.map((bound, i) => bound.kind === 'worksheet' ? (byOffset.get(bound.offset) ?? substreams[i]) : undefined)),
		activeSheet: globals.activeSheet,
		...(globals.codepage === undefined ? {} : { codepage: globals.codepage }),
		structureLocked: globals.structureLocked,
		unsupported,
	};
}
