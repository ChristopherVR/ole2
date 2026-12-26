/**
 * One BIFF8 worksheet substream: cell records (`NUMBER`, `RK`, `MULRK`,
 * `LABEL`, `LABELSST`, `RSTRING`, `BOOLERR`, `BLANK`, `MULBLANK`, `FORMULA`
 * with its cached result and following `STRING`), shared (`SHRFMLA`) and
 * array (`ARRAY`) formula definitions, plus the layout, view, hyperlink and
 * comment records handled in `legacy-excel-workbook-sheet-extras.ts`.
 * Embedded chart substreams are skipped and reported as unsupported.
 *
 * @module legacy-excel-workbook-sheet
 */
import { decodeRk } from './legacy-excel-biff8.js';
import type { XlsBoundSheet, XlsGlobals } from './legacy-excel-workbook-globals.js';
import {
	formulaDefinition,
	formulaValue,
	resolveFormulas,
	type FormulaDefinition,
	type PendingFormula,
} from './legacy-excel-workbook-formulas.js';
import { BIFF_ERRORS } from './legacy-excel-workbook-ptg.js';
import { ByteReader, joinedData, SegmentReader, type XlsRecord } from './legacy-excel-workbook-records.js';
import {
	applyPane,
	applyWindow2,
	defaultSheetView,
	parseColInfo,
	parseHyperlink,
	parseHyperlinkTooltip,
	parseMergedCells,
	parseNote,
	parseNoteShape,
	parseObj,
	parseRow,
	parseScl,
	parseSelection,
	parseTxoFormat,
	parseTxoText,
} from './legacy-excel-workbook-sheet-extras.js';
import { isListContinuation, joinList, listLayout } from './legacy-excel-list-record.js';
import { detailLists } from './legacy-excel-list-codec.js';
import { readSheetFilter } from './legacy-excel-sheet-filter-read.js';
import { isQueryPart, QUERY, readQueries } from './legacy-excel-query-codec.js';
import { PHONETIC_INFO, phoneticRanges } from './legacy-excel-phonetic.js';
import { queryNames } from './legacy-excel-query-table.js';
import { SHAPES } from './legacy-excel-object-read.js';
import type { XlsRec } from './legacy-excel-stream-model.js';
import { ProtectionReader } from './legacy-excel-protection.js';
import { SheetRules } from './legacy-excel-workbook-rules.js';
import { readTextRuns } from './legacy-excel-workbook-sst.js';
import { paletteColor } from './legacy-excel-workbook-styles.js';
import type { XlsCell, XlsComment, XlsSheet } from './legacy-excel-workbook-types.js';

const UNSUPPORTED: Readonly<Record<number, string>> = {
	0x009d: 'autofilter',
	0x00b0: 'pivot tables',
	0x0236: 'data tables',
	0x0868: 'protection ranges',
};

const OBJECT_KINDS: Readonly<Record<number, string>> = {
	0x05: 'charts',
	0x08: 'pictures',
};

function addUnique(list: string[], item: string): void {
	if (!list.includes(item)) list.push(item);
}

/** Parse the records of one sheet substream (`BOF` to its matching `EOF`). */
export function parseSheet(
	bound: XlsBoundSheet,
	records: XlsRecord[],
	start: number,
	globals: XlsGlobals,
	tab = -1,
): XlsSheet {
	const sheet: XlsSheet = {
		name: bound.name,
		state: bound.state,
		kind: bound.kind,
		cells: [],
		merges: [],
		columns: [],
		rows: [],
		view: defaultSheetView(),
		hyperlinks: [],
		comments: [],
		dataValidations: [],
		conditionalFormats: [],
		pictures: [],
		shapes: [],
		controls: [],
		oleObjects: [],
		charts: [],
		unsupported: [],
	};
	const rules = new SheetRules(globals.context, globals.palette);
	const protection = new ProtectionReader();
	const formulas: PendingFormula[] = [];
	const shared = new Map<string, FormulaDefinition>();
	const arrays = new Map<string, FormulaDefinition>();
	const texts = new Map<number, Partial<XlsComment>>();
	let shape: XlsRecord | undefined;
	const notes: ReturnType<typeof parseNote>[] = [];
	const selections: ReturnType<typeof parseSelection>[] = [];
	let stringTarget: XlsCell | undefined;
	let lastObject: { type: number; id: number } | undefined;
	let frozen = false;
	let activePane = 3;
	let hasAutoFilter = false;
	const listRecords: XlsRec[] = [];
	let depth = 0;
	const cell = (r: ByteReader, value: XlsCell['value']): XlsCell => {
		const result: XlsCell = { row: r.u16(), col: r.u16(), xf: r.u16(), value };
		sheet.cells.push(result);
		return result;
	};

	for (let index = start; index < records.length; index++) {
		const record = records[index]!;
		const { opcode, data } = record;
		if (opcode === 0x0809) {
			depth++;
			if (depth > 1) addUnique(sheet.unsupported, 'charts');
			continue;
		}
		if (opcode === 0x000a) {
			depth--;
			if (depth <= 0) break;
			continue;
		}
		if (depth !== 1) continue;
		if (opcode === QUERY || (listRecords.some(({ op }) => op === QUERY) && isQueryPart(opcode))) listRecords.push({ op: opcode, data });
		const r = new ByteReader(data);
		switch (opcode) {
			case 0x0203:
				cell(r, new ByteReader(data, 6).f64());
				break;
			case 0x027e:
				cell(r, decodeRk(new ByteReader(data, 6).u32()));
				break;
			case 0x00bd: {
				const row = r.u16();
				const first = r.u16();
				const count = Math.floor((data.length - 6) / 6);
				for (let i = 0; i < count; i++) {
					const xf = r.u16();
					sheet.cells.push({ row, col: first + i, xf, value: decodeRk(r.u32()) });
				}
				break;
			}
			case 0x0201:
				cell(r, null);
				break;
			case 0x00be: {
				const row = r.u16();
				const first = r.u16();
				const count = Math.floor((data.length - 6) / 2);
				for (let i = 0; i < count; i++)
					sheet.cells.push({ row, col: first + i, xf: r.u16(), value: null });
				break;
			}
			case 0x00fd: {
				const target = cell(r, '');
				const index = r.u32();
				target.value = globals.sst[index] ?? '';
				const runs = globals.sstRuns.get(index);
				if (runs) target.richText = runs;
				const phonetic = globals.sstPhonetics.get(index);
				if (phonetic) target.phonetic = phonetic;
				break;
			}
			case 0x0204:
			case 0x00d6: {
				const target = cell(r, '');
				const reader = SegmentReader.of({ ...record, data: data.subarray(6) });
				target.value = reader.xlString();
				if (opcode === 0x00d6 && !reader.done)
					target.richText = readTextRuns(reader, reader.u16());
				break;
			}
			case 0x0205: {
				const target = cell(r, null);
				const raw = r.u8();
				target.value = r.u8() ? { error: BIFF_ERRORS[raw] ?? '#N/A' } : raw !== 0;
				break;
			}
			case 0x0006: {
				const value = formulaValue(data);
				const target = cell(r, value === 'string' ? '' : value);
				stringTarget = value === 'string' ? target : undefined;
				const cce = new ByteReader(data, 20).u16();
				formulas.push({
					cell: target,
					rgce: data.subarray(22, 22 + cce),
					extra: data.subarray(22 + cce),
				});
				break;
			}
			case 0x0207:
				if (stringTarget) stringTarget.value = SegmentReader.of(record).xlString();
				stringTarget = undefined;
				break;
			case 0x04bc: {
				const definition = formulaDefinition(data, 2);
				// PtgExp names the cell this record follows. After that range's first cell was
				// overwritten, Excel keeps the old range, so the two can differ.
				const owner = formulas.at(-1)?.cell;
				if (owner) shared.set(`${owner.row},${owner.col}`, definition);
				const corner = `${definition.range.firstRow},${definition.range.firstCol}`;
				if (!shared.has(corner)) shared.set(corner, definition);
				break;
			}
			case 0x0221: {
				const definition = formulaDefinition(data, 6);
				arrays.set(`${definition.range.firstRow},${definition.range.firstCol}`, definition);
				break;
			}
			case 0x0200: {
				const firstRow = r.u32();
				const endRow = r.u32();
				const firstCol = r.u16();
				const endCol = r.u16();
				if (endRow > firstRow && endCol > firstCol)
					sheet.dimensions = { firstRow, lastRow: endRow - 1, firstCol, lastCol: endCol - 1 };
				break;
			}
			case 0x0208:
				sheet.rows.push(parseRow(data));
				break;
			case 0x007d:
				sheet.columns.push(parseColInfo(data));
				break;
			case 0x0055:
				sheet.defaultColWidth = r.u16();
				break;
			case 0x0099:
				sheet.standardWidth = r.u16() / 256;
				break;
			case 0x0225:
				r.skip(2);
				sheet.defaultRowHeight = r.u16() / 20;
				break;
			case 0x00e5:
				sheet.merges.push(...parseMergedCells(data));
				break;
			case 0x023e:
				frozen = applyWindow2(sheet.view, data);
				break;
			case 0x00a0: {
				const zoom = parseScl(data);
				if (zoom && zoom !== 100) sheet.view.zoom = zoom;
				break;
			}
			case 0x0041:
				activePane = applyPane(sheet.view, data, frozen);
				break;
			case 0x001d:
				selections.push(parseSelection(data));
				break;
			case 0x01b8: {
				const link = parseHyperlink(data);
				if (link) sheet.hyperlinks.push(link);
				break;
			}
			case 0x0800: {
				const tip = parseHyperlinkTooltip(data);
				const link = sheet.hyperlinks.find(
					(item) =>
						item.range.firstRow === tip.range.firstRow &&
						item.range.firstCol === tip.range.firstCol,
				);
				if (link && tip.text) link.tooltip = tip.text;
				break;
			}
			case 0x00ec:
				shape = record;
				break;
			case 0x005d: {
				lastObject = parseObj(data);
				if (lastObject?.type === 0x19 && shape)
					texts.set(lastObject.id, parseNoteShape(joinedData(shape), globals.palette));
				const kind = lastObject ? OBJECT_KINDS[lastObject.type] : undefined;
				if (kind) addUnique(sheet.unsupported, kind);
				else if (
					lastObject &&
					lastObject.type !== 0x19 &&
					!(lastObject.type === 0x14 && hasAutoFilter)
				)
					addUnique(sheet.unsupported, SHAPES);
				break;
			}
			case 0x01b6:
				if (lastObject?.type === 0x19)
					texts.set(lastObject.id, {
						...texts.get(lastObject.id),
						text: parseTxoText(record),
						...parseTxoFormat(record),
					});
				break;
			case 0x001c:
				notes.push(parseNote(data));
				break;
			case 0x0862: {
				const icv = new ByteReader(data, 16).u32() & 0x7f;
				if (data.length >= 20 && icv !== 0x7f) sheet.tabColor = paletteColor(icv, globals.palette);
				break;
			}
			case PHONETIC_INFO: {
				const shown = phoneticRanges(data);
				if (shown.length) sheet.phoneticRanges = shown;
				break;
			}
			case 0x01ad:
				(sheet.queryTables ??= []).push(...queryNames([{ op: opcode, data }]));
				break;
			case 0x0877:
			case 0x087e:
			case 0x087f:
				listRecords.push({ op: opcode, data });
				break;
			case 0x0872:
			case 0x0878: {
				const own: XlsRec[] = [{ op: opcode, data }];
				for (let next = index + 1; records[next] && isListContinuation(records[next]!.opcode); next++)
					own.push({ op: records[next]!.opcode, data: records[next]!.data });
				listRecords.push(...own);
				const layout = listLayout(joinList(own, 0));
				if (layout) (sheet.lists ??= []).push(layout.list);
				else addUnique(sheet.unsupported, 'lists');
				break;
			}
			default: {
				if (rules.add(record) || protection.add(opcode, data)) break;
				if (opcode === 0x009d) hasAutoFilter = true;
				if (opcode === 0x009d || opcode === 0x009e) listRecords.push({ op: opcode, data });
				const label = UNSUPPORTED[opcode];
				if (label) addUnique(sheet.unsupported, label);
			}
		}
	}

	if (sheet.lists) detailLists(sheet.lists, listRecords);
	if (sheet.queryTables) sheet.queries = readQueries(listRecords, globals.names, tab);
	const filter = hasAutoFilter ? readSheetFilter(listRecords, globals.names, tab) : undefined;
	if (filter) sheet.autoFilter = filter;
	resolveFormulas(formulas, shared, arrays, globals);
	const protectedBy = protection.finish();
	if (protectedBy) sheet.protection = protectedBy;
	const { validations, formats } = rules.finish();
	sheet.dataValidations = validations;
	sheet.conditionalFormats = formats;
	for (const note of notes) {
		sheet.comments.push({
			row: note.row,
			col: note.col,
			author: note.author,
			text: '',
			visible: note.visible,
			...texts.get(note.id),
		});
	}
	const selection = selections.find((item) => item.pane === activePane) ?? selections[0];
	if (selection) {
		sheet.view.activeCell = selection.active;
		if (selection.ranges.length) sheet.view.selection = selection.ranges;
	}
	return sheet;
}
